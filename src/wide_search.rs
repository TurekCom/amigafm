use std::path::{Component, Prefix};

use super::command_picker::{self, Entry, Mode, Target};
use super::panel_navigation::Visit;
use super::recent_files::HistoryAction;
use super::search_pattern::Pattern;
use super::*;
use windows::Win32::UI::Shell::FOLDERID_Profile;

const SCOPE_LIMIT: usize = 8;
const RESULT_LIMIT: usize = 2000;
const OMISSION_LIMIT: usize = 20;
const HISTORY_LIMIT: usize = 30;
const SAVED_LIMIT: usize = 50;

pub(super) const MENU_COMMANDS: &[(u16, &str, &str)] = &[
    (IDM_SAVED_SEARCHES, "Zapisane wyszukiwania…", "Otwórz wyszukiwanie ponownie w zapisanych folderach"),
    (IDM_SAVE_SEARCH, "Zapisz wyszukiwanie…", "Zapisz wzorzec i zakres wyszukiwania z tego panelu"),
    (IDM_SEARCH_DETAILS, "Zakres i pominięte miejsca…", "Sprawdź zakres wyszukiwania, limit i pominięte ścieżki"),
];

#[derive(Clone, Default, Serialize, Deserialize)]
#[serde(default)]
pub(super) struct SearchLibrary {
    history: Vec<String>,
    saved: Vec<SavedSearch>,
}

#[derive(Clone, Serialize, Deserialize)]
struct SavedSearch {
    name: String,
    definition: SearchDefinition,
}

#[derive(Clone, Serialize, Deserialize)]
pub(super) struct SearchDefinition {
    pub(super) pattern: String,
    pub(super) roots: Vec<PathBuf>,
    pub(super) recursive: bool,
}

impl SearchLibrary {
    pub(super) fn is_empty(&self) -> bool {
        self.history.is_empty() && self.saved.is_empty()
    }

    pub(super) fn validated(mut self) -> Self {
        let mut phrases = HashSet::new();
        self.history.retain(|phrase| {
            !phrase.trim().is_empty() && phrases.insert(phrase.clone())
        });
        self.history.truncate(HISTORY_LIMIT);
        let mut names = HashSet::new();
        self.saved.retain(|saved| {
            !saved.name.trim().is_empty()
                && !saved.definition.pattern.trim().is_empty()
                && (1..=SCOPE_LIMIT).contains(&saved.definition.roots.len())
                && saved.definition.roots.iter().all(|root| valid_root(root))
                && names.insert(saved.name.to_lowercase())
        });
        self.saved.truncate(SAVED_LIMIT);
        self
    }

    fn record(&mut self, phrase: &str) -> bool {
        if self.history.first().is_some_and(|first| first == phrase) {
            return false;
        }
        self.history.retain(|old| old != phrase);
        self.history.insert(0, phrase.to_owned());
        self.history.truncate(HISTORY_LIMIT);
        true
    }
}

pub(super) struct SearchState {
    pub(super) definition: SearchDefinition,
    pub(super) query: Pattern,
    pub(super) origin: Visit,
    pub(super) report: SearchReport,
    // The next load only checks the listed results instead of walking all folders.
    pub(super) recheck: bool,
}

#[derive(Default)]
pub(super) struct SearchReport {
    skipped: Vec<String>,
    omission_count: usize,
    truncated: bool,
}

impl SearchReport {
    fn skip(&mut self, path: &Path, error: &io::Error) {
        self.omission_count += 1;
        if self.skipped.len() < OMISSION_LIMIT {
            self.skipped.push(skipped_message(path, error));
        }
    }

    pub(super) fn announcement(&self, count: usize) -> String {
        let mut message = format!("znaleziono {}", pluralized_elements(count));
        if self.truncated {
            message.push_str(". Osiągnięto limit wyników. Zawęź wyszukiwanie.");
        }
        if self.omission_count > 0 {
            message.push_str(&format!(". Pominięte miejsca: {}. Szczegóły w menu Edycja.", self.omission_count));
        }
        message
    }
}

impl SearchDefinition {
    pub(super) fn contains(&self, path: &Path) -> bool {
        self.roots.iter().any(|root| {
            path.parent() == Some(root.as_path()) || self.recursive && path != root && path.starts_with(root)
        })
    }

    // Whether a new item at this path can change the results. Copying a folder
    // can also merge it into one that contains a search root.
    fn touches(&self, path: &Path) -> bool {
        let fold = |path: &Path| PathBuf::from(path.to_string_lossy().to_lowercase());
        let path = fold(path);
        self.roots.iter().map(|root| fold(root)).any(|root| path.starts_with(&root) || root.starts_with(&path))
    }

    pub(super) fn scan(&self, query: &Pattern, show_hidden: bool, canceled: &AtomicBool)
        -> (Vec<PanelEntry>, SearchReport)
    {
        let mut report = SearchReport::default();
        let mut rows = Vec::new();
        let mut seen = HashSet::new();
        for root in &self.roots {
            if canceled.load(Ordering::Relaxed) { break; }
            let mut truncated = false;
            let walked = walk_filesystem_entries(root, self.recursive, show_hidden, canceled,
                |path, metadata| {
                    if search_name_matches(query, &path) && seen.insert(path.clone()) {
                        if rows.len() == RESULT_LIMIT {
                            truncated = true;
                            return false;
                        }
                        rows.push(PanelEntry::with_metadata(path, metadata));
                    }
                    true
                },
                |path, error| report.skip(path, error),
            );
            if let Err(error) = walked { report.skip(root, &error); }
            if truncated {
                report.truncated = true;
                break;
            }
        }
        if canceled.load(Ordering::Relaxed) { rows.clear(); }
        (rows, report)
    }

    pub(super) fn sort(&self, entries: &mut [PanelEntry], sort: PanelSort) {
        if sort != PanelSort::default() {
            sort.apply(entries);
            return;
        }
        // Keep nearby matches first in the default view, even for overlapping roots.
        entries.sort_by_cached_key(|entry| {
            let rank = entry.path.as_ref().and_then(|path| {
                self.roots.iter().enumerate().find_map(|(index, root)| {
                    let depth = path.strip_prefix(root).ok()?.components().count();
                    (depth == 1 || self.recursive && depth > 1).then_some((index, depth))
                })
            });
            (rank, entry.kind != EntryKind::Directory, entry.name.to_lowercase(), entry.path.clone())
        });
    }
}

// Drop results that are gone, hidden or renamed out of the pattern, and refresh the rest.
pub(super) fn recheck_results(rows: &mut Vec<PanelEntry>, query: &Pattern, show_hidden: bool, canceled: &AtomicBool) {
    use windows_sys::Win32::Storage::FileSystem::FILE_ATTRIBUTE_HIDDEN;
    rows.retain_mut(|row| {
        let Some(path) = &row.path else { return false; };
        if canceled.load(Ordering::Relaxed) || !search_name_matches(query, path) {
            return false;
        }
        match fs::symlink_metadata(path) {
            Ok(metadata) if !show_hidden && metadata.file_attributes() & FILE_ATTRIBUTE_HIDDEN != 0 => false,
            Ok(metadata) => {
                *row = PanelEntry::with_metadata(path.clone(), metadata);
                true
            }
            Err(error) => error.kind() != io::ErrorKind::NotFound,
        }
    });
}

impl PanelModel {
    pub(super) fn saved_location(&self) -> &PanelLocation {
        self.search_state.as_ref().map_or(&self.location, |s| s.origin.location())
    }

    pub(super) fn leave_search(&mut self) -> Option<Visit> {
        let search = self.search_state.take()?;
        self.marked.clear();
        self.entries.clear();
        self.search_in_progress = false;
        Some(search.origin)
    }

    pub(super) fn begin_search(&mut self, definition: SearchDefinition, query: Pattern) {
        let origin = self.search_state.take().map(|search| search.origin).unwrap_or_else(|| {
            let selected = self.filter.row_index(self.selected, self.entries.len()).and_then(|_| self.entries.get(self.selected));
            self.history.save_cursor(selected);
            Visit::from_panel(self)
        });
        self.location = PanelLocation::Filesystem(definition.roots[0].clone());
        self.search_state = Some(SearchState { definition, query, origin, report: SearchReport::default(), recheck: false });
        self.marked.clear();
        self.range_selection = None;
        self.fallback_to_drives_on_load_error = false;
    }

    pub(super) fn includes_local_path(&self, path: &Path) -> bool {
        match &self.search_state {
            Some(search) => search.definition.contains(path),
            None => self.current_dir().is_some_and(|folder| path.parent() == Some(folder)),
        }
    }
}

fn skipped_message(path: &Path, error: &io::Error) -> String {
    let reason = match error.kind() {
        io::ErrorKind::NotFound => "Ścieżka jest niedostępna.",
        io::ErrorKind::PermissionDenied => "Brak dostępu.",
        io::ErrorKind::Unsupported => "Folder jest odnośnikiem lub nie obsługuje odczytu.",
        _ => "Nie można odczytać.",
    };
    format!("Pominięto {}. {reason}", path.display())
}

fn valid_root(path: &Path) -> bool {
    path.is_absolute()
        && matches!(path.components().next(), Some(Component::Prefix(prefix))
        if match prefix.kind() {
            Prefix::Disk(_) | Prefix::VerbatimDisk(_) | Prefix::UNC(..) | Prefix::VerbatimUNC(..) => true,
            Prefix::Verbatim(_) => prefix.as_os_str().to_str().is_some_and(|s| partitions::volume_root(&format!("{s}\\"))),
            _ => false,
        })
}

fn library_rows<T>(items: &[T], label: impl Fn(&T) -> &str) -> Vec<Entry> {
    items.iter().enumerate().map(|(index, item)| Entry {
        search_name: None,
        target: Target::SearchLibraryItem { index, action: HistoryAction::Open },
        label: label(item).to_owned(),
    }).collect()
}

impl AppState {
    // Refresh a panel whose items were removed, renamed or copied elsewhere.
    // Search results need a new walk only when the added paths can belong to them.
    pub(super) unsafe fn refresh_known_items(
        &mut self,
        index: usize,
        preferred: Option<PathBuf>,
        added: &[PathBuf],
    ) -> io::Result<()> {
        let panel = &mut self.panels[index];
        if !panel.loading
            && let Some(search) = &mut panel.search_state
            && search.definition.recursive
            && !search.report.truncated
            && !added.iter().any(|path| search.definition.touches(path))
        {
            search.recheck = true;
            self.request_panel_entries(index, preferred, true, None);
            return Ok(());
        }
        self.refresh_panel_after_mutation(index, preferred)
    }

    pub(super) unsafe fn show_wide_search(&mut self, panel: usize) {
        let initial = self.panels[panel].search_state.as_ref().map(|s| s.definition.clone())
            .unwrap_or_else(|| SearchDefinition {
                pattern: String::new(),
                roots: self.panels[panel].current_dir_owned().filter(|root| valid_root(root))
                    .or_else(|| panel_navigation::windows_folder(&FOLDERID_Profile).ok().filter(|root| valid_root(root)))
                    .into_iter().collect(),
                recursive: true,
            });
        if let Some((definition, query)) = self.prompt_for_search(panel, initial.roots, initial.pattern, initial.recursive) {
            self.browse_search(panel, definition, query);
        }
    }

    unsafe fn browse_search(&mut self, panel: usize, definition: SearchDefinition, query: Pattern) {
        self.panels[panel].begin_search(definition, query);
        self.reset_panel_filter(panel);
        self.start_panel_load(panel, None);
        self.panels[panel].pending_select = None;
        self.panels[panel].pending_key = None;
        self.focus_panel(panel, false);
        self.notify("trwa wyszukiwanie");
    }

    unsafe fn prompt_for_search(
        &mut self,
        panel: usize,
        mut roots: Vec<PathBuf>,
        mut draft: String,
        mut recursive: bool,
    ) -> Option<(SearchDefinition, Pattern)> {
        while let Some(action) = show_search_dialog(
            self.hwnd,
            Some(&self.nvda),
            &roots,
            &draft,
            &mut recursive,
        ) {
            let (pattern, recursive) = match action {
                SearchDialogResult::ChangeScope(current) => {
                    draft = current;
                    if let Some(selected) = self.choose_wide_search_roots(panel, &roots) {
                        roots = selected;
                    }
                    continue;
                }
                SearchDialogResult::ShowHistory(current) => {
                    draft = current;
                    let Some(phrase) = self.choose_search_phrase() else { continue; };
                    (phrase, recursive)
                }
                SearchDialogResult::ShowSavedSearches(current) => {
                    draft = current;
                    if let Some(saved) = self.choose_saved_search() {
                        return Some(saved);
                    }
                    continue;
                }
                SearchDialogResult::Search { pattern, recursive } => (pattern, recursive),
            };
            draft = pattern;
            let pattern = draft.trim();
            if pattern.is_empty() {
                self.notify("Wpisz nazwę lub wzorzec do wyszukania.");
                continue;
            }
            if roots.is_empty() {
                self.notify("Wybierz Zakres i dodaj folder lub dysk do wyszukania.");
                continue;
            }
            let query = match Pattern::filename(pattern) {
                Ok(query) => query,
                Err(error) => {
                    self.report_error(error);
                    continue;
                }
            };
            self.record_search_phrase(pattern);
            return Some((SearchDefinition { pattern: pattern.to_owned(), roots, recursive }, query));
        }
        None
    }

    fn record_search_phrase(&mut self, phrase: &str) {
        let previous = self.settings.search_library.clone();
        if self.settings.search_library.record(phrase) {
            self.save_search_library(previous);
        }
    }

    fn save_search_library(&mut self, previous: SearchLibrary) -> bool {
        if let Err(error) = self.save_settings() {
            self.settings.search_library = previous;
            self.report_error(error);
            false
        } else {
            true
        }
    }

    unsafe fn choose_search_phrase(&mut self) -> Option<String> {
        loop {
            let rows = library_rows(&self.settings.search_library.history, String::as_str);
            match command_picker::show(self.hwnd, Mode::SearchHistory, &rows, &self.nvda) {
                Ok(Some(Target::SearchLibraryItem { index, action: HistoryAction::Open })) => {
                    return self.settings.search_library.history.get(index).cloned();
                }
                Ok(Some(Target::SearchLibraryItem { index, action: HistoryAction::Remove }))
                    if index < self.settings.search_library.history.len() =>
                {
                    let previous = self.settings.search_library.clone();
                    self.settings.search_library.history.remove(index);
                    if self.save_search_library(previous) {
                        self.notify("Usunięto frazę z historii.");
                    }
                }
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
                Ok(_) => return None,
            }
        }
    }

    pub(super) unsafe fn show_saved_searches(&mut self, panel: usize) {
        if let Some((definition, query)) = self.choose_saved_search() {
            self.browse_search(panel, definition, query);
        }
    }

    unsafe fn choose_saved_search(&mut self) -> Option<(SearchDefinition, Pattern)> {
        loop {
            let rows = library_rows(&self.settings.search_library.saved, |saved| &saved.name);
            match command_picker::show(self.hwnd, Mode::SavedSearches, &rows, &self.nvda) {
                Ok(Some(Target::SearchLibraryItem { index, action })) => {
                    let saved = self.settings.search_library.saved.get(index).cloned()?;
                    match action {
                        HistoryAction::Open => {
                            match Pattern::filename(&saved.definition.pattern) {
                                Ok(query) => {
                                    self.record_search_phrase(&saved.definition.pattern);
                                    return Some((saved.definition, query));
                                }
                                Err(error) => self.report_error(error),
                            }
                        }
                        HistoryAction::Remove => {
                            if confirm_yes_no(
                                self.hwnd,
                                "Usuń zapisane wyszukiwanie",
                                format!("Czy usunąć wyszukiwanie {}? Pliki pozostaną na dysku.", saved.name),
                                &self.nvda,
                            ) {
                                let previous = self.settings.search_library.clone();
                                self.settings.search_library.saved.remove(index);
                                if self.save_search_library(previous) {
                                    self.notify("Usunięto zapisane wyszukiwanie.");
                                }
                            }
                        }
                        HistoryAction::ShowFolder => {}
                    }
                }
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
                Ok(_) => return None,
            }
        }
    }

    unsafe fn save_search(&mut self, definition: &SearchDefinition) {
        if self.settings.search_library.saved.len() >= SAVED_LIMIT {
            self.notify(format!("Możesz zapisać maksymalnie {SAVED_LIMIT} wyszukiwań."));
            return;
        }
        let mut name = definition.pattern.clone();
        while let Some(input) = show_input_dialog(
            self.hwnd, "Zapisz wyszukiwanie", "Nazwa zapisanego wyszukiwania",
            &name, Some(&self.nvda),
        ) {
            name = input.trim().to_owned();
            if name.is_empty() {
                self.notify("Wpisz nazwę wyszukiwania.");
                continue;
            }
            if self.settings.search_library.saved.iter().any(|saved| saved.name.to_lowercase() == name.to_lowercase()) {
                self.notify("Wyszukiwanie o tej nazwie już istnieje.");
                continue;
            }
            let previous = self.settings.search_library.clone();
            self.settings.search_library.saved.push(SavedSearch { name, definition: definition.clone() });
            if self.save_search_library(previous) {
                self.notify("Zapisano wyszukiwanie.");
            }
            return;
        }
    }

    unsafe fn choose_wide_search_roots(
        &mut self,
        panel: usize,
        current: &[PathBuf],
    ) -> Option<Vec<PathBuf>> {
        let mut roots = current.to_vec();
        loop {
            let mut rows = Vec::new();
            if !roots.is_empty() {
                rows.push(Entry {
                    search_name: None,
                    target: Target::ApplySearchScope,
                    label: format!(
                        "Użyj tych folderów, liczba folderów: {}",
                        roots.len()
                    ),
                });
            }
            rows.extend(roots.iter().enumerate().map(|(index, root)| Entry {
                search_name: None,
                target: Target::Choice(index),
                label: format!("Pomiń folder w wyszukiwaniu: {}", root.display()),
            }));
            if roots.len() < SCOPE_LIMIT {
                rows.push(Entry {
                    search_name: None,
                    target: Target::AddSearchFolder,
                    label: "Dodaj folder lub dysk do zakresu…".to_owned(),
                });
            }
            match command_picker::show(self.hwnd, Mode::WideSearchScope, &rows, &self.nvda) {
                Ok(Some(Target::Choice(index))) if index < roots.len() => {
                    roots.remove(index);
                }
                Ok(Some(Target::AddSearchFolder)) => {
                    let initial = self.panels[panel]
                        .current_dir()
                        .map(|path| path.display().to_string())
                        .unwrap_or_default();
                    if let Some(input) = show_input_dialog(
                        self.hwnd,
                        "Dodaj folder do zakresu",
                        "Pełna ścieżka folderu lub dysku",
                        &initial,
                        Some(&self.nvda),
                    ) {
                        let root = PathBuf::from(input.trim());
                        if !valid_root(&root) {
                            self.notify("Wpisz pełną ścieżkę folderu lub dysku.");
                        } else if roots.contains(&root) {
                            self.notify("Ten folder już jest w zakresie.");
                        } else {
                            roots.push(root);
                        }
                    }
                }
                Ok(Some(Target::ApplySearchScope)) => return Some(roots),
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
                Ok(_) => return None,
            }
        }
    }

    pub(super) unsafe fn save_panel_search(&mut self, panel: usize) {
        if let Some(search) = &self.panels[panel].search_state {
            self.save_search(&search.definition.clone());
        }
    }

    pub(super) unsafe fn show_search_details(&self, index: usize) {
        let panel = &self.panels[index];
        let Some(search) = &panel.search_state else { return; };
        let report = &search.report;
        let mut lines = vec![
            format!("Wzorzec: {}", search.definition.pattern),
            if search.definition.recursive { "Szukano z podfolderami." } else { "Szukano bez podfolderów." }.to_owned(),
            format!("Liczba wyników: {}.", panel.entries.iter().filter(|e| e.is_operable()).count()),
        ];
        lines.extend(search.definition.roots.iter().map(|p| format!("Wybrany folder {}", p.display())));
        lines.extend(report.skipped.iter().cloned());
        if report.omission_count > report.skipped.len() {
            lines.push(format!("Pozostałe pominięte ścieżki: {}.", report.omission_count - report.skipped.len()));
        }
        if report.truncated {
            lines.push(format!("Osiągnięto limit {RESULT_LIMIT} wyników. Nie sprawdzono pozostałej części zakresu. Zawęź wyszukiwanie."));
        }
        show_info_prompt(self.hwnd, "Zakres wyszukiwania i pominięte miejsca", lines, Some(&self.nvda));
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn wide_search_requires_explicit_windows_paths() {
        assert!(valid_root(Path::new(r"C:\Pobrane")));
        assert!(valid_root(Path::new(r"\\Serwer\Folder")));
        assert!(!valid_root(Path::new(r"C:Pobrane")));
        assert!(!valid_root(Path::new("Pobrane")));
        assert!(!valid_root(Path::new(r"\\.\COM1")));
        assert!(valid_root(Path::new(r"\\?\Volume{01234567-89ab-cdef-0123-456789abcdef}\folder")));
        assert!(!valid_root(Path::new(r"\\?\Volume{invalid}\folder")));
        assert!(!valid_root(Path::new(r"\\?\GLOBALROOT\Device\Harddisk0")));
    }

    #[test]
    fn matching_results_list_nearby_files_first() {
        let root = unique_temp_file_path("amigafm-search-test", "Kolejność").unwrap();
        let nearby = root.join("1");
        let distant = root.join("2");
        fs::create_dir_all(nearby.join("jeden").join("dwa")).unwrap();
        fs::create_dir_all(&distant).unwrap();
        let first = nearby.join("Z raport.txt");
        let second = nearby.join("jeden").join("B raport.txt");
        let third = nearby.join("jeden").join("dwa").join("A raport.txt");
        let fourth = distant.join("W raport.txt");
        let matching_folder = nearby.join("Raporty");
        for path in [&first, &second, &third, &fourth] {
            fs::write(path, b"").unwrap();
        }
        fs::create_dir(&matching_folder).unwrap();
        let query = Pattern::filename("raport").unwrap();
        let canceled = AtomicBool::new(false);
        let mut definition = SearchDefinition {
            pattern: "raport".into(), roots: vec![nearby.clone(), distant, nearby.join("jeden")], recursive: false,
        };
        let paths = |d: &SearchDefinition| {
            let (mut entries, _) = d.scan(&query, false, &canceled);
            d.sort(&mut entries, PanelSort::default());
            assert_eq!(entries[0].kind, EntryKind::Directory);
            assert_eq!(entries[1].kind, EntryKind::File);
            entries.into_iter().map(|row| row.path.unwrap()).collect::<Vec<_>>()
        };
        let exact = paths(&definition);
        definition.recursive = true;
        let recursive = paths(&definition);
        fs::remove_dir_all(&root).unwrap();
        assert_eq!(exact, [matching_folder.clone(), first.clone(), fourth.clone(), second.clone()]);
        assert_eq!(recursive, [matching_folder, first, second, third, fourth]);
    }

    #[test]
    fn search_panel_keeps_full_paths_marks_and_original_location_across_queries() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let original = PanelLocation::Drives;
        app.panels[0].location = original.clone();
        let target = PanelLocation::Filesystem(PathBuf::from(r"D:\Cel"));
        app.panels[1].location = target.clone();
        let folder = PathBuf::from(r"C:\Pierwszy\Album");
        let song = folder.join("plik.wav");
        let other = PathBuf::from(r"C:\Drugi\plik.wav");
        let definition = SearchDefinition {
            pattern: "*".into(), roots: vec![PathBuf::from(r"C:\Pierwszy"), PathBuf::from(r"C:\Drugi")],
            recursive: true,
        };
        app.panels[0].begin_search(definition.clone(), Pattern::filename("*").unwrap());
        app.panels[0].entries = [&song, &other, &folder].into_iter().map(|path| PanelEntry {
            name: display_name(path),
            kind: if path == &folder { EntryKind::Directory } else { EntryKind::File },
            path: Some(path.clone()), ..PanelEntry::loading()
        }).collect();
        app.panels[0].selected = 0;
        let removed = HashSet::from([folder.clone()]);
        assert_eq!(app.panels[0].preferred_path_after_removal(&removed), Some(other.clone()));
        app.panels[0].selected = 1;
        assert_eq!(app.recursive_targets(0).unwrap(), [other.clone()]);
        assert!(app.panels[0].includes_local_path(&other));
        assert!(app.panels[0].includes_local_path(&song));
        assert_eq!(app.focused_media_preview_source().unwrap().path(), other);
        assert!(app.menu_command_available(0, IDM_SAVE_SEARCH));
        assert!(app.menu_command_available(0, IDM_SEARCH_DETAILS));
        assert!(!app.menu_command_available(1, IDM_SAVE_SEARCH));
        for action in [PanelAction::Copy, PanelAction::Move, PanelAction::DeletePermanently, PanelAction::ExitSearch] {
            assert_eq!(app.action_unavailable(0, action), None);
        }
        app.panels[0].marked.extend([song.clone(), other.clone()]);
        assert_eq!(app.recursive_targets(0).unwrap().len(), 2);
        app.panels[0].marked.insert(folder.clone());
        let targets = app.recursive_targets(0).unwrap();
        assert_eq!(targets.len(), 2);
        assert!(targets.contains(&folder) && targets.contains(&other));
        assert!(!targets.contains(&song));
        let next = SearchDefinition { pattern: "*.wav".into(), recursive: false, ..definition };
        app.panels[0].begin_search(next, Pattern::filename("*.wav").unwrap());
        assert!(!app.panels[0].includes_local_path(&song));
        assert!(app.panels[0].includes_local_path(&other));
        assert!(app.panels[0].marked.is_empty());
        assert_eq!(app.panels[0].saved_location(), &original);
        assert_eq!(app.panels[0].leave_search().unwrap().location(), &original);
        assert!(!app.panels[0].is_search_active());
        assert_eq!(app.panels[1].location, target);
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn missing_search_root_does_not_hide_other_results_and_refresh_drops_moved_files() {
        let root = unique_temp_file_path("amigafm-search-test", "refresh").unwrap();
        let folder = root.join("source");
        fs::create_dir_all(&folder).unwrap();
        let file = folder.join("test.txt");
        fs::write(&file, b"example").unwrap();
        let definition = SearchDefinition {
            pattern: "*.txt".into(), roots: vec![root.join("missing"), folder], recursive: true,
        };
        let query = Pattern::filename(&definition.pattern).unwrap();
        let cancel = AtomicBool::new(false);
        let (rows, report) = definition.scan(&query, false, &cancel);
        assert_eq!(report.omission_count, 1);
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].path.as_ref(), Some(&file));
        fs::rename(&file, root.join("moved.txt")).unwrap();
        assert!(definition.scan(&query, false, &cancel).0.is_empty());
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn removing_and_renaming_results_does_not_walk_the_folders_again() {
        let dir = tempfile::tempdir().unwrap();
        let root = dir.path().join("Zakres");
        let folder = root.join("raporty");
        fs::create_dir_all(&folder).unwrap();
        let [first, second, third, nested] =
            [root.join("raport 1.txt"), root.join("raport 2.txt"), root.join("raport 3.txt"), folder.join("raport 4.txt")];
        for path in [&first, &second, &third, &nested] {
            fs::write(path, b"abc").unwrap();
        }
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        unsafe {
            let parent = CreateWindowExW(0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 800, 600,
                null_mut(), null_mut(), GetModuleHandleW(null()), null());
            assert!(!parent.is_null());
            app.hwnd = parent;
            app.create_controls().unwrap();
            let load = |app: &mut AppState| {
                let start = Instant::now();
                while app.panels[0].loading {
                    assert!(start.elapsed() < Duration::from_secs(20));
                    app.process_panel_load_messages();
                    thread::sleep(Duration::from_millis(1));
                }
                app.panels[0].entries.iter().filter_map(|row| row.path.clone()).collect::<Vec<_>>()
            };
            let definition = SearchDefinition { pattern: "raport".into(), roots: vec![root.clone()], recursive: true };
            app.panels[0].begin_search(definition.clone(), Pattern::filename("raport").unwrap());
            app.start_panel_load(0, None);
            assert_eq!(load(&mut app), [folder.clone(), first.clone(), second.clone(), third.clone(), nested.clone()]);

            // Only a new walk can notice this file.
            let unseen = root.join("raport 0.txt");
            fs::write(&unseen, b"").unwrap();
            fs::remove_file(&second).unwrap();
            fs::write(&third, b"abcdef").unwrap();
            app.panels[0].select_path(&second);
            app.panels[0].marked.extend([first.clone(), second.clone()]);
            app.refresh_after_deletion(0, &HashSet::from([second.clone()])).unwrap();
            assert_eq!(load(&mut app), [folder.clone(), first.clone(), third.clone(), nested.clone()]);
            assert_eq!(app.panels[0].selected_entry().unwrap().path.as_ref(), Some(&third));
            assert_eq!(app.panels[0].selected_entry().unwrap().size_bytes, Some(6));
            assert_eq!(app.panels[0].marked, HashSet::from([first.clone()]));

            let renamed = root.join("raporty 2026");
            fs::rename(&folder, &renamed).unwrap();
            assert!(app.follow_panel_rename(0, &folder, &renamed));
            let moved = renamed.join("raport 4.txt");
            assert_eq!(load(&mut app), [renamed.clone(), first.clone(), third.clone(), moved.clone()]);
            assert_eq!(app.panels[0].selected_entry().unwrap().path.as_ref(), Some(&renamed));

            let outside = root.join("inny.txt");
            fs::rename(&first, &outside).unwrap();
            assert!(app.follow_panel_rename(0, &first, &outside));
            assert_eq!(load(&mut app), [renamed.clone(), third.clone(), moved.clone()]);

            app.refresh_known_items(0, None, &[dir.path().join("Kopie").join("raport 3.txt")]).unwrap();
            assert_eq!(load(&mut app).len(), 3);
            app.refresh_known_items(0, None, &[root.join("raport 3 kopia.txt")]).unwrap();
            assert_eq!(load(&mut app), [renamed, unseen, third, moved]);
            DestroyWindow(parent);
        }
        // Paths typed in another letter case and folders merged from above count too.
        let definition = SearchDefinition { pattern: "*".into(), roots: vec![PathBuf::from(r"C:\A\B")], recursive: true };
        assert!(definition.touches(Path::new(r"c:\a\b\plik.txt")));
        assert!(definition.touches(Path::new(r"C:\A")));
        assert!(!definition.touches(Path::new(r"C:\A\C")));
    }

    #[test]
    fn search_settings_keep_distinct_history_and_a_saved_definition() {
        let mut settings = AppSettings::default();
        let library = &mut settings.search_library;
        assert!(library.record("Raport"));
        assert!(library.record("*.mp3"));
        assert!(library.record("Raport"));
        assert!(!library.record("Raport"));
        library.saved.push(SavedSearch {
            name: "Dźwięk".to_owned(),
            definition: SearchDefinition {
                pattern: "*.mp3".to_owned(),
                roots: vec![PathBuf::from(r"D:\Dźwięk")],
                recursive: true,
            },
        });
        let json = serde_json::to_string(&persist_app_settings(&settings).unwrap()).unwrap();
        let restored: PersistedAppSettings = serde_json::from_str(&json).unwrap();
        let library = restored.into_runtime().search_library;
        assert_eq!(library.history, ["Raport", "*.mp3"]);
        assert_eq!(library.saved[0].name, "Dźwięk");
        assert!(library.saved[0].definition.recursive);
        assert_eq!(library.saved[0].definition.roots, [PathBuf::from(r"D:\Dźwięk")]);
        let legacy: PersistedAppSettings = serde_json::from_str("{}").unwrap();
        assert!(legacy.into_runtime().search_library.is_empty());
    }
}
