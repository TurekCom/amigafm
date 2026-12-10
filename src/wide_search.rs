use std::path::{Component, Prefix};

use super::command_picker::{self, Entry, Mode, Target};
use super::file_results::{ResultMutation, ResultView};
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
    roots: Vec<PathBuf>,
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

#[derive(Default)]
struct Matches {
    paths: Vec<PathBuf>,
    folders: HashSet<PathBuf>,
    skipped: Vec<String>,
    omission_count: usize,
    truncated: bool,
}

fn scope_rank(roots: &[PathBuf], recursive: bool, path: &Path) -> Option<(usize, usize)> {
    roots.iter().enumerate().find_map(|(index, root)| {
        let depth = path.strip_prefix(root).ok()?.components().count();
        (depth == 1 || recursive && depth > 1).then_some((index, depth))
    })
}

fn result_order(roots: &[PathBuf], recursive: bool, paths: &mut [PathBuf]) {
    paths.sort_by_cached_key(|path| {
        (scope_rank(roots, recursive, path), display_name(path).to_lowercase(), path.clone())
    });
}

fn result_row(index: usize, path: &Path, announce_folder: bool) -> Entry {
    let name = display_name(path);
    Entry {
        target: Target::SearchResult { index, show_folder: false },
        label: if announce_folder { format!("{name}, folder {}", path.parent().unwrap_or(path).display()) } else { name.clone() },
        search_name: Some(name),
    }
}

impl Matches {
    fn reconcile_undo(&mut self, changes: &file_undo::Changes, definition: &SearchDefinition, query: &Pattern) {
        let included = |path: &Path| {
            search_name_matches(query, path) && scope_rank(&definition.roots, definition.recursive, path).is_some()
        };
        let mut seen = HashSet::new();
        self.paths = self.paths.drain(..).filter_map(|path| changes.current_path(path))
            .filter(|path| included(path) && seen.insert(path.clone())).collect();
        self.folders = self.folders.drain().filter_map(|path| changes.current_path(path))
            .filter(|path| seen.contains(path)).collect();
        result_order(&definition.roots, definition.recursive, &mut self.paths);
    }

    fn scan(
        roots: &[PathBuf],
        query: &Pattern,
        recursive: bool,
        show_hidden: bool,
        canceled: &AtomicBool,
    ) -> Self {
        let mut result = Self::default();
        let mut seen = HashSet::new();
        for root in roots {
            let first = result.paths.len();
            let walked = walk_filesystem_entries(
                root,
                recursive,
                show_hidden,
                canceled,
                |path, metadata| {
                    if search_name_matches(query, &path) && !seen.contains(&path) {
                        if result.paths.len() == RESULT_LIMIT {
                            result.truncated = true;
                            return false;
                        }
                        seen.insert(path.clone());
                        if metadata.is_dir() {
                            result.folders.insert(path.clone());
                        }
                        result.paths.push(path);
                    }
                    true
                },
                |path, error| {
                    result.omission_count += 1;
                    if result.skipped.len() < OMISSION_LIMIT {
                        result.skipped.push(skipped_message(path, error));
                    }
                },
            );
            if let Err(error) = walked {
                result.omission_count += 1;
                if result.skipped.len() < OMISSION_LIMIT {
                    result.skipped.push(skipped_message(root, &error));
                }
            }
            result.paths[first..].sort_by_cached_key(|path| {
                let depth = path.strip_prefix(root).map_or(0, |relative| relative.components().count());
                (depth, display_name(path).to_lowercase(), path.clone())
            });
            if result.truncated || canceled.load(Ordering::Relaxed) {
                break;
            }
        }
        result
    }

    fn file(&self, index: usize) -> Option<&Path> {
        self.paths.get(index).filter(|path| !self.folders.contains(*path)).map(PathBuf::as_path)
    }

    fn preferred(&self, path: Option<&Path>) -> Option<Target> {
        let path = path?;
        self.paths.iter().position(|candidate| candidate == path)
            .map(|index| Target::SearchResult { index, show_folder: false })
    }

    fn rows(&self, announce_folder: bool) -> Vec<Entry> {
        let mut result: Vec<_> = self
            .paths
            .iter()
            .enumerate()
            .map(|(index, path)| result_row(index, path, announce_folder))
            .collect();
        let details = if result.is_empty() {
            "Brak wyników. Sprawdź zakres i pominięte miejsca…"
        } else {
            "Zakres i pominięte miejsca…"
        };
        result.push(Entry {
            search_name: None,
            target: Target::SearchScopeDetails,
            label: details.to_owned(),
        });
        result
    }

    fn details(&self, roots: &[PathBuf], recursive: bool) -> Vec<String> {
        let mut lines = vec![
            if recursive {
                "Szukano z podfolderami."
            } else {
                "Szukano w wybranych folderach."
            }
            .to_owned(),
            format!("Liczba wyników: {}.", self.paths.len()),
        ];
        lines.extend(
            roots
                .iter()
                .map(|path| format!("Wybrany folder {}", path.display())),
        );
        lines.extend(self.skipped.iter().cloned());
        if self.omission_count > self.skipped.len() {
            lines.push(format!(
                "Pozostałe pominięte ścieżki: {}.",
                self.omission_count - self.skipped.len()
            ));
        }
        if self.truncated {
            lines.push(format!("Osiągnięto limit {RESULT_LIMIT} wyników. Nie sprawdzono pozostałej części zakresu. Zawęź wyszukiwanie."));
        }
        lines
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
        if matches!(prefix.kind(), Prefix::Disk(_) | Prefix::VerbatimDisk(_) | Prefix::UNC(..) | Prefix::VerbatimUNC(..)))
}

fn library_rows<T>(items: &[T], label: impl Fn(&T) -> &str) -> Vec<Entry> {
    items.iter().enumerate().map(|(index, item)| Entry {
        search_name: None,
        target: Target::SearchLibraryItem { index, action: HistoryAction::Open },
        label: label(item).to_owned(),
    }).collect()
}

impl AppState {
    pub(super) unsafe fn show_wide_search(&mut self, panel: usize) {
        let roots = self.panels[panel].current_dir_owned().filter(|root| valid_root(root))
            .or_else(|| panel_navigation::windows_folder(&FOLDERID_Profile).ok().filter(|root| valid_root(root)))
            .into_iter().collect();
        if let Some((definition, query)) = self.prompt_for_search(panel, roots, String::new()) {
            self.browse_search(panel, definition, query);
        }
    }

    unsafe fn browse_search(&mut self, panel: usize, mut definition: SearchDefinition, mut query: Pattern) {
        while let Some(next) = self.show_wide_search_results(panel, &definition, query) {
            (definition, query) = next;
        }
    }

    unsafe fn prompt_for_search(
        &mut self,
        panel: usize,
        mut roots: Vec<PathBuf>,
        mut draft: String,
    ) -> Option<(SearchDefinition, Pattern)> {
        while let Some(action) = show_search_dialog(
            self.hwnd,
            Some(&self.nvda),
            &roots,
            &draft,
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
                    (phrase, true)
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

    unsafe fn scan_wide_search(&mut self, definition: &SearchDefinition, query: &Pattern) -> Option<Matches> {
        let recursive = definition.recursive;
        let roots = definition.roots.clone();
        let folder_labels = roots.iter().map(|root| root.display().to_string()).collect();
        let query = query.clone();
        let show_hidden = self.view_options.show_hidden;
        match run_read_only_worker(self.hwnd, "Wyszukiwanie w wybranych folderach", folder_labels, &self.nvda,
            move |canceled| Matches::scan(&roots, &query, recursive, show_hidden, canceled),
        ) {
            Ok(result) => result,
            Err(error) => {
                self.report_error(error);
                None
            }
        }
    }

    unsafe fn show_wide_search_results(
        &mut self,
        panel: usize,
        definition: &SearchDefinition,
        query: Pattern,
    ) -> Option<(SearchDefinition, Pattern)> {
        let roots = &definition.roots;
        let recursive = definition.recursive;
        let mut matches = self.scan_wide_search(definition, &query)?;
        let mut view = ResultView::default();
        let mut preferred = None;
        let search_keys = self.settings.keyboard_shortcuts.labels(PanelAction::Search);
        let repeat_search = Entry {
            label: if search_keys.is_empty() { "Zmień wyszukiwanie…".to_owned() } else { format!("Zmień wyszukiwanie…, {search_keys}") },
            search_name: Some("Zmień wyszukiwanie".to_owned()),
            target: Target::SearchAgain,
        };
        loop {
            let mut rows = matches.rows(self.view_options.announce_collection_folder);
            rows.extend([
                Entry { search_name: None, target: Target::SaveSearch, label: "Zapisz wyszukiwanie…".to_owned() },
                Entry { search_name: None, target: Target::FileResultFilters(None), label: "Szybkie filtry…".to_owned() },
                Entry { search_name: None, target: Target::FileResultCommands, label: "Operacje na wynikach…".to_owned() },
                repeat_search.clone(),
            ]);
            let (mut selection, position) = match command_picker::show_file_results(
                self.hwnd,
                Mode::WideSearchResults,
                &rows,
                &matches.paths,
                Some(&matches.folders),
                preferred,
                &self.nvda,
                self.view_options,
                &self.settings.keyboard_shortcuts,
                &self.settings.quick_filters,
                &mut view,
                self.file_undo.unavailable(),
            ) {
                Ok(result) => result,
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
            };
            let mut focused = position.focused.and_then(|index| matches.paths.get(index)).cloned();
            preferred = matches.preferred(focused.as_deref());
            if selection == Some(Target::FileResultCommands) {
                let files = position.files(Mode::WideSearchResults, |index| matches.file(index));
                let extra = (repeat_search.clone(), "Wróć do wzorca i ustawień zakresu wyszukiwania");
                match self.choose_file_result_command(&files, &view.marked, Some(extra)) {
                    Ok(Some(command)) => selection = Some(command),
                    Ok(None) => continue,
                    Err(error) => { self.report_error(error); continue; }
                }
            }
            match selection {
                Some(Target::SearchAgain) => {
                    if let Some(next) = self.prompt_for_search(panel, definition.roots.clone(), definition.pattern.clone()) {
                        return Some(next);
                    }
                }
                Some(Target::FileResultCommand(command)) => {
                    let files = position.files(Mode::WideSearchResults, |index| matches.file(index));
                    let action = command.prepare(&files, &mut view.marked, clipboard_files::has_file_paths());
                    match self.run_file_result_action(panel, action) {
                        ResultMutation::Copied(copied) => {
                            view.marked.retain(|path| !copied.contains(path));
                        }
                        ResultMutation::Moved(moved) => {
                            if let Some(index) = position.focused && focused.as_ref().is_some_and(|path| moved.contains(path)) {
                                focused = super::changed_files::neighboring_file(&matches.paths, &position.visible, index, |path| !moved.contains(path));
                            }
                            matches.paths.retain(|path| !moved.contains(path));
                            matches.folders.retain(|path| !moved.contains(path));
                            view.marked.retain(|path| !moved.contains(path));
                        }
                        ResultMutation::Undone(changes) => {
                            view.reconcile_undo(&mut focused, &changes);
                            if roots.iter().any(|root| changes.touched(root)) {
                                if let Some(scanned) = self.scan_wide_search(definition, &query) {
                                    matches = scanned;
                                } else {
                                    matches.reconcile_undo(&changes, definition, &query);
                                }
                                if focused.as_deref().is_none_or(|path| matches.preferred(Some(path)).is_none()) {
                                    focused = changes.restored_paths().find(|path| matches.preferred(Some(path)).is_some())
                                        .map(Path::to_path_buf);
                                }
                                view.marked.retain(|path| matches.paths.contains(path));
                            }
                        }
                        ResultMutation::Focused(path) => focused = Some(path),
                        ResultMutation::None | ResultMutation::Renamed(..) => {}
                    }
                    preferred = matches.preferred(focused.as_deref());
                }
                Some(Target::FileResultFilters(index)) => {
                    let path = index.and_then(|index| matches.paths.get(index)).or(focused.as_ref());
                    if let Some(filter) = self.choose_file_result_filter(
                        path.map(PathBuf::as_path), view.filter.is_some(), Mode::FileResultFilters { search: true },
                    ) {
                        self.nvda.speak_non_interrupting(view.apply_filter(filter));
                    }
                }
                Some(Target::SaveSearch) => {
                    self.save_search(definition);
                    preferred = Some(Target::SaveSearch);
                }
                Some(Target::SearchScopeDetails) => {
                    show_info_prompt(
                        self.hwnd,
                        "Zakres wyszukiwania i pominięte miejsca",
                        matches.details(roots, recursive),
                        Some(&self.nvda),
                    );
                    preferred = Some(Target::SearchScopeDetails);
                }
                Some(Target::SearchResult { index, show_folder }) => {
                    let Some(path) = matches.paths.get(index).cloned() else {
                        return None;
                    };
                    if show_folder {
                        if let Some(parent) = path.parent().filter(|parent| parent.is_dir()) {
                            self.open_local_location(panel, parent.to_path_buf(), Some(path));
                            return None;
                        }
                    } else if path.is_dir() {
                        self.open_local_location(panel, path, None);
                        return None;
                    } else if path.is_file() {
                        match self.open_and_record_local_file(&path) {
                            Ok(()) => self.notify(format!("Otwieram {}", display_name(&path))),
                            Err(error) => self.report_error(error),
                        }
                        return None;
                    }
                    self.notify_non_interrupting("Wynik jest niedostępny.");
                    preferred = Some(Target::SearchResult {
                        index,
                        show_folder: false,
                    });
                }
                _ => return None,
            }
        }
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
        let scope = [nearby, distant];
        let exact = Matches::scan(&scope, &query, false, false, &canceled);
        let recursive = Matches::scan(&scope, &query, true, false, &canceled);
        fs::remove_dir_all(&root).unwrap();
        assert_eq!(exact.paths, [matching_folder.clone(), first.clone(), fourth.clone()]);
        assert_eq!(recursive.paths, [matching_folder, first.clone(), second, third, fourth]);
        assert_eq!(recursive.file(0), None);
        assert_eq!(recursive.file(1), Some(first.as_path()));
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
