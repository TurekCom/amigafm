use super::*;
use command_picker::{Entry, Mode, Target};
use windows_sys::Win32::Storage::FileSystem::GetLogicalDrives;

const HISTORY_LIMIT: usize = 64;
// Each list can have up to 2000 rows.
const RESULTS_LIMIT: usize = 4;

#[derive(Clone)]
pub(super) enum Position {
    Path(PathBuf),
    Named(EntryKind, String),
}

impl Position {
    fn at(entry: &PanelEntry) -> Self {
        entry
            .path
            .clone()
            .map_or_else(|| Self::Named(entry.kind, entry.name.clone()), Self::Path)
    }
}

#[derive(Clone)]
pub(super) struct Visit {
    location: PanelLocation,
    selection: Option<Position>,
    results: Option<Arc<SearchResults>>,
}

#[derive(Clone)]
pub(super) struct SearchResults {
    state: SearchState,
    entries: Vec<PanelEntry>,
}

impl SearchResults {
    fn follow_local_moves(&mut self, changes: &file_undo::Changes, moves: &file_undo::Moves<'_>) {
        self.state.origin.follow_local_moves(changes, moves);
        for root in &mut self.state.definition.roots {
            moves.follow(root);
        }
        for entry in &mut self.entries {
            if let Some(path) = &mut entry.path {
                moves.follow(path);
            }
        }
    }

    // The selected result, or the nearest one that is still among the checked rows.
    pub(super) fn landing(&self, selected: &Path, checked: &[PanelEntry]) -> Option<PathBuf> {
        let left: HashSet<_> = checked.iter().filter_map(|entry| entry.path.as_deref()).collect();
        let row = self.entries.iter().position(|entry| entry.path.as_deref() == Some(selected))?;
        let (before, after) = self.entries.split_at(row);
        after.iter().chain(before.iter().rev()).filter_map(|entry| entry.path.as_ref())
            .find(|path| left.contains(path.as_path()))
            .cloned()
    }
}

impl Visit {
    pub(super) fn location(&self) -> &PanelLocation {
        &self.location
    }

    pub(super) fn from_panel(panel: &PanelModel) -> Self {
        Self::to_location(panel.location.clone(), panel.selected_entry().map(Position::at))
    }

    pub(super) fn follow_local_moves(&mut self, changes: &file_undo::Changes, moves: &file_undo::Moves<'_>) {
        self.location.follow_local_moves(changes);
        if let Some(results) = &mut self.results {
            Arc::make_mut(results).follow_local_moves(changes, moves);
        }
        if !matches!(self.location, PanelLocation::Remote(_))
            && let Some(Position::Path(path)) = &mut self.selection
        {
            changes.follow_moves(path);
        }
    }

    pub fn to_location(location: PanelLocation, selection: Option<Position>) -> Self {
        Self {
            location,
            selection,
            results: None,
        }
    }
}

#[derive(Default)]
pub(super) struct PanelHistory {
    visits: Vec<Visit>,
    cursor: Option<usize>,
    pending: Option<usize>,
    // A folder opened from the results at the cursor has not loaded, so going back means the results.
    left_results: bool,
}

impl PanelHistory {
    fn follow_local_moves(&mut self, changes: &file_undo::Changes) {
        let moves = changes.moves();
        for visit in &mut self.visits {
            visit.follow_local_moves(changes, &moves);
        }
    }

    pub fn save_cursor(&mut self, entry: Option<&PanelEntry>) {
        if self.left_results {
            return;
        }
        if let (Some(cursor), Some(entry)) = (self.cursor, entry) {
            self.visits[cursor].selection = Some(Position::at(entry));
        }
    }

    // The panel shows kept results again, also after a folder that did not open and without a step.
    fn finish_step(&mut self) {
        self.left_results = false;
        if let Some(target) = self.pending.take() {
            self.cursor = Some(target);
        }
    }

    fn next_index(&self, forward: bool) -> Option<usize> {
        let cursor = self.cursor?;
        if forward {
            (cursor + 1 < self.visits.len()).then_some(cursor + 1)
        } else if self.left_results {
            Some(cursor)
        } else {
            cursor.checked_sub(1)
        }
    }

    pub fn can_step(&self, forward: bool) -> bool {
        self.pending.is_none() && self.next_index(forward).is_some()
    }

    pub fn retarget(&mut self, location: &PanelLocation) {
        if self
            .pending
            .is_some_and(|target| self.visits[target].location != *location)
        {
            self.pending = None;
        }
    }

    fn start_step(&mut self, forward: bool) -> Option<Visit> {
        if self.pending.is_some() {
            return None;
        }
        let target = self.next_index(forward)?;
        self.pending = Some(target);
        Some(self.visits[target].clone())
    }

    fn at_results(&self) -> bool {
        self.cursor.is_some_and(|cursor| self.visits[cursor].results.is_some())
    }

    // Leaving search results for a folder makes them a place to go back to.
    fn keep_results(&mut self, visit: Visit) {
        if let Some(cursor) = self.cursor.filter(|_| self.at_results()) {
            self.visits[cursor] = visit;
            self.left_results = true;
            return;
        }
        if self.pending.is_some() {
            return;
        }
        self.push(visit);
        self.left_results = true;
        let mut kept = 0;
        for index in (0..self.visits.len()).rev() {
            kept += usize::from(self.visits[index].results.is_some());
            if kept > RESULTS_LIMIT {
                self.visits.remove(index);
                self.cursor = self.cursor.map(|cursor| cursor - 1);
                return;
            }
        }
    }

    // Closing results opened from the history steps back to the place they were started from.
    pub fn close_results(&mut self, origin: &Visit) {
        if self.at_results() {
            self.pending = self.next_index(false).filter(|&index| self.visits[index].location == origin.location);
        }
    }

    fn push(&mut self, visit: Visit) {
        if let Some(cursor) = self.cursor {
            self.visits.truncate(cursor + 1);
        }
        self.visits.push(visit);
        if self.visits.len() > HISTORY_LIMIT {
            self.visits.remove(0);
        }
        self.cursor = Some(self.visits.len() - 1);
    }

    pub fn cancel_failed_step(&mut self) -> Option<Visit> {
        self.pending.take()?;
        self.cursor.map(|cursor| self.visits[cursor].clone())
    }

    pub fn current(&self) -> Option<Visit> {
        self.cursor.map(|cursor| self.visits[cursor].clone())
    }

    pub fn loaded(&mut self, location: &PanelLocation, entry: Option<&PanelEntry>) {
        self.left_results = false;
        let selection = entry.map(Position::at);
        if let Some(target) = self.pending.take()
            && self.visits[target].location == *location
        {
            self.cursor = Some(target);
            self.visits[target].selection = selection;
            return;
        }
        if let Some(cursor) = self.cursor
            && self.visits[cursor].location == *location
            && self.visits[cursor].results.is_none()
        {
            self.visits[cursor].selection = selection;
            return;
        }
        self.push(Visit::to_location(location.clone(), selection));
    }
}

impl PanelModel {
    // Close the results, but let the history return to a finished list.
    pub(super) fn leave_search_for_folder(&mut self) {
        let selection = self.selected_entry().map(Position::at);
        let finished = !self.loading && !self.search_in_progress;
        let entries = std::mem::take(&mut self.entries);
        if let Some(state) = self.search_state.take() {
            if finished && entries.iter().any(PanelEntry::is_operable) {
                let location = PanelLocation::Filesystem(state.definition.roots[0].clone());
                self.history.keep_results(Visit { location, selection, results: Some(Arc::new(SearchResults { state, entries })) });
            }
            self.marked.clear();
            self.search_in_progress = false;
        } else {
            self.entries = entries;
        }
    }
}

impl PanelLocation {
    pub(super) fn follow_local_moves(&mut self, changes: &file_undo::Changes) -> bool {
        match self {
            Self::Filesystem(path) => changes.follow_moves(path),
            Self::Archive(archive) => changes.follow_moves(&mut archive.archive_path),
            _ => false,
        }
    }
}

pub(super) fn windows_folder(id: &windows::core::GUID) -> windows::core::Result<PathBuf> {
    use std::ffi::OsString;
    use std::os::windows::ffi::OsStringExt;
    use windows::Win32::System::Com::CoTaskMemFree;
    use windows::Win32::UI::Shell::{KF_FLAG_DONT_VERIFY, SHGetKnownFolderPath};

    let path = unsafe { SHGetKnownFolderPath(id, KF_FLAG_DONT_VERIFY, None)? };
    let folder = unsafe { PathBuf::from(OsString::from_wide(path.as_wide())) };
    unsafe { CoTaskMemFree(Some(path.0.cast())) };
    Ok(folder)
}

impl AppState {
    pub(super) unsafe fn retarget_local_panels(&mut self, changes: &file_undo::Changes) -> [bool; 2] {
        let mut reloaded = [false; 2];
        if !changes.iter().any(|change| matches!(change, file_undo::PathChange::Moved { .. })) {
            return reloaded;
        }
        for (index, reloaded) in reloaded.iter_mut().enumerate() {
            let panel = &mut self.panels[index];
            panel.history.follow_local_moves(changes);
            panel.filter.follow_local_moves(changes);
            changes.follow_moves(&mut panel.last_filesystem_path);
            let mut scope_changed = false;
            if let Some(search) = &mut panel.search_state {
                search.origin.follow_local_moves(changes, &changes.moves());
                for root in &mut search.definition.roots {
                    scope_changed |= changes.follow_moves(root);
                }
            }
            if !panel.location.follow_local_moves(changes) && !scope_changed {
                continue;
            }
            if let PanelLocation::Filesystem(path) = &panel.location {
                panel.last_filesystem_path = path.clone();
            }
            for entry in &mut panel.entries {
                if let Some(path) = &mut entry.path {
                    changes.follow_moves(path);
                }
            }
            panel.marked = panel.marked.drain().map(|mut path| {
                changes.follow_moves(&mut path);
                path
            }).collect();
            panel.range_selection = None;
            let preferred = panel.pending_select.take().map(|mut path| {
                changes.follow_moves(&mut path);
                path
            }).or_else(|| panel.selected_entry().and_then(|entry| entry.path.clone()));
            *reloaded = true;
            if let Err(error) = self.refresh_panel_after_mutation(index, preferred) {
                self.report_error(error);
            }
        }
        reloaded
    }

    pub(super) unsafe fn show_drive_picker(&mut self, panel_index: usize) {
        let drives = GetLogicalDrives();
        let mut entries: Vec<_> = drive_letters(drives)
            .map(|letter| Entry {
                search_name: None,
                target: Target::Drive(letter),
                label: format!("Dysk {}", char::from(letter)),
            })
            .collect();
        entries.push(Entry { search_name: None, target: Target::Choice(0), label: crate::partitions::TITLE.into() });
        let preferred = self.panels[panel_index]
            .current_dir()
            .and_then(|path| {
                let std::path::Component::Prefix(prefix) = path.components().next()? else {
                    return None;
                };
                let std::path::Prefix::Disk(letter) = prefix.kind() else {
                    return None;
                };
                Some(Target::Drive(letter))
            })
            .or_else(|| entries.first().map(|entry| entry.target));
        match command_picker::show_at(
            self.hwnd,
            Mode::Drives(panel_index),
            &entries,
            preferred,
            &self.nvda,
        ) {
            Ok(Some(Target::Choice(0))) => self.show_partitions(panel_index),
            Ok(Some(Target::Drive(letter))) => {
                self.open_local_location(
                    panel_index,
                    PathBuf::from(format!("{}:\\", char::from(letter))),
                    None,
                );
            }
            Ok(_) => {}
            Err(error) => self.report_error(error),
        }
    }

    pub(super) unsafe fn go_to_path(&mut self, panel_index: usize) {
        let base = self.panels[panel_index].current_dir_owned();
        let mut initial = base
            .as_deref()
            .map(|path| path.to_string_lossy().into_owned())
            .unwrap_or_default();
        let mut reason: Option<String> = None;
        loop {
            let Some(value) = show_input_dialog_again(
                self.hwnd,
                InputDialogLabels {
                    title: "Przejdź do ścieżki", field: "Ścieżka pliku lub folderu",
                    instructions: None, accept: "OK", cancel: "Anuluj",
                },
                &initial,
                Some(&self.nvda),
                reason.as_deref(),
            ) else {
                return;
            };
            let checked = match typed_path(&value, base.as_deref()) {
                Ok(path) => {
                    let line = path.display().to_string();
                    match run_read_only_worker(self.hwnd, "Sprawdzanie ścieżki", vec![line], &self.nvda, move |_| {
                        fs::metadata(&path).map(|info| (path_as_on_disk(path), info))
                    }) {
                        Ok(Some(checked)) => checked.map_err(|error| format!("Nie można odczytać ścieżki. {error}")),
                        Ok(None) => return,
                        Err(error) => Err(error.to_string()),
                    }
                }
                Err(error) => Err(error),
            };
            let result = checked.and_then(|(path, info)| {
                if info.is_dir() {
                    Ok((path, None))
                } else if info.is_file() {
                    let parent = path
                        .parent()
                        .ok_or_else(|| "Nie można ustalić folderu pliku".to_string())?
                        .to_path_buf();
                    Ok((parent, Some(path)))
                } else {
                    Err("Podaj ścieżkę pliku lub folderu".to_string())
                }
            });
            match result {
                Ok((directory, file)) => {
                    self.open_local_location(panel_index, directory, file);
                    return;
                }
                Err(error) => {
                    // The dialog reports the problem and returns with the same text selected.
                    let error = error_text::for_display(error);
                    self.set_status(error.clone());
                    reason = Some(error);
                    initial = value;
                }
            }
        }
    }

    pub(super) unsafe fn open_windows_folder(
        &mut self,
        panel_index: usize,
        id: &windows::core::GUID,
        label: &str,
    ) {
        match windows_folder(id) {
            Ok(directory) => self.open_local_location(panel_index, directory, None),
            Err(error) => self.report_error(format!("Folder {label} jest niedostępny. {error}")),
        }
    }

    pub(super) unsafe fn open_local_location(
        &mut self,
        panel_index: usize,
        directory: PathBuf,
        file: Option<PathBuf>,
    ) {
        if file.is_some()
            && self.panels[panel_index].filter.active()
            && self.panels[panel_index].current_dir() == Some(directory.as_path())
        {
            self.clear_panel_filter(panel_index);
        }
        self.open_visit(
            panel_index,
            Visit::to_location(PanelLocation::Filesystem(directory), file.map(Position::Path)),
        );
    }

    pub(super) unsafe fn step_panel_history(&mut self, panel_index: usize, forward: bool) {
        if let Some(visit) = self.panels[panel_index].history.start_step(forward) {
            self.open_visit(panel_index, visit);
        }
    }

    pub(super) unsafe fn open_visit(&mut self, panel_index: usize, visit: Visit) {
        self.request_visit(panel_index, visit);
        self.focus_panel(panel_index, false);
    }

    // Show the kept list again. The usual check drops items that are gone meanwhile.
    unsafe fn return_to_results(&mut self, panel_index: usize, results: &Arc<SearchResults>, selection: Option<&Position>) {
        self.reset_panel_filter(panel_index);
        let panel = &mut self.panels[panel_index];
        panel.leave_search_for_folder();
        panel.location = PanelLocation::Filesystem(results.state.definition.roots[0].clone());
        panel.search_state = Some(SearchState { recheck: true, ..results.state.clone() });
        panel.entries = results.entries.clone();
        panel.marked.clear();
        panel.range_selection = None;
        panel.loading = false;
        panel.fallback_to_drives_on_load_error = false;
        panel.history.finish_step();
        let selected = selection.and_then(|selection| match selection {
            Position::Path(path) => Some(path.clone()),
            Position::Named(..) => None,
        });
        self.request_panel_entries(panel_index, selected, true, None);
        self.panels[panel_index].returned_results = Some(results.clone());
    }

    pub(super) unsafe fn request_visit(&mut self, panel_index: usize, visit: Visit) {
        if let Some(results) = &visit.results {
            return self.return_to_results(panel_index, results, visit.selection.as_ref());
        }
        self.set_visited_location(panel_index, visit.location);
        let path = match &visit.selection {
            Some(Position::Path(path)) => Some(path.as_path()),
            _ => None,
        };
        if let Err(error) = self.refresh_and_keep(panel_index, path) {
            self.report_error(error);
            return;
        }
        if let Some(Position::Named(kind, name)) = visit.selection {
            // The path under the cursor belongs to the list being left.
            self.panels[panel_index].pending_select = None;
            self.panels[panel_index].pending_key = Some((kind, name));
        }
    }

    pub(super) unsafe fn show_connections(&mut self, panel_index: usize, left: &RemoteLocation) {
        let name = left.original_resource.effective_display_name();
        self.request_visit(panel_index, Visit::to_location(
            PanelLocation::NetworkResources, Some(Position::Named(EntryKind::NetworkResource, name)),
        ));
    }

    pub(super) unsafe fn open_named_location(
        &mut self,
        panel_index: usize,
        location: PanelLocation,
        name: String,
    ) {
        self.set_visited_location(panel_index, location);
        self.request_panel_entries(panel_index, None, false, Some(name));
        self.focus_panel(panel_index, false);
    }

    fn set_visited_location(&mut self, panel_index: usize, location: PanelLocation) {
        let panel = &mut self.panels[panel_index];
        panel.leave_search_for_folder();
        panel.location = location;
        if let PanelLocation::Filesystem(path) = &panel.location {
            panel.last_filesystem_path = path.clone();
        }
    }
}

fn drive_letters(mask: u32) -> impl Iterator<Item = u8> {
    (0..26u8)
        .filter(move |&index| mask & (1u32 << index) != 0)
        .map(|index| b'A' + index)
}

// Without ".." and with the letter case of the real names, so that the panel finds
// the file and the way up. Links stay as they are.
fn path_as_on_disk(path: PathBuf) -> PathBuf {
    use std::ffi::OsString;
    use std::os::windows::ffi::OsStringExt;
    use std::path::{Component, Prefix};
    use windows_sys::Win32::Foundation::INVALID_HANDLE_VALUE;
    use windows_sys::Win32::Storage::FileSystem::{FindClose, FindFirstFileW, WIN32_FIND_DATAW};

    let path = std::path::absolute(&path).unwrap_or(path);
    let mut real = PathBuf::new();
    for part in path.components() {
        match part {
            Component::Prefix(prefix) => match prefix.kind() {
                Prefix::Disk(letter) => real.push(format!("{}:", letter.to_ascii_uppercase() as char)),
                _ => real.push(part),
            },
            Component::Normal(typed) => {
                let mut data: WIN32_FIND_DATAW = unsafe { std::mem::zeroed() };
                let find = unsafe { FindFirstFileW(path_wide(&real.join(typed)).as_ptr(), &mut data) };
                if find == INVALID_HANDLE_VALUE {
                    // A folder above can be closed to this user.
                    real.push(typed);
                    continue;
                }
                unsafe { FindClose(find) };
                let length = data.cFileName.iter().position(|&unit| unit == 0).unwrap_or(data.cFileName.len());
                real.push(OsString::from_wide(&data.cFileName[..length]));
            }
            _ => real.push(part),
        }
    }
    real
}

/// "Copy as path" in Explorer puts the path in quotes.
pub(super) fn without_quotes(text: &str) -> &str {
    let text = text.trim();
    text.strip_prefix('"')
        .and_then(|text| text.strip_suffix('"'))
        .unwrap_or(text)
}

pub(super) fn typed_path(text: &str, base: Option<&Path>) -> Result<PathBuf, String> {
    let text = without_quotes(text);
    if text.is_empty() {
        return Err("Wpisz ścieżkę pliku lub folderu".to_string());
    }
    if let [letter, b':'] = text.as_bytes()
        && letter.is_ascii_alphabetic()
    {
        return Ok(PathBuf::from(format!("{text}\\")));
    }
    let path = Path::new(text);
    if path.is_absolute() {
        return Ok(path.to_path_buf());
    }
    if matches!(
        path.components().next(),
        Some(std::path::Component::Prefix(_) | std::path::Component::RootDir)
    ) {
        return Err("Wpisz pełną ścieżkę z dyskiem".to_string());
    }
    base.map(|directory| directory.join(path))
        .ok_or_else(|| "Wpisz pełną ścieżkę pliku lub folderu".to_string())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn typed_paths_accept_drives_unc_and_local_relative_paths() {
        let base = Path::new(r"D:\Dokumenty");
        assert_eq!(typed_path("C:", Some(base)).unwrap(), PathBuf::from(r"C:\"));
        assert_eq!(
            typed_path(r#""\\serwer\muzyka\A B.wav""#, None).unwrap(),
            PathBuf::from(r"\\serwer\muzyka\A B.wav")
        );
        assert_eq!(
            typed_path("plan.md", Some(base)).unwrap(),
            base.join("plan.md")
        );
        assert!(typed_path("C:plan.md", Some(base)).is_err());
        assert!(typed_path("plan.md", None).is_err());
    }

    #[test]
    fn typed_path_gets_the_real_names_and_no_parent_steps() {
        let directory = tempfile::tempdir().unwrap();
        let root = path_as_on_disk(directory.path().to_path_buf());
        let file = root.join("Obok").join("BRIEF Żółty.md");
        fs::create_dir_all(root.join("A")).unwrap();
        fs::create_dir(root.join("Obok")).unwrap();
        fs::write(&file, "").unwrap();
        let typed = |text: &str| path_as_on_disk(typed_path(text, Some(&root.join("a"))).unwrap());
        let spelled = |path: PathBuf| path.into_os_string();
        assert_eq!(spelled(typed(r"..\obok\brief ŻÓŁTY.MD")), file.as_os_str());
        assert_eq!(spelled(typed(r"..\obok")), root.join("Obok").as_os_str());
        assert_eq!(spelled(typed(&format!("\"{}\"", file.to_string_lossy().to_lowercase()))).len(), file.as_os_str().len());
        assert_eq!(without_quotes(" \"C:\\a b\" "), r"C:\a b");
    }

    #[test]
    fn history_has_a_back_and_forward_path_and_keeps_current_on_failure() {
        let mut history = PanelHistory::default();
        let first = PanelLocation::Drives;
        let second = PanelLocation::Filesystem(PathBuf::from(r"C:\"));
        let third = PanelLocation::Filesystem(PathBuf::from(r"D:\"));
        history.loaded(&first, None);
        history.loaded(&second, None);
        assert!(
            history
                .start_step(false)
                .is_some_and(|visit| visit.location == first)
        );
        assert!(
            history
                .cancel_failed_step()
                .is_some_and(|visit| visit.location == second)
        );
        assert!(history.start_step(false).is_some());
        history.loaded(&first, None);
        assert!(
            history
                .start_step(true)
                .is_some_and(|visit| visit.location == second)
        );
        history.loaded(&second, None);
        assert!(history.start_step(false).is_some());
        history.loaded(&first, None);
        history.loaded(&third, None);
        assert!(!history.can_step(true));
        assert!(
            history
                .start_step(false)
                .is_some_and(|visit| visit.location == first)
        );
    }

    #[test]
    fn a_folder_opened_from_results_returns_to_the_same_result() {
        let directory = tempfile::tempdir().unwrap();
        let root = directory.path().to_path_buf();
        let paths: Vec<_> = (0..4).map(|n| root.join(format!("album {n}"))).collect();
        for path in &paths {
            fs::create_dir(path).unwrap();
        }
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let origin = PanelLocation::Filesystem(root.clone());
        app.panels[0].location = origin.clone();
        app.panels[0].loading = false;
        app.panels[0].history.loaded(&origin, None);
        let finish = |app: &mut AppState, entries: Vec<PanelEntry>| {
            app.panels[0].entries = entries;
            app.panels[0].loading = false;
            app.panels[0].search_in_progress = false;
        };
        let rows = |paths: &[PathBuf]| paths.iter().map(|path| PanelEntry {
            name: display_name(path), path: Some(path.clone()), kind: EntryKind::Directory, ..PanelEntry::loading()
        }).collect::<Vec<_>>();
        app.panels[0].begin_search(wide_search::SearchDefinition {
            pattern: "album".into(), roots: vec![root.clone()], recursive: true,
        }, search_pattern::Pattern::filename("album").unwrap());
        finish(&mut app, rows(&paths));
        app.panels[0].selected = 2;
        unsafe {
            // The searched folder itself is a different place than its results.
            app.enter_directory(0, root.clone());
            assert!(!app.panels[0].is_search_active());
            app.panels[0].loading = false;
            app.panels[0].history.loaded(&origin, None);
            assert_eq!(app.panels[0].history.visits.len(), 3);

            fs::remove_dir(&paths[2]).unwrap();
            app.step_panel_history(0, false);
            assert!(app.panels[0].is_search_active() && app.panels[0].loading);
            assert_eq!(app.panels[0].pending_select.as_ref(), Some(&paths[2]));
            assert_eq!(app.panels[0].search_state.as_ref().unwrap().definition.pattern, "album");
            let message = loop {
                let message = app.panel_load_receiver.recv_timeout(Duration::from_secs(10)).unwrap();
                if message.generation == app.panels[0].load_generation { break message; }
            };
            assert_eq!(message.entries.iter().filter_map(|entry| entry.path.clone()).collect::<Vec<_>>(),
                [paths[0].clone(), paths[1].clone(), paths[3].clone()]);
            let results = app.panels[0].returned_results.clone().unwrap();
            assert_eq!(results.landing(&paths[2], &message.entries).as_ref(), Some(&paths[3]));
            assert_eq!(results.landing(&paths[2], &message.entries[..2]).as_ref(), Some(&paths[1]));
            assert_eq!(results.landing(&paths[0], &message.entries).as_ref(), Some(&paths[0]));
            assert_eq!(results.landing(&paths[0], &[]), None);
            finish(&mut app, message.entries);
            app.panels[0].pending_select = None;

            // Closing the results goes to the place of the search and keeps them ahead.
            app.exit_search_results(0);
            app.panels[0].loading = false;
            app.panels[0].history.loaded(&origin, None);
            assert_eq!(app.panels[0].history.cursor, Some(0));
            assert!(app.panels[0].history.can_step(true));
            app.panels[0].load_cancel.cancel();
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn history_keeps_only_a_few_result_lists() {
        let mut history = PanelHistory::default();
        history.loaded(&PanelLocation::Drives, None);
        let folder = PanelLocation::Filesystem(PathBuf::from(r"C:\Próba"));
        for _ in 0..RESULTS_LIMIT + 3 {
            let definition = wide_search::SearchDefinition { pattern: "a".into(), roots: vec![r"C:\Próba".into()], recursive: true };
            let mut panel = PanelModel::new("LEWY", folder.clone(), PathBuf::new(), false).unwrap();
            panel.begin_search(definition, search_pattern::Pattern::filename("a").unwrap());
            history.keep_results(Visit {
                location: folder.clone(), selection: None,
                results: Some(Arc::new(SearchResults { state: panel.search_state.take().unwrap(), entries: Vec::new() })),
            });
            history.loaded(&folder, None);
        }
        assert_eq!(history.visits.iter().filter(|visit| visit.results.is_some()).count(), RESULTS_LIMIT);
        assert_eq!(history.cursor, Some(history.visits.len() - 1));
        assert!(history.start_step(false).unwrap().results.is_some());
        history.finish_step();
        assert!(history.at_results());

        // The next folder cannot be opened. Going back shows the results, not the place before them.
        let (place, visit) = (history.cursor, history.visits[history.cursor.unwrap()].clone());
        let selected = PathBuf::from(r"C:\Próba\Album");
        history.keep_results(Visit { selection: Some(Position::Path(selected.clone())), ..visit });
        history.save_cursor(Some(&PanelEntry::loading()));
        assert!(history.can_step(false));
        let back = history.start_step(false).unwrap();
        assert!(back.results.is_some() && matches!(&back.selection, Some(Position::Path(path)) if *path == selected));
        history.finish_step();
        assert_eq!(history.cursor, place);
        assert!(history.start_step(false).unwrap().results.is_none());
        history.pending = None;

        // The panel can also go back to the results by itself, without a step in the history.
        history.keep_results(back.clone());
        history.finish_step();
        assert_eq!(history.cursor, place);
        assert_eq!(history.next_index(false), place.map(|place| place - 1));
        history.keep_results(back);
        history.finish_step();
        let origin = history.visits[place.unwrap() - 1].clone();
        history.close_results(&origin);
        assert_eq!(history.pending, place.map(|place| place - 1));
    }

    #[test]
    fn long_result_lists_follow_many_moves_quickly_and_exactly() {
        let mut changes = file_undo::Changes::default();
        for n in 0..1000 {
            changes.record_move(Path::new(&format!(r"D:\Stare\{n}")), Path::new(&format!(r"D:\Nowe\{n}")));
        }
        // Moved twice, inside a moved folder and back to an old name.
        changes.record_move(Path::new(r"D:\Nowe\7"), Path::new(r"E:\Siedem"));
        changes.record_move(Path::new(r"E:\Siedem\a"), Path::new(r"D:\Stare\7"));
        let paths = (0..2000).map(|n| PathBuf::from(format!(r"D:\Stare\{n}\a\plik.txt")))
            .chain([r"D:\Stare", r"D:\Stare\70x", r"D:\Nowe\7", "D:\\"].map(PathBuf::from));
        let moves = changes.moves();
        let mut fast = Duration::ZERO;
        for path in paths {
            let (mut one, mut two) = (path.clone(), path);
            let expected = changes.follow_moves(&mut one);
            let start = Instant::now();
            assert_eq!(moves.follow(&mut two), expected);
            fast += start.elapsed();
            assert_eq!(one, two);
        }
        println!("2004 rows, 1002 moves: {fast:?}");
    }

    #[test]
    fn history_rebases_a_pending_visit_and_keeps_the_forward_visit() {
        let from = PathBuf::from(r"D:\Projekty");
        let to = PathBuf::from(r"C:\Nowe\Projekty");
        let inside = PanelLocation::Filesystem(from.join("Dane"));
        let unrelated = PanelLocation::Filesystem(PathBuf::from(r"D:\Obok"));
        let mut history = PanelHistory::default();
        history.loaded(&inside, None);
        history.visits[0].selection = Some(Position::Path(from.join(r"Dane\Plan.md")));
        history.loaded(&unrelated, None);
        assert!(history.start_step(false).is_some());

        let mut changes = file_undo::Changes::default();
        changes.record_move(&from, &to);
        history.follow_local_moves(&changes);
        let moved = PanelLocation::Filesystem(to.join("Dane"));
        assert_eq!(history.visits[0].location, moved);
        assert!(matches!(&history.visits[0].selection, Some(Position::Path(path))
            if *path == to.join(r"Dane\Plan.md")));
        history.retarget(&moved);
        history.loaded(&moved, None);
        assert!(history.start_step(true).is_some_and(|visit| visit.location == unrelated));
    }

    #[test]
    fn archive_location_rebases_the_container_and_keeps_the_internal_folder() {
        let from = PathBuf::from(r"D:\Projekty");
        let to = PathBuf::from(r"C:\Nowe\Projekty");
        let inside_path = PathBuf::from(r"Dokumenty\Plany");
        let mut location = PanelLocation::Archive(ArchiveLocation {
            archive_path: from.join("Kopie.zip"),
            inside_path: inside_path.clone(),
        });
        let mut changes = file_undo::Changes::default();
        changes.record_move(&from, &to);
        assert!(location.follow_local_moves(&changes));
        assert_eq!(location, PanelLocation::Archive(ArchiveLocation {
            archive_path: to.join("Kopie.zip"), inside_path,
        }));
    }

    #[test]
    fn leaving_a_folder_puts_the_cursor_on_it_and_keeps_the_last_result() {
        let connection = |name: &str| NetworkResource {
            protocol: NetworkProtocol::Sftp, host: format!("{name}.invalid"), display_name: name.into(), ..Default::default()
        };
        let mut settings = AppSettings::default();
        settings.network_resources = ["Alfa", "Beta", "Gamma"].map(connection).into();
        let mut app = AppState::with_settings(settings).unwrap();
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
            };

            // The connection chosen before must not win over the one being left.
            let mut earlier = PanelEntry::loading();
            earlier.path = Some(PathBuf::from("/etc"));
            app.panels[0].entries = vec![earlier];
            app.panels[0].selected = 0;
            app.panels[0].location = PanelLocation::Remote(RemoteLocation {
                resource: connection("Beta"), original_resource: connection("Beta"),
                path: PathBuf::from("/"), sftp_privilege_mode: SftpPrivilegeMode::Normal,
            });
            app.go_up(0);
            load(&mut app);
            assert_eq!(app.panels[0].selected_entry().unwrap().name, "Beta");

            let drive = PathBuf::from(format!("{}\\", std::env::var("SystemDrive").unwrap()));
            app.panels[0].location = PanelLocation::Filesystem(drive.clone());
            app.go_up(0);
            app.notify_result("Usunięto trwale. 2 elementy");
            app.keep_result_speech("Zapisano");
            assert_eq!(app.result_speech.as_ref().unwrap().0, "Usunięto trwale. 2 elementy. Zapisano");
            load(&mut app);
            assert_eq!(app.panels[0].location, PanelLocation::Drives);
            assert_eq!(app.panels[0].selected_entry().unwrap().path.as_ref(), Some(&drive));
            assert!(app.result_speech.is_none());

            app.result_speech = Instant::now().checked_sub(RESULT_SPEECH_LIMIT).map(|at| ("Dawno".into(), at));
            assert_eq!(app.take_result_speech(), None);
            DestroyWindow(parent);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn drive_picker_uses_assigned_letters_only() {
        assert_eq!(
            drive_letters((1 << 2) | (1 << 5) | (1 << 25)).collect::<Vec<_>>(),
            b"CFZ"
        );
        assert_eq!(drive_letters(0).count(), 0);
    }
}
