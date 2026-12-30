use super::command_picker::{self, Entry, Mode, Target};
use super::file_results::{ResultCommand, ResultMutation, ResultView};
use super::*;

const HISTORY_LIMIT: usize = 100;
pub(super) const HISTORY_KEYS: &str =
    "Enter otwiera plik. Ctrl+Enter przechodzi do jego folderu. Delete usuwa wpis z historii.";

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum HistoryAction {
    Open,
    ShowFolder,
    Remove,
}

#[derive(Clone, Default, Serialize, Deserialize)]
#[serde(transparent)]
pub(super) struct RecentFiles(Vec<PathBuf>);

impl RecentFiles {
    pub(super) fn retarget_after_undo(&mut self, changes: &file_undo::Changes) -> bool {
        changes.retarget_references(&mut self.0)
    }

    pub(super) fn restore_moved_references(&mut self, paths: Vec<(usize, PathBuf)>) -> bool {
        let mut changed = false;
        for (index, path) in paths {
            if !self.0.contains(&path) {
                self.0.insert(index.min(self.0.len()), path);
                changed = true;
            }
        }
        self.0.truncate(HISTORY_LIMIT);
        changed
    }

    fn remove_moved_references(&mut self, moved: &HashSet<PathBuf>) -> Vec<(usize, PathBuf)> {
        let mut removed = Vec::new();
        let mut index = 0;
        self.0.retain(|path| {
            let remove = moved.iter().any(|source| path.starts_with(source));
            if remove {
                removed.push((index, path.clone()));
            }
            index += 1;
            !remove
        });
        removed
    }

    pub(super) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub(super) fn validated(mut self) -> Self {
        self.0.truncate(HISTORY_LIMIT);
        let mut seen = std::collections::HashSet::new();
        self.0.retain(|path| history_path(path) && seen.insert(path.clone()));
        self
    }

    fn record(&mut self, path: &Path) -> bool {
        if !history_path(path) || self.0.first().is_some_and(|first| first == path) {
            return false;
        }
        self.0.retain(|previous| previous != path);
        self.0.insert(0, path.to_path_buf());
        self.0.truncate(HISTORY_LIMIT);
        true
    }

    fn entries(&self, announce_folder: bool) -> Vec<Entry> {
        let mut rows: Vec<_> = self.0.iter().enumerate().map(|(index, path)| {
            let name = display_name(path);
            Entry {
                target: Target::RecentFile { index, action: HistoryAction::Open },
                label: if announce_folder { format!("{name}, folder {}", path.parent().unwrap_or(path).display()) } else { name.clone() },
                search_name: Some(name),
            }
        }).collect();
        if !rows.is_empty() {
            rows.push(Entry { search_name: None, target: Target::ClearRecentFiles, label: "Wyczyść historię otwieranych plików…".to_owned() });
        }
        rows
    }
}

fn history_path(path: &Path) -> bool {
    path.is_absolute() && path.file_name().is_some()
}

impl AppState {
    pub(super) fn forget_recent_files_after_clipboard_move(&mut self, moved: &HashSet<PathBuf>) {
        let previous = self.settings.recent_files.clone();
        let removed = self.settings.recent_files.remove_moved_references(moved);
        if !removed.is_empty() && self.save_recent_files(previous) {
            self.file_undo.remember_moved_references(removed);
        }
    }

    pub(super) fn record_local_file_open(&mut self, path: &Path) {
        if self.settings.recent_files.record(path) {
            self.save_settings_or_report();
        }
    }

    pub(super) fn open_and_record_local_file(&mut self, path: &Path) -> io::Result<()> {
        let target = path.display().to_string();
        match admin_launch::open(self.hwnd, path) {
            Ok(()) => {
                if history_path(path) && path.is_file() { self.record_local_file_open(path); }
                Ok(())
            }
            Err(e) if admin_launch::cancelled(&e) => Ok(()),
            Err(e) if admin_launch::no_association(&e) => choose_system_application(&target),
            Err(e) => Err(e),
        }
    }

    pub(super) unsafe fn show_recent_files(&mut self, panel_index: usize) {
        let mut preferred = None;
        let mut view = ResultView::default();
        loop {
            let announcement = self.take_window_speech();
            let paths = &self.settings.recent_files.0;
            let rows = self.settings.recent_files.entries(self.view_options.announce_collection_folder);
            let (mut result, position) = match command_picker::show_file_results(
                self.hwnd, Mode::RecentFiles, &rows, paths, preferred,
                &self.nvda, self.view_options, &self.settings.keyboard_shortcuts, &self.settings.quick_filters, &mut view,
                self.file_undo.unavailable(), announcement.as_deref(),
            ) {
                Ok(result) => result,
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            };
            let files = position.files(Mode::RecentFiles, |index| paths.get(index).map(PathBuf::as_path));
            let mut focused = position.focused.and_then(|index| paths.get(index)).cloned();
            preferred = position.focused.map(recent_entry);
            if result == Some(Target::FileResultCommands) {
                match self.choose_file_result_command(&files, &view.marked, None) {
                    Ok(Some(command)) => result = Some(command),
                    Ok(None) => continue,
                    Err(error) => { self.report_error(error); continue; }
                }
            }
            match result {
                Some(Target::FileResultCommand(command)) => {
                    let action = command.prepare(&files, &mut view.marked, clipboard_files::has_file_paths());
                    let before_move = (command == ResultCommand::PasteToFolder).then(|| paths.clone());
                    match self.run_file_result_action(panel_index, action) {
                        ResultMutation::Renamed(from, to) => {
                            let before = self.settings.recent_files.clone();
                            self.settings.recent_files.0.retain(|path| *path != from);
                            self.settings.recent_files.record(&to);
                            if self.save_recent_files(before) {
                                if view.marked.remove(&from) { view.marked.insert(to.clone()); }
                                focused = Some(to);
                            }
                        }
                        ResultMutation::Copied(paths) => view.marked.retain(|path| !paths.contains(path)),
                        ResultMutation::Moved(moved) if !moved.is_empty() => {
                            let recent = &self.settings.recent_files.0;
                            view.marked.retain(|path| recent.contains(path));
                            if let Some(index) = position.focused
                                && focused.as_ref().is_some_and(|path| !recent.contains(path))
                                && let Some(previous) = before_move.as_ref()
                            {
                                focused = super::changed_files::neighboring_file(previous, &position.visible, index, |path| recent.iter().any(|item| item == path));
                            }
                        }
                        ResultMutation::Undone(changes) => {
                            view.reconcile_undo(&mut focused, &changes);
                            if focused.is_none() {
                                focused = changes.restored_paths().find(|path| self.settings.recent_files.0.iter()
                                    .any(|reference| reference == path)).map(Path::to_path_buf);
                            }
                        }
                        ResultMutation::Focused(path) => focused = Some(path),
                        ResultMutation::Moved(_) | ResultMutation::None => {}
                    }
                    preferred = focused.as_ref().and_then(|path| self.settings.recent_files.0.iter()
                        .position(|item| item == path)).map(recent_entry);
                }
                Some(Target::FileResultFilters(index)) => {
                    let path = index.and_then(|index| paths.get(index)).cloned();
                    if let Some(filter) = self.choose_file_result_filter(
                        path.as_deref(), view.filter.is_some(), Mode::FileResultFilters { search: false },
                    ) {
                        self.notify_in_next_window(view.apply_filter(filter));
                    }
                }
                Some(Target::RecentFile { index, action }) => {
                    let Some(path) = self.settings.recent_files.0.get(index).cloned() else { return; };
                    preferred = Some(recent_entry(index));
                    match action {
                        HistoryAction::Open if path.is_file() => {
                            match self.open_and_record_local_file(&path) {
                                Ok(()) => self.notify(format!("Otwieram {}", display_name(&path))),
                                Err(error) => self.report_error(error),
                            }
                            return;
                        }
                        HistoryAction::Open => {
                            self.notify_in_next_window("Plik jest niedostępny. Delete usuwa jego wpis z historii.");
                        }
                        HistoryAction::ShowFolder => {
                            if let Some(folder) = path.parent().filter(|folder| folder.is_dir()) {
                                self.open_local_location(panel_index, folder.to_path_buf(), Some(path));
                                return;
                            }
                            self.notify_in_next_window("Folder pliku jest niedostępny.");
                        }
                        HistoryAction::Remove => {
                            let before = self.settings.recent_files.clone();
                            self.settings.recent_files.0.remove(index);
                            if self.save_recent_files(before) {
                                preferred = row_after_removal(index, &position.visible);
                                view.marked.remove(&path);
                                self.notify_in_next_window("Usunięto wpis z historii.");
                            }
                        }
                    }
                }
                Some(Target::ClearRecentFiles) => {
                    if confirm_yes_no(
                        self.hwnd,
                        "Wyczyść historię",
                        "Czy wyczyścić historię otwieranych plików Amiga FM? Pliki pozostaną na dysku.".to_owned(),
                        &self.nvda,
                    ) {
                        let before = std::mem::take(&mut self.settings.recent_files);
                        if self.save_recent_files(before) {
                            view.marked.clear();
                            self.notify_in_next_window("Wyczyszczono historię otwieranych plików.");
                        }
                    }
                    preferred = Some(Target::ClearRecentFiles);
                }
                _ => return,
            }
        }
    }

    fn save_recent_files(&mut self, previous: RecentFiles) -> bool {
        if let Err(error) = self.save_settings() {
            self.settings.recent_files = previous;
            self.report_error(format!("Nie udało się zapisać historii plików. {error}"));
            return false;
        }
        true
    }
}

// The next visible file, or the previous one after the last. Later entries moved up by one.
fn row_after_removal(index: usize, visible: &[usize]) -> Option<Target> {
    let next = visible.iter().copied().find(|&other| other > index).map(|other| other - 1);
    next.or_else(|| visible.iter().copied().rfind(|&other| other < index)).map(recent_entry)
}

fn recent_entry(index: usize) -> Target {
    Target::RecentFile { index, action: HistoryAction::Open }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn removal_from_the_history_stays_next_to_the_removed_file() {
        assert!(row_after_removal(4, &[0, 1, 2, 3, 4]) == Some(recent_entry(3)));
        assert!(row_after_removal(1, &[0, 1, 2]) == Some(recent_entry(1)));
        // A filter hides the entries between.
        assert!(row_after_removal(2, &[0, 2, 6]) == Some(recent_entry(5)));
        assert!(row_after_removal(6, &[0, 2, 6]) == Some(recent_entry(2)));
        assert!(row_after_removal(0, &[0]).is_none());
    }

    #[test]
    fn moving_only_committed_sources_preserves_the_order_of_restored_references() {
        let original = vec![
            PathBuf::from(r"C:\Folder\A.txt"),
            PathBuf::from(r"C:\Inne\B.txt"),
            PathBuf::from(r"C:\Folder\C.txt"),
            PathBuf::from(r"C:\Folder2\D.txt"),
        ];
        let mut files = RecentFiles(original.clone());
        let removed = files.remove_moved_references(&HashSet::from([PathBuf::from(r"C:\Folder")]));
        assert_eq!(removed, vec![(0, original[0].clone()), (2, original[2].clone())]);
        assert_eq!(files.0, vec![original[1].clone(), original[3].clone()]);
        assert!(files.restore_moved_references(removed));
        assert_eq!(files.0, original);
    }

    #[test]
    fn only_valid_file_paths_are_kept_and_reopening_moves_the_entry_to_the_front() {
        let mut files = RecentFiles::default();
        for index in 0..=HISTORY_LIMIT {
            files.record(&PathBuf::from(format!(r"C:\Folder\plik {index}.txt")));
        }
        assert_eq!(files.0.len(), HISTORY_LIMIT);
        assert!(!files.0.contains(&PathBuf::from(r"C:\Folder\plik 0.txt")));
        let prior = PathBuf::from(r"C:\Folder\plik 2.txt");
        assert!(files.record(&prior));
        assert!(!files.record(&prior));
        assert!(!files.record(Path::new("względna.md")));
        assert_eq!(files.0[0], prior);
        assert_eq!(files.0.iter().filter(|path| **path == prior).count(), 1);
        let saved = serde_json::to_string(&files).unwrap();
        let restored: RecentFiles = serde_json::from_str(&saved).unwrap();
        assert_eq!(restored.validated().0, files.0);
    }
}
