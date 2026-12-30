use super::command_picker::{self, Entry, Mode, Target};
use super::file_results::{ResultMutation, ResultView};
use super::recent_files::HistoryAction;
use super::*;

pub(super) const TITLE: &str = "Odłożone pliki";
const FILES_REQUIRED: &str = "Wybierz pliki dostępne dla Windows.";

#[derive(Clone, Default, Serialize, Deserialize)]
#[serde(transparent)]
pub(super) struct DeferredFiles(Vec<PathBuf>);

pub(super) struct DeferredMoveCollision {
    from: PathBuf,
    to: PathBuf,
    existing: HashSet<PathBuf>,
    merged: Vec<(usize, PathBuf, PathBuf)>,
}

impl DeferredFiles {
    pub(super) fn follow_move(&mut self, from: &Path, to: &Path) -> (bool, Option<DeferredMoveCollision>) {
        let existing: HashSet<_> = self.0.iter()
            .filter(|path| path.starts_with(to) && !path.starts_with(from)).cloned().collect();
        let mut merged = Vec::new();
        let mut changed = false;
        let mut indices = 0..;
        self.0.retain_mut(|path| {
            let index = indices.next().unwrap();
            let Some(destination) = file_undo::relocated_path(path, from, to) else { return true; };
            changed = true;
            if existing.contains(&destination) {
                merged.push((index, path.clone(), destination));
                return false;
            }
            *path = destination;
            true
        });
        let collision = (!existing.is_empty()).then(|| DeferredMoveCollision {
            from: from.to_owned(), to: to.to_owned(), existing, merged,
        });
        (changed, collision)
    }

    pub(super) fn retarget_after_undo(&mut self, changes: &file_undo::Changes, collisions: &mut Vec<DeferredMoveCollision>) -> bool {
        let mut changed = false;
        for change in changes.iter() {
            let file_undo::PathChange::Moved { from, to } = change else { continue; };
            let collision = collisions.iter().rposition(|collision| collision.from == *to && collision.to == *from)
                .map(|index| collisions.remove(index));
            let mut relocated = false;
            for path in &mut self.0 {
                if collision.as_ref().is_some_and(|collision| collision.existing.contains(path)) { continue; }
                if let Some(destination) = file_undo::relocated_path(path, from, to) {
                    *path = destination;
                    relocated = true;
                }
            }
            if relocated {
                let mut seen = HashSet::new();
                self.0.retain(|path| seen.insert(path.clone()));
            }
            if let Some(collision) = collision {
                for (index, source, destination) in collision.merged {
                    if self.0.contains(&destination) && !self.0.contains(&source) {
                        self.0.insert(index.min(self.0.len()), source);
                        relocated = true;
                    }
                }
            }
            changed |= relocated;
        }
        changed
    }

    pub(super) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub(super) fn validated(self) -> Self {
        let mut files = Self::default();
        files.add(self.0);
        files
    }

    fn add(&mut self, paths: Vec<PathBuf>) -> usize {
        let mut seen: HashSet<_> = self.0.iter().cloned().collect();
        let previous = self.0.len();
        self.0.extend(paths.into_iter().filter(|path| {
            path.is_absolute() && path.file_name().is_some() && seen.insert(path.clone())
        }));
        self.0.len() - previous
    }

    fn remove(&mut self, paths: &[PathBuf]) -> usize {
        let paths: HashSet<_> = paths.iter().collect();
        let previous = self.0.len();
        self.0.retain(|path| !paths.contains(path));
        previous - self.0.len()
    }

    fn entries(&self, announce_folder: bool) -> Vec<Entry> {
        self.0.iter().enumerate().map(|(index, path)| {
            let name = display_name(path);
            let label = if announce_folder {
                format!("{name}, folder {}", path.parent().unwrap_or(path).display())
            } else {
                name.clone()
            };
            Entry {
                target: entry_target(index), label, search_name: Some(name),
            }
        }).collect()
    }
}

fn entry_target(index: usize) -> Target {
    Target::DeferredFile { index, action: HistoryAction::Open }
}

impl AppState {
    pub(super) fn deferred_panel_sources(&self, panel_index: usize) -> Result<Vec<PathBuf>, &'static str> {
        let panel = &self.panels[panel_index];
        if !matches!(panel.location, PanelLocation::Filesystem(_) | PanelLocation::FavoriteFiles) {
            return Err(FILES_REQUIRED);
        }
        if panel.only_hidden_marks() {
            return Err(panel_filter::HIDDEN_MARKS_MESSAGE);
        }
        let includes_nonfile = if panel.marked.is_empty() {
            !panel.selected_entry().is_some_and(|entry| entry.kind == EntryKind::File)
        } else {
            panel.visible_entries().any(|entry| entry.kind != EntryKind::File
                && entry.path.as_ref().is_some_and(|path| panel.marked.contains(path)))
        };
        if includes_nonfile {
            return Err(FILES_REQUIRED);
        }
        self.current_targets(panel_index).map_err(|_| FILES_REQUIRED)
    }

    pub(super) unsafe fn defer_panel_files(&mut self, panel: usize) {
        match self.deferred_panel_sources(panel) {
            Ok(paths) => self.add_to_deferred_files(paths),
            Err(reason) => self.notify_non_interrupting(reason),
        }
    }

    pub(super) unsafe fn add_to_deferred_files(&mut self, paths: Vec<PathBuf>) {
        if let Some(paths) = self.check_result_files(paths) {
            let previous = self.settings.deferred_files.clone();
            let count = self.settings.deferred_files.add(paths);
            if count == 0 {
                self.notify_non_interrupting("Te pliki są już odłożone.");
            } else if self.save_deferred_files(previous) {
                self.notify_non_interrupting(format!("Odłożono {}.", pluralized_files(count)));
            }
        }
    }

    pub(super) fn remove_from_deferred_files(&mut self, paths: Vec<PathBuf>) {
        let previous = self.settings.deferred_files.clone();
        let count = self.settings.deferred_files.remove(&paths);
        if count != 0 && self.save_deferred_files(previous) {
            self.notify_non_interrupting(format!("Usunięto z listy {}.", pluralized_files(count)));
        }
    }

    fn save_deferred_files(&mut self, previous: DeferredFiles) -> bool {
        if let Err(error) = self.save_settings() {
            self.settings.deferred_files = previous;
            self.report_error(format!("Nie udało się zapisać odłożonych plików. {error}"));
            return false;
        }
        true
    }

    pub(super) unsafe fn show_deferred_files(&mut self, panel: usize) -> file_undo::Changes {
        let mut view = ResultView::default();
        let mut preferred = None;
        let mut undo = file_undo::Changes::default();
        loop {
            let announcement = self.take_window_speech();
            let paths = &self.settings.deferred_files.0;
            let rows = self.settings.deferred_files.entries(self.view_options.announce_collection_folder);
            let (mut selection, position) = match command_picker::show_file_results(
                self.hwnd, Mode::DeferredFiles, &rows, paths, preferred, &self.nvda,
                self.view_options, &self.settings.keyboard_shortcuts, &self.settings.quick_filters, &mut view,
                self.file_undo.unavailable(), announcement.as_deref(),
            ) {
                Ok(result) => result,
                Err(error) => {
                    self.report_error(error);
                    return undo;
                }
            };
            let files = position.files(Mode::DeferredFiles, |index| paths.get(index).map(PathBuf::as_path));
            preferred = position.focused.map(entry_target);
            if selection == Some(Target::FileResultCommands) {
                match self.choose_file_result_command(&files, &view.marked, None) {
                    Ok(Some(command)) => selection = Some(command),
                    Ok(None) => continue,
                    Err(error) => { self.report_error(error); continue; }
                }
            }
            match selection {
                Some(Target::FileResultFilters(index)) => {
                    let path = index.and_then(|index| paths.get(index)).cloned();
                    if let Some(filter) = self.choose_file_result_filter(
                        path.as_deref(), view.filter.is_some(), Mode::QuickFilters,
                    ) {
                        self.notify_in_next_window(view.apply_filter(filter));
                    }
                }
                Some(Target::FileResultCommand(command)) => {
                    let mut focused = position.focused.and_then(|index| paths.get(index)).cloned();
                    let action = command.prepare(&files, &mut view.marked, false);
                    match self.run_file_result_action(panel, action) {
                        ResultMutation::Undone(changes) => {
                            let paths = &self.settings.deferred_files.0;
                            let current_path = |path| {
                                if paths.contains(&path) { Some(path) } else { changes.current_path(path) }
                            };
                            focused = focused.and_then(current_path);
                            view.marked = view.marked.drain().filter_map(current_path).collect();
                            undo.append(changes);
                        }
                        ResultMutation::Focused(path) => focused = Some(path),
                        _ => {}
                    }
                    let paths = &self.settings.deferred_files.0;
                    view.marked.retain(|path| paths.contains(path));
                    preferred = focused.as_ref().and_then(|path| paths.iter().position(|item| item == path))
                        .or_else(|| position.focused.and_then(|index| paths.len().checked_sub(1).map(|last| index.min(last))))
                        .map(entry_target);
                }
                Some(Target::DeferredFile { index, action }) => {
                    let Some(path) = paths.get(index).cloned() else { return undo; };
                    preferred = Some(entry_target(index));
                    match action {
                        HistoryAction::Open if path.is_file() => {
                            if let Err(error) = self.open_and_record_local_file(&path) {
                                self.report_error(error);
                            }
                            return undo;
                        }
                        HistoryAction::ShowFolder if let Some(folder) = path.parent().filter(|folder| folder.is_dir()) => {
                            self.open_local_location(panel, folder.to_path_buf(), Some(path));
                            return undo;
                        }
                        _ => self.notify_in_next_window("Plik lub jego folder jest niedostępny."),
                    }
                }
                _ => return undo,
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn follows_descendant_paths_and_restores_them_without_touching_other_entries() {
        let from = Path::new(r"C:\Folder");
        let to = Path::new(r"C:\Cel\Folder (2)");
        let first = from.join(r"Notatki\A.txt");
        let unrelated = PathBuf::from(r"C:\Folder2\B.txt");
        let before = vec![first, unrelated.clone()];
        let mut files = DeferredFiles(before.clone());
        let (changed, collision) = files.follow_move(from, to);
        assert!(changed);
        assert!(collision.is_none());
        assert_eq!(files.0, [to.join(r"Notatki\A.txt"), unrelated]);
        let mut changes = file_undo::Changes::default();
        changes.record_move(to, from);
        assert!(files.retarget_after_undo(&changes, &mut Vec::new()));
        assert_eq!(files.0, before);
    }

    #[test]
    fn undo_restores_merged_source_and_preserves_a_preexisting_destination() {
        let from = PathBuf::from(r"C:\Źródło\Plan.txt");
        let to = PathBuf::from(r"C:\Cel\Plan.txt");
        let other = PathBuf::from(r"C:\Inne\Raport.txt");
        let mut files = DeferredFiles(vec![from.clone(), other.clone(), to.clone()]);
        let (_, collision) = files.follow_move(&from, &to);
        assert_eq!(files.0, [other.clone(), to.clone()]);
        let mut changes = file_undo::Changes::default();
        changes.record_move(&to, &from);
        let mut collisions = collision.into_iter().collect();
        assert!(files.retarget_after_undo(&changes, &mut collisions));
        assert_eq!(files.0, [from.clone(), other.clone(), to.clone()]);
        assert!(collisions.is_empty());

        assert_eq!(files.remove(&[from.clone()]), 1);
        let (changed, collision) = files.follow_move(&from, &to);
        assert!(!changed);
        assert!(!files.retarget_after_undo(&changes, &mut collision.into_iter().collect()));
        assert_eq!(files.0, [other, to]);
    }

    #[test]
    fn undo_keeps_a_merged_entry_removed_by_the_user_and_updates_only_reversed_moves() {
        let first = PathBuf::from(r"C:\Źródło\A.txt");
        let second = PathBuf::from(r"C:\Źródło\B.txt");
        let first_target = PathBuf::from(r"C:\Cel\A.txt");
        let second_target = PathBuf::from(r"C:\Cel\B.txt");
        let mut files = DeferredFiles(vec![first.clone(), second.clone(), first_target.clone()]);
        let (_, collision) = files.follow_move(&first, &first_target);
        files.follow_move(&second, &second_target);
        assert_eq!(files.remove(&[first_target.clone()]), 1);
        let mut collisions = collision.into_iter().collect();
        let mut changes = file_undo::Changes::default();
        changes.record_move(&second_target, &second);
        assert!(files.retarget_after_undo(&changes, &mut collisions));
        assert_eq!(files.0, [second.clone()]);
        assert_eq!(collisions.len(), 1);
        let mut changes = file_undo::Changes::default();
        changes.record_move(&first_target, &first);
        assert!(!files.retarget_after_undo(&changes, &mut collisions));
        assert_eq!(files.0, [second]);
        assert!(collisions.is_empty());
    }

    #[test]
    fn keeps_unique_absolute_references_in_order_and_removes_only_the_requested_paths() {
        let first = PathBuf::from(r"C:\Pierwszy\plik.txt");
        let second = PathBuf::from(r"C:\Drugi\plik.txt");
        let mut files = DeferredFiles::default();
        assert_eq!(files.add(vec![first.clone(), first.clone(), PathBuf::from("względny"), second.clone()]), 2);
        assert_eq!(files.0, [first.clone(), second.clone()]);
        assert_eq!(files.remove(&[first]), 1);
        let saved = serde_json::to_string(&files).unwrap();
        let restored: DeferredFiles = serde_json::from_str(&saved).unwrap();
        assert_eq!(restored.validated().0, [second]);
    }
}
