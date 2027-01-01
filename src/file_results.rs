use super::command_picker::{self, Entry, Mode, Target};
use super::quick_filters::{ActiveFilter, FilterSelection};
use super::*;

#[derive(Default)]
pub(super) struct ResultView {
    pub(super) filter: Option<ActiveFilter>,
    pub(super) text_filter: String,
    pub(super) marked: HashSet<PathBuf>,
}

impl ResultView {
    pub(super) fn reconcile_undo(&mut self, focused: &mut Option<PathBuf>, changes: &file_undo::Changes) {
        if changes.is_empty() { return; }
        *focused = focused.take().and_then(|path| changes.current_path(path));
        self.marked = self.marked.drain().filter_map(|path| changes.current_path(path)).collect();
    }

    pub(super) fn matches(&self, path: &Path) -> bool {
        self.filter.as_ref().is_none_or(|filter| {
            path.file_name().and_then(OsStr::to_str).is_some_and(|name| filter.pattern.matches(name))
        })
    }

    pub(super) fn apply_filter(&mut self, selection: FilterSelection) -> &str {
        match selection {
            FilterSelection::Apply(filter) => &self.filter.insert(filter).label,
            FilterSelection::Clear => {
                self.filter = None;
                "Wyczyszczono szybki filtr"
            }
        }
    }
}

#[derive(Default)]
pub(super) struct ResultPosition {
    pub(super) focused: Option<usize>,
    pub(super) visible: Vec<usize>,
    pub(super) undo_unavailable: Option<&'static str>,
}

impl ResultPosition {
    pub(super) fn files<'a>(&self, mode: Mode, path: impl Fn(usize) -> Option<&'a Path>) -> ResultFiles<'a> {
        ResultFiles {
            focused: self.focused.and_then(&path),
            visible: self.visible.iter().filter_map(|&index| path(index)).collect(),
            mode,
            undo_unavailable: self.undo_unavailable,
        }
    }
}

pub(super) struct ResultFiles<'a> {
    focused: Option<&'a Path>,
    visible: Vec<&'a Path>,
    mode: Mode,
    undo_unavailable: Option<&'static str>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum ResultCommand {
    ToggleMark,
    MarkVisible,
    ClearVisibleMarks,
    ExtendSelection(bool),
    ExtendToEdge(bool),
    JumpMarked(bool),
    Rename,
    Undo,
    Preview,
    Edit,
    CopyFiles,
    CutFiles,
    CopyPaths,
    CopyToFolder,
    PasteToFolder,
    ConvertDocuments,
    DeferFiles,
    ShowDeferredFiles,
    RemoveDeferred,
}

impl ResultCommand {
    pub(super) const ALL: [Self; 22] = [
        Self::JumpMarked(false), Self::JumpMarked(true),
        Self::ToggleMark, Self::MarkVisible, Self::ClearVisibleMarks,
        Self::ExtendSelection(false), Self::ExtendSelection(true),
        Self::ExtendToEdge(false), Self::ExtendToEdge(true), Self::Rename,
        Self::Undo, Self::Preview, Self::Edit,
        Self::CopyFiles, Self::CutFiles, Self::CopyPaths, Self::CopyToFolder, Self::PasteToFolder, Self::ConvertDocuments,
        Self::DeferFiles, Self::ShowDeferredFiles, Self::RemoveDeferred,
    ];

    pub(super) fn action(self) -> PanelAction {
        match self {
            Self::ToggleMark => PanelAction::ToggleMark,
            Self::MarkVisible => PanelAction::MarkAll,
            Self::ClearVisibleMarks => PanelAction::UnmarkAll,
            Self::ExtendSelection(forward) => PanelAction::ExtendSelection(forward),
            Self::ExtendToEdge(last) => PanelAction::ExtendToEdge(last),
            Self::JumpMarked(forward) => PanelAction::JumpMarked(forward),
            Self::Rename => PanelAction::Rename,
            Self::Undo => PanelAction::UndoFileOperation,
            Self::Preview => PanelAction::FilePreview,
            Self::Edit => PanelAction::EditFile,
            Self::CopyFiles => PanelAction::ClipboardCopy,
            Self::CutFiles => PanelAction::ClipboardCut,
            Self::CopyPaths => PanelAction::CopyPath,
            Self::CopyToFolder => PanelAction::CopyToFolder,
            Self::PasteToFolder => PanelAction::PasteToFolder,
            Self::ConvertDocuments => PanelAction::ConvertDocument,
            Self::DeferFiles => PanelAction::DeferFiles,
            Self::ShowDeferredFiles => PanelAction::DeferredFiles,
            Self::RemoveDeferred => PanelAction::Delete,
        }
    }

    pub(super) fn label(self) -> &'static str {
        match self {
            Self::ToggleMark => "Zaznacz lub odznacz plik pod kursorem",
            Self::MarkVisible => "Zaznacz widoczne pliki",
            Self::ClearVisibleMarks => "Odznacz widoczne pliki",
            Self::ExtendSelection(false) => panel_commands::EXTEND_SELECTION_UP.name,
            Self::ExtendSelection(true) => panel_commands::EXTEND_SELECTION_DOWN.name,
            Self::ExtendToEdge(false) => panel_commands::EXTEND_TO_FIRST.name,
            Self::ExtendToEdge(true) => panel_commands::EXTEND_TO_LAST.name,
            Self::JumpMarked(false) => panel_commands::PREVIOUS_MARKED.name,
            Self::JumpMarked(true) => panel_commands::NEXT_MARKED.name,
            Self::Rename => "Zmień nazwę pliku pod kursorem",
            Self::Undo => panel_commands::UNDO_FILE_OPERATION.name,
            Self::Preview => "Otwórz podgląd pliku",
            Self::Edit => "Otwórz plik w przypisanym edytorze",
            Self::CopyFiles => "Skopiuj pliki do schowka",
            Self::CutFiles => "Wytnij pliki do schowka",
            Self::CopyPaths => "Skopiuj ścieżki plików",
            Self::CopyToFolder => "Skopiuj pliki do wybranego folderu",
            Self::PasteToFolder => "Wklej pliki ze schowka do wybranego folderu",
            Self::ConvertDocuments => "Konwertuj pliki",
            Self::DeferFiles => panel_commands::DEFER_FILES.name,
            Self::ShowDeferredFiles => panel_commands::DEFERRED_FILES.name,
            Self::RemoveDeferred => "Usuń wpisy z odłożonych plików",
        }
    }

    pub(super) fn description(self) -> &'static str {
        match self {
            Self::Rename => "Zmień nazwę pliku pod kursorem. Jeśli pominiesz rozszerzenie, jego zachowanie zależy od ustawienia na karcie Ogólne",
            _ => self.label(),
        }
    }

    pub(super) fn applies_in(self, mode: Mode) -> bool {
        match self {
            Self::Rename => mode != Mode::DeferredFiles,
            Self::PasteToFolder | Self::DeferFiles | Self::ShowDeferredFiles => mode != Mode::DeferredFiles,
            Self::RemoveDeferred => mode == Mode::DeferredFiles,
            _ => true,
        }
    }

    pub(super) fn is_mark_command(self) -> bool {
        matches!(self, Self::ToggleMark | Self::MarkVisible | Self::ClearVisibleMarks)
    }

    pub(super) fn unavailable(self, files: &ResultFiles<'_>, marks: &HashSet<PathBuf>, clipboard_ready: bool) -> Option<&'static str> {
        if !self.applies_in(files.mode) {
            return Some("Polecenie jest niedostępne na tej liście");
        }
        if let Self::JumpMarked(forward) = self {
            return files.marked_step(marks, forward).is_none().then_some(if forward {
                "Dalej nie ma zaznaczonych pozycji."
            } else {
                "Wcześniej nie ma zaznaczonych pozycji."
            });
        }
        if let Self::ExtendSelection(forward) | Self::ExtendToEdge(forward) = self {
            return if files.focused.is_none() {
                Some("Wskaż plik na liście")
            } else if files.selection_step(forward).is_none() {
                Some("Brak kolejnego pliku w tym kierunku")
            } else {
                None
            };
        }
        let visible_marked = files.visible.iter().any(|&path| marks.contains(path));
        match self {
            Self::Undo => files.undo_unavailable,
            Self::ToggleMark | Self::Rename | Self::Preview | Self::Edit if files.focused.is_none() => {
                Some("Wskaż plik na liście")
            }
            Self::Preview => files.focused.and_then(|path| {
                media_window::document_preview_missing_engine(path).or_else(||
                    (!media_window::supports_result_preview(path))
                        .then_some("Wybierz obsługiwany dokument, tekst lub plik multimedialny"))
            }),
            Self::MarkVisible if files.visible.is_empty() => Some("Brak widocznych plików"),
            Self::ClearVisibleMarks if !visible_marked => Some("Brak widocznych zaznaczonych plików"),
            Self::PasteToFolder if !clipboard_ready => Some("Schowek nie zawiera plików ani katalogów"),
            Self::ConvertDocuments if !visible_marked && !marks.is_empty() => Some(panel_filter::HIDDEN_MARKS_MESSAGE),
            Self::ConvertDocuments => document_conversion::local_conversion_unavailable(files.target_paths(marks)),
            Self::CopyFiles | Self::CutFiles | Self::CopyPaths | Self::CopyToFolder | Self::DeferFiles | Self::RemoveDeferred if !visible_marked => {
                if !marks.is_empty() {
                    Some(panel_filter::HIDDEN_MARKS_MESSAGE)
                } else if files.focused.is_none() {
                    Some("Wskaż plik na liście")
                } else {
                    None
                }
            }
            _ => None,
        }
    }

    pub(super) fn prepare(self, files: &ResultFiles<'_>, marks: &mut HashSet<PathBuf>, clipboard_ready: bool) -> Result<ResultAction, &'static str> {
        if let Some(reason) = self.unavailable(files, marks, clipboard_ready) {
            return Err(reason);
        }
        Ok(match self {
            command if command.is_mark_command() => ResultAction::Mark(files.change_marks(command, marks)),
            Self::ExtendSelection(forward) | Self::ExtendToEdge(forward) => {
                let (row, next) = files.selection_step(forward).unwrap();
                let next = match self {
                    Self::ExtendToEdge(true) => files.visible.len() - 1,
                    Self::ExtendToEdge(false) => 0,
                    _ => next,
                };
                range_selection::extend_to(&mut None, marks, row, next, |row| files.visible.get(row).copied());
                ResultAction::Focus(files.visible[next].to_path_buf())
            }
            Self::JumpMarked(forward) => {
                let next = files.marked_step(marks, forward).ok_or("Brak zaznaczonej pozycji")?;
                ResultAction::Focus(files.visible[next].to_path_buf())
            }
            Self::Rename => ResultAction::Rename(files.focused.unwrap().to_path_buf()),
            Self::Undo => ResultAction::Undo,
            Self::Preview => ResultAction::Preview(files.focused.unwrap().to_path_buf()),
            Self::Edit => ResultAction::Edit(files.focused.unwrap().to_path_buf()),
            Self::CopyFiles | Self::CutFiles => ResultAction::ClipboardFiles {
                paths: files.targets(marks),
                cut: self == Self::CutFiles,
            },
            Self::CopyPaths => ResultAction::CopyPaths(files.targets(marks)),
            Self::CopyToFolder => ResultAction::CopyToFolder(files.targets(marks)),
            Self::PasteToFolder => ResultAction::PasteToFolder,
            Self::ConvertDocuments => ResultAction::ConvertDocuments(files.targets(marks)),
            Self::DeferFiles => ResultAction::DeferFiles(files.targets(marks)),
            Self::ShowDeferredFiles => ResultAction::ShowDeferredFiles,
            Self::RemoveDeferred => ResultAction::RemoveDeferred(files.targets(marks)),
            _ => unreachable!("polecenie wyników bez obsługi"),
        })
    }
}

impl ResultFiles<'_> {
    fn marked_step(&self, marks: &HashSet<PathBuf>, forward: bool) -> Option<usize> {
        let focused = self.focused?;
        let row = self.visible.iter().position(|&path| path == focused)?;
        range_selection::nearest_marked(row, self.visible.len(), forward, |i| marks.contains(self.visible[i]))
    }

    fn selection_step(&self, forward: bool) -> Option<(usize, usize)> {
        let focused = self.focused?;
        let row = self.visible.iter().position(|&path| path == focused)?;
        range_selection::adjacent_row(row, self.visible.len(), forward).map(|next| (row, next))
    }

    fn target_paths<'a>(&'a self, marks: &'a HashSet<PathBuf>) -> impl Iterator<Item = &'a Path> {
        self.visible.iter().copied().filter(move |&path| marks.contains(path))
            .chain(self.focused.filter(|_| marks.is_empty()))
    }

    pub(super) fn targets(&self, marks: &HashSet<PathBuf>) -> Vec<PathBuf> {
        let mut paths: Vec<_> = self.target_paths(marks).map(Path::to_path_buf).collect();
        paths.sort_unstable();
        paths.dedup();
        paths
    }

    pub(super) fn change_marks(&self, command: ResultCommand, marks: &mut HashSet<PathBuf>) -> String {
        match command {
            ResultCommand::ToggleMark => {
                let Some(path) = self.focused else { return "Wskaż plik na liście".to_owned(); };
                if marks.remove(path) {
                    "Odznaczono".to_owned()
                } else {
                    marks.insert(path.to_path_buf());
                    "Zaznaczono".to_owned()
                }
            }
            ResultCommand::MarkVisible => {
                marks.extend(self.visible.iter().copied().map(Path::to_path_buf));
                format!("Zaznaczono {}", pluralized_elements(self.visible.len()))
            }
            ResultCommand::ClearVisibleMarks => {
                for &path in &self.visible { marks.remove(path); }
                "Odznaczono widoczne elementy".to_owned()
            }
            _ => unreachable!("polecenie nie zmienia zaznaczenia"),
        }
    }
}

pub(super) enum ResultAction {
    Mark(String),
    Focus(PathBuf),
    Rename(PathBuf),
    Undo,
    Preview(PathBuf),
    Edit(PathBuf),
    ClipboardFiles { paths: Vec<PathBuf>, cut: bool },
    CopyPaths(Vec<PathBuf>),
    CopyToFolder(Vec<PathBuf>),
    PasteToFolder,
    ConvertDocuments(Vec<PathBuf>),
    DeferFiles(Vec<PathBuf>),
    ShowDeferredFiles,
    RemoveDeferred(Vec<PathBuf>),
}

pub(super) enum ResultMutation {
    None,
    Focused(PathBuf),
    Renamed(PathBuf, PathBuf),
    Copied(HashSet<PathBuf>),
    Moved(HashSet<PathBuf>),
    Undone(file_undo::Changes),
}

impl AppState {
    pub(super) unsafe fn choose_file_result_command(&self, files: &ResultFiles<'_>, marks: &HashSet<PathBuf>, extra: Option<(Entry, &'static str)>) -> Result<Option<Target>, String> {
        let clipboard_ready = clipboard_files::has_file_paths();
        let bindings = &self.settings.keyboard_shortcuts;
        let mut entries: Vec<_> = ResultCommand::ALL.into_iter()
            .filter(|command| command.unavailable(files, marks, clipboard_ready).is_none())
            .map(|command| {
                let keys = bindings.labels(command.action());
                let name = command.label();
                let label = if keys.is_empty() { name.to_owned() } else { format!("{name}, {keys}") };
                Entry { label, search_name: Some(name.to_owned()), target: Target::FileResultCommand(command) }
            }).collect();
        let extra_description = extra.map(|(entry, description)| {
            let target = entry.target;
            entries.push(entry);
            (target, description)
        });
        if entries.is_empty() {
            self.nvda.speak_non_interrupting("Brak dostępnych operacji na wynikach.");
            return Ok(None);
        }
        command_picker::show_palette_in_mode(
            self.hwnd, Mode::FileResultCommands, &entries, &self.nvda, |target| match target {
                Target::FileResultCommand(command) => Some(command.description()),
                _ => extra_description.filter(|(extra, _)| target == *extra).map(|(_, label)| label),
            },
        )
    }

    pub(super) unsafe fn run_file_result_action(&mut self, panel: usize, action: Result<ResultAction, &'static str>) -> ResultMutation {
        match action {
            Err(reason) => self.notify_non_interrupting(reason),
            Ok(ResultAction::Mark(message)) => self.announce_mark_change(message),
            Ok(ResultAction::Focus(path)) => return ResultMutation::Focused(path),
            Ok(ResultAction::Rename(path)) => {
                if let Some(destination) = self.rename_result_file(&path) {
                    return ResultMutation::Renamed(path, destination);
                }
            }
            Ok(ResultAction::Undo) => {
                if let Some(reason) = self.file_undo.unavailable() {
                    self.notify_non_interrupting(reason);
                } else {
                    return ResultMutation::Undone(self.undo_file_operation());
                }
            }
            Ok(ResultAction::Preview(path)) => self.show_result_file_preview(panel, path),
            Ok(ResultAction::Edit(path)) => {
                if let Some(paths) = self.check_result_files(vec![path]) {
                    self.edit_windows_file(&paths[0]);
                }
            }
            Ok(ResultAction::ClipboardFiles { paths, cut }) => {
                let clipboard_before = GetClipboardSequenceNumber();
                if let Some(paths) = self.check_result_files(paths) {
                    self.copy_targets_to_clipboard(None, None, paths, cut, Some(clipboard_before));
                }
            }
            Ok(ResultAction::CopyPaths(paths)) => self.copy_windows_paths(&paths),
            Ok(ResultAction::CopyToFolder(paths)) => {
                if let Some(destination) = self.choose_transfer_destination(panel, false)
                    && let Some(paths) = self.check_result_files(paths)
                {
                    return ResultMutation::Copied(self.transfer_targets(None, destination, None, paths, false, false));
                }
            }
            Ok(ResultAction::PasteToFolder) => return ResultMutation::Moved(self.paste_file_clipboard(panel, true)),
            Ok(ResultAction::ConvertDocuments(paths)) => self.convert_documents(panel, paths, false),
            Ok(ResultAction::DeferFiles(paths)) => self.add_to_deferred_files(paths),
            Ok(ResultAction::ShowDeferredFiles) => return ResultMutation::Undone(self.show_deferred_files(panel)),
            Ok(ResultAction::RemoveDeferred(paths)) => self.remove_from_deferred_files(paths),
        }
        ResultMutation::None
    }

    unsafe fn rename_result_file(&mut self, path: &Path) -> Option<PathBuf> {
        let state = match transfer_io::LocalPathState::read(path) {
            Ok(state) if !state.is_directory() => state,
            Ok(_) => {
                self.notify("Pozycja nie jest już plikiem. Odśwież wyniki.");
                return None;
            }
            Err(error) => {
                self.report_error(format!("Nie można zmienić nazwy pliku „{}”. {error}", display_name(path)));
                return None;
            }
        };
        let destination = self.rename_path_with_dialog(path, true, Some(&state))?;
        for panel in 0..self.panels.len() {
            if self.panels[panel].current_dir().is_some_and(|directory| path.starts_with(directory)) {
                if self.panels[panel].marked.remove(path) {
                    self.panels[panel].marked.insert(destination.clone());
                }
                if let Err(error) = self.refresh_panel_after_mutation(panel, None) {
                    self.report_error(error);
                }
            }
        }
        self.notify_non_interrupting(format!("zmieniono nazwę na {}", display_name(&destination)));
        Some(destination)
    }

    pub(super) unsafe fn check_result_files(&mut self, paths: Vec<PathBuf>) -> Option<Vec<PathBuf>> {
        match run_read_only_worker(
            self.hwnd, "Sprawdzanie dostępności plików", Vec::new(), &self.nvda, move |canceled| {
                for path in &paths {
                    if canceled.load(Ordering::Relaxed) {
                        return Err(io::Error::new(io::ErrorKind::Interrupted, "Przerwano sprawdzanie"));
                    }
                    let state = transfer_io::LocalPathState::read(path).map_err(|error| {
                        io::Error::other(format!("Plik „{}” jest niedostępny. {error}", display_name(path)))
                    })?;
                    if state.is_directory() {
                        return Err(io::Error::other(format!("Pozycja „{}” nie jest już plikiem. Odśwież wyniki.", display_name(path))));
                    }
                }
                Ok(paths)
            },
        ) {
            Ok(Some(Ok(paths))) => Some(paths),
            Ok(Some(Err(error))) | Err(error) => {
                self.report_error(error);
                None
            }
            Ok(None) => None,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rename_is_available_in_file_history_and_absent_from_search_result_commands() {
        let path = Path::new("Raport.txt");
        let position = ResultPosition { focused: Some(0), visible: vec![0], ..Default::default() };
        let command = ResultCommand::Rename;
        let bindings = shortcut_bindings::Bindings::default();
        let action = bindings.action_for_key(0x71, Modifiers::NONE);
        assert_eq!(action, Some(command.action()));
        assert_eq!(command.label(), "Zmień nazwę pliku pod kursorem");
        assert!(command.description().contains("pominiesz rozszerzenie"));
        let mut marks = HashSet::new();
        for (mode, enabled) in [(Mode::RecentFiles, true),
            (Mode::IndexedRecent, true), (Mode::ChangedFiles, true), (Mode::DeferredFiles, false)]
        {
            let files = position.files(mode, |_| Some(path));
            let routed = ResultCommand::ALL.into_iter()
                .any(|candidate| candidate.applies_in(mode) && Some(candidate.action()) == action);
            assert_eq!(routed, enabled);
            assert_eq!(command.unavailable(&files, &marks, false).is_none(), enabled);
            assert_eq!(matches!(command.prepare(&files, &mut marks, false),
                Ok(ResultAction::Rename(selected)) if selected == path), enabled);
        }
    }

    #[test]
    fn cut_uses_the_same_visible_selection_in_help_palette_and_execution() {
        let paths = [Path::new("A.txt"), Path::new("B.txt"), Path::new("C.txt")];
        let position = ResultPosition { focused: Some(0), visible: vec![0, 1], ..Default::default() };
        let command = ResultCommand::CutFiles;
        let bindings = shortcut_bindings::Bindings::default();
        assert!(ResultCommand::ALL.contains(&command));
        assert_eq!(command.label(), "Wytnij pliki do schowka");
        assert_eq!(bindings.action_for_key(u16::from(b'X'), Modifiers::CONTROL), Some(command.action()));
        for mode in [Mode::RecentFiles, Mode::DeferredFiles, Mode::ChangedFiles] {
            let files = position.files(mode, |index| paths.get(index).copied());
            let mut marks = HashSet::from([paths[2].to_owned()]);
            assert_eq!(command.unavailable(&files, &marks, false), Some(panel_filter::HIDDEN_MARKS_MESSAGE));
            assert!(command.prepare(&files, &mut marks, false).is_err());
            marks.extend(paths[..2].iter().map(|path| path.to_path_buf()));
            let previous = marks.clone();
            assert!(command.unavailable(&files, &marks, false).is_none());
            assert!(matches!(command.prepare(&files, &mut marks, false),
                Ok(ResultAction::ClipboardFiles { paths: selected, cut: true }) if selected == paths[..2]));
            assert_eq!(marks, previous);
        }
    }

    #[test]
    fn jump_to_marked_files_respects_the_filter_and_preserves_every_mark() {
        let bindings = shortcut_bindings::Bindings::default();
        let paths = ["A","B","C","D"].map(Path::new);
        let mut marks = ["A","B","D"].map(PathBuf::from).into_iter().collect::<HashSet<_>>();
        let original = marks.clone();
        for mode in [Mode::RecentFiles, Mode::DeferredFiles, Mode::ChangedFiles] {
            for (forward, key, start, end) in [(true,0x28,0,3),(false,0x26,3,0)] {
                let cmd = ResultCommand::JumpMarked(forward);
                let position = ResultPosition { focused: Some(start), visible: vec![0,2,3], ..Default::default() };
                let files = position.files(mode, |i| Some(paths[i]));
                assert_eq!(bindings.action_for_key(key, Modifiers::ALT),Some(cmd.action()));
                assert!(ResultCommand::ALL.contains(&cmd));
                assert!(cmd.unavailable(&files, &marks, false).is_none());
                assert!(matches!(cmd.prepare(&files, &mut marks, false),
                    Ok(ResultAction::Focus(path)) if path == paths[end]));
                assert_eq!(marks, original);
                let reverse = ResultCommand::JumpMarked(!forward);
                assert!(reverse.unavailable(&files, &marks, false).is_some());
            }
        }
    }

    #[test]
    fn range_commands_use_visible_file_order_and_the_public_shortcuts() {
        let paths = [Some(Path::new("A")), None, Some(Path::new("C")), Some(Path::new("D"))];
        let bindings = shortcut_bindings::Bindings::default();
        for (command, key, start, end, label) in [
            (ResultCommand::ExtendSelection(false), 0x26, 2, 0, "Zaznacz zakres w górę"),
            (ResultCommand::ExtendSelection(true), 0x28, 0, 2, "Zaznacz zakres w dół"),
            (ResultCommand::ExtendToEdge(false), 0x24, 2, 0, "Zaznacz do początku listy"),
            (ResultCommand::ExtendToEdge(true), 0x23, 0, 2, "Zaznacz do końca listy"),
        ] {
            assert!(ResultCommand::ALL.contains(&command));
            assert_eq!(command.label(), label);
            assert_eq!(bindings.action_for_key(key, Modifiers::SHIFT), Some(command.action()));
            for mode in [Mode::RecentFiles, Mode::DeferredFiles, Mode::ChangedFiles] {
                let position = ResultPosition { focused: Some(start), visible: vec![0, 1, 2], ..Default::default() };
                let files = position.files(mode, |index| paths[index]);
                let mut marks = HashSet::from([PathBuf::from("Poza filtrem")]);
                assert!(command.unavailable(&files, &marks, false).is_none());
                assert!(matches!(command.prepare(&files, &mut marks, false),
                    Ok(ResultAction::Focus(path)) if path == paths[end].unwrap()));
                assert_eq!(files.targets(&marks), vec![PathBuf::from("A"), PathBuf::from("C")]);
                assert!(marks.contains(Path::new("Poza filtrem")));
                let edge = ResultPosition { focused: Some(end), ..position };
                let files = edge.files(mode, |index| paths[index]);
                assert!(command.unavailable(&files, &marks, false).is_some());
                assert!(command.prepare(&files, &mut marks, false).is_err());
            }
        }
    }

    #[test]
    fn undo_uses_the_session_history_even_without_a_focused_file() {
        let command = ResultCommand::Undo;
        let bindings = shortcut_bindings::Bindings::default();
        assert_eq!(bindings.action_for_key(u16::from(b'Z'), Modifiers::CONTROL), Some(command.action()));
        assert_eq!(command.label(), "Cofnij");
        let mut marks = HashSet::new();
        let unavailable = file_undo::History::default().unavailable();
        for mode in [Mode::RecentFiles, Mode::DeferredFiles, Mode::ChangedFiles] {
            let empty = ResultPosition { undo_unavailable: unavailable, ..Default::default() };
            let files = empty.files(mode, |_| None);
            assert_eq!(command.unavailable(&files, &marks, false), unavailable);
            assert!(command.prepare(&files, &mut marks, false).is_err());
            let ready = ResultPosition::default();
            let files = ready.files(mode, |_| None);
            assert_eq!(command.unavailable(&files, &marks, false), None);
            assert!(matches!(command.prepare(&files, &mut marks, false), Ok(ResultAction::Undo)));
        }
    }

    #[test]
    fn preview_and_edit_follow_the_focused_file_even_when_other_results_are_marked() {
        let paths = [Path::new(r"C:\Dokument.md"), Path::new(r"C:\Inny.bin"), Path::new(r"C:\Nagranie.flac")];
        let mut marks = HashSet::from([paths[1].to_owned()]);
        let bindings = shortcut_bindings::Bindings::default();
        for (command, key, label) in [
            (ResultCommand::Preview, 0x72, "Otwórz podgląd pliku"),
            (ResultCommand::Edit, 0x73, "Otwórz plik w przypisanym edytorze"),
        ] {
            assert_eq!(bindings.action_for_key(key, Modifiers::NONE), Some(command.action()));
            assert_eq!(command.label(), label);
            assert!(ResultCommand::ALL.contains(&command));
            for mode in [Mode::RecentFiles, Mode::DeferredFiles, Mode::ChangedFiles] {
                let position = ResultPosition { focused: Some(0), visible: vec![0, 1, 2], ..Default::default() };
                let files = position.files(mode, |index| paths.get(index).copied());
                assert!(command.unavailable(&files, &marks, false).is_none());
                match command.prepare(&files, &mut marks, false) {
                    Ok(ResultAction::Preview(path)) if command == ResultCommand::Preview => assert_eq!(path, paths[0]),
                    Ok(ResultAction::Edit(path)) if command == ResultCommand::Edit => assert_eq!(path, paths[0]),
                    _ => panic!("Niezgodne polecenie pliku."),
                }
            }
        }
        let unsupported = ResultPosition { focused: Some(1), visible: vec![1], ..Default::default() };
        let files = unsupported.files(Mode::RecentFiles, |index| paths.get(index).copied());
        assert!(ResultCommand::Preview.unavailable(&files, &marks, false).is_some());
        assert!(ResultCommand::Edit.unavailable(&files, &marks, false).is_none());
        let media = ResultPosition { focused: Some(2), visible: vec![2], ..Default::default() };
        let files = media.files(Mode::RecentFiles, |index| paths.get(index).copied());
        assert!(ResultCommand::Preview.unavailable(&files, &marks, false).is_none());
        assert_eq!(marks, HashSet::from([paths[1].to_owned()]));
    }

    #[test]
    fn conversion_follows_visible_marks_and_shares_availability_with_dispatch() {
        let all = [Path::new("A.txt"), Path::new("B.md"), Path::new("C.pdf"), Path::new("D.bin")];
        let position = ResultPosition { focused: Some(2), visible: vec![0, 1, 2, 3], ..Default::default() };
        let files = position.files(Mode::RecentFiles, |index| all.get(index).copied());
        let command = ResultCommand::ConvertDocuments;
        let mut marks = HashSet::from([all[0].to_owned(), all[1].to_owned()]);
        assert!(command.unavailable(&files, &marks, false).is_none());
        assert!(matches!(command.prepare(&files, &mut marks, false),
            Ok(ResultAction::ConvertDocuments(paths)) if paths == vec![all[0].to_owned(), all[1].to_owned()]));
        marks.insert(all[3].to_owned());
        assert!(command.unavailable(&files, &marks, false).is_some());
        let filtered = ResultPosition { focused: Some(2), visible: vec![2], ..Default::default() };
        let files = filtered.files(Mode::RecentFiles, |index| all.get(index).copied());
        assert_eq!(command.unavailable(&files, &marks, false), Some(panel_filter::HIDDEN_MARKS_MESSAGE));

        let single = ResultPosition { focused: Some(3), visible: vec![3], ..Default::default() };
        let files = single.files(Mode::RecentFiles, |index| all.get(index).copied());
        marks.clear();
        let can_inspect = audio_conversion::Engine::discover().is_some();
        assert_eq!(command.unavailable(&files, &marks, false).is_none(), can_inspect);
        assert_eq!(matches!(command.prepare(&files, &mut marks, false),
            Ok(ResultAction::ConvertDocuments(paths)) if paths == vec![all[3].to_owned()]), can_inspect);
    }

    #[test]
    fn deferral_uses_visible_marks_and_removal_belongs_only_to_the_deferred_list() {
        let paths = [Path::new(r"C:\Pierwszy\A.txt"), Path::new(r"C:\Drugi\A.txt")];
        let current = ResultPosition { focused: Some(1), visible: vec![0, 1], ..Default::default() };
        let files = current.files(Mode::RecentFiles, |index| paths.get(index).copied());
        let mut marks = HashSet::from([paths[0].to_owned()]);
        let add = ResultCommand::DeferFiles;
        let remove = ResultCommand::RemoveDeferred;
        assert!(add.unavailable(&files, &marks, false).is_none());
        assert!(matches!(add.prepare(&files, &mut marks, false),
            Ok(ResultAction::DeferFiles(chosen)) if chosen == vec![paths[0].to_owned()]));
        assert!(remove.unavailable(&files, &marks, false).is_some());

        let hidden = ResultPosition { focused: Some(1), visible: vec![1], ..Default::default() };
        let files = hidden.files(Mode::DeferredFiles, |index| paths.get(index).copied());
        assert_eq!(remove.unavailable(&files, &marks, false), Some(panel_filter::HIDDEN_MARKS_MESSAGE));
        marks.clear();
        assert!(matches!(remove.prepare(&files, &mut marks, false),
            Ok(ResultAction::RemoveDeferred(chosen)) if chosen == vec![paths[1].to_owned()]));
        assert!(add.unavailable(&files, &marks, false).is_some());
        assert!(ResultCommand::CopyFiles.unavailable(&files, &marks, false).is_none());
    }
}
