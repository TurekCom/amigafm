use std::collections::BTreeMap;

use super::command_picker::{self, Entry, Mode, Target};
use super::file_results::{ResultMutation, ResultView};
use super::recent_files::HistoryAction;
use super::*;
use windows_sys::Win32::Storage::FileSystem::{
    FILE_ATTRIBUTE_HIDDEN, FILE_ATTRIBUTE_REPARSE_POINT,
};

const MAX_FOLDERS: usize = 8;
const MAX_ENTRIES: usize = 25_000;
const MAX_CHANGES: usize = 200;
pub(super) const TITLE: &str = "Nowe i zmienione pliki";
const SCAN_DETAILS: &str = "Wynik ostatniego sprawdzenia";
static SCANNING: AtomicBool = AtomicBool::new(false);

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
struct Stamp {
    created: u64,
    modified: u64,
    length: u64,
}

type Snapshot = BTreeMap<PathBuf, Stamp>;

#[derive(Default)]
struct ScannedFolder {
    stamps: Snapshot,
    hidden: HashSet<PathBuf>,
}

#[derive(Clone, Serialize, Deserialize)]
struct Folder {
    path: PathBuf,
    last_scan: Option<Snapshot>,
}

#[derive(Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
enum Kind {
    New,
    Modified,
}

impl Kind {
    fn label(self) -> &'static str {
        match self {
            Self::New => "Nowy plik",
            Self::Modified => "Zmieniony plik",
        }
    }
}

#[derive(Clone, Serialize, Deserialize)]
struct Change {
    path: PathBuf,
    folder: PathBuf,
    kind: Kind,
    detected: SystemTime,
    modified: u64,
    #[serde(default)]
    hidden: Option<bool>,
}

impl Change {
    fn is_visible(&self, show_hidden: bool) -> bool {
        show_hidden || self.hidden == Some(false)
    }
}

#[derive(Clone, Default, Serialize, Deserialize)]
struct WatchList {
    folders: Vec<Folder>,
    changes: Vec<Change>,
}

#[derive(Default)]
struct ScanReport {
    checked: usize,
    details: Vec<String>,
}

impl ScanReport {
    fn incomplete_message(&self) -> Option<String> {
        let total = self.details.len();
        if self.checked == total {
            return None;
        }
        let summary = if self.checked == 0 {
            "Nie udało się sprawdzić żadnego obserwowanego folderu.".to_owned()
        } else {
            format!(
                "Sprawdzono {} z {total} obserwowanych folderów.",
                self.checked
            )
        };
        Some(format!("{summary} Szczegóły są pod „{SCAN_DETAILS}”."))
    }
}

impl WatchList {
    fn scan(mut self, show_hidden: bool, canceled: &AtomicBool) -> io::Result<(Self, ScanReport)> {
        let when = SystemTime::now();
        let mut report = ScanReport::default();
        for folder in &mut self.folders {
            check_summary_canceled(canceled)?;
            match scan_folder(&folder.path, canceled) {
                Ok(updated) => {
                    report.checked += 1;
                    if let Some(previous) = &folder.last_scan {
                        let count = update_changes(
                            &mut self.changes,
                            &folder.path,
                            previous,
                            &updated,
                            when,
                            show_hidden,
                        );
                        report.details.push(format!(
                            "{}. Nowe lub zmienione od ostatniego sprawdzenia: {count}.",
                            folder.path.display()
                        ));
                    } else {
                        report.details.push(format!(
                            "{}. Zapisano stan początkowy, liczba plików: {}.",
                            folder.path.display(),
                            if show_hidden {
                                updated.stamps.len()
                            } else {
                                updated.stamps.len() - updated.hidden.len()
                            }
                        ));
                    }
                    folder.last_scan = Some(updated.stamps);
                }
                Err(error) if error.kind() == io::ErrorKind::Interrupted => return Err(error),
                Err(error) => {
                    let reason = match error.kind() {
                        io::ErrorKind::NotFound => "Folder jest niedostępny.".to_owned(),
                        io::ErrorKind::PermissionDenied => "Brak dostępu do folderu.".to_owned(),
                        _ => error.to_string(),
                    };
                    report
                        .details
                        .push(format!("{}. {reason}", folder.path.display()));
                }
            }
        }
        check_summary_canceled(canceled)?;
        Ok((self, report))
    }

    fn entries(&self, has_details: bool, scanning: bool, show_hidden: bool, announce_folder: bool) -> Vec<Entry> {
        let mut rows: Vec<_> = self
            .changes
            .iter()
            .enumerate()
            .filter(|(_, change)| change.is_visible(show_hidden))
            .map(|(index, change)| {
                let folder = change.path.parent().unwrap_or(&change.folder);
                let when = format_system_time_label(change.detected).unwrap_or_default();
                let name = display_name(&change.path);
                Entry {
                    target: Target::ChangedFile {
                        index,
                        action: HistoryAction::Open,
                    },
                    label: if announce_folder {
                        format!("{}. {name}. Folder {}. Wykryto {when}.", change.kind.label(), folder.display())
                    } else {
                        format!("{}. {name}. Wykryto {when}.", change.kind.label())
                    },
                    search_name: Some(name),
                }
            })
            .collect();
        if rows.is_empty() && scanning && !self.folders.is_empty() {
            rows.push(Entry {
                search_name: None,
                target: Target::WatchedStatus,
                label: "Sprawdzanie obserwowanych folderów…".to_owned(),
            });
        }
        if self.folders.len() < MAX_FOLDERS {
            rows.push(Entry {
                search_name: None,
                target: Target::AddWatchedFolder,
                label: "Dodaj obserwowany folder…".to_owned(),
            });
        }
        if !self.folders.is_empty() {
            rows.push(Entry {
                search_name: None,
                target: Target::CheckWatchedFolders,
                label: "Sprawdź foldery ponownie (F5)".to_owned(),
            });
            rows.push(Entry {
                search_name: None,
                target: Target::ManageWatchedFolders,
                label: "Zarządzaj obserwowanymi folderami…".to_owned(),
            });
        }
        if has_details {
            rows.push(Entry {
                search_name: None,
                target: Target::WatchScanDetails,
                label: format!("{SCAN_DETAILS}…"),
            });
        }
        rows.extend([
            Entry { search_name: None, target: Target::FileResultFilters(None), label: "Szybkie filtry…".to_owned() },
            Entry { search_name: None, target: Target::FileResultCommands, label: "Operacje na wynikach…".to_owned() },
        ]);
        rows
    }

    fn preferred_file(&self, path: Option<&Path>) -> Option<Target> {
        let wanted = path?;
        let index = self.changes.iter().position(|change| change.path == wanted)?;
        Some(Target::ChangedFile { index, action: HistoryAction::Open })
    }

    fn renamed(&mut self, from: &Path, to: &Path) {
        if from == to { return; }
        self.changes.retain(|change| change.path != to);
        for change in &mut self.changes {
            if change.path == from {
                change.path = to.to_path_buf();
            }
        }
        for snapshot in self.folders.iter_mut().filter_map(|folder| folder.last_scan.as_mut()) {
            if let Some(stamp) = snapshot.remove(from) {
                snapshot.insert(to.to_path_buf(), stamp);
            }
        }
    }

    fn remove_moved(&mut self, moved: &HashSet<PathBuf>) -> bool {
        let before = self.changes.len();
        self.changes.retain(|change| !moved.contains(&change.path));
        let mut changed = self.changes.len() != before;
        for snapshot in self.folders.iter_mut().filter_map(|folder| folder.last_scan.as_mut()) {
            for path in moved {
                changed |= snapshot.remove(path).is_some();
            }
        }
        changed
    }
}

fn scan_folder(root: &Path, canceled: &AtomicBool) -> io::Result<ScannedFolder> {
    check_summary_canceled(canceled)?;
    let root_hidden = fs::metadata(root)?.file_attributes() & FILE_ATTRIBUTE_HIDDEN != 0;
    let mut scanned = ScannedFolder::default();
    let mut pending = vec![(root.to_path_buf(), root_hidden)];
    let mut inspected = 0;
    while let Some((directory, parent_hidden)) = pending.pop() {
        check_summary_canceled(canceled)?;
        for entry in fs::read_dir(&directory)? {
            check_summary_canceled(canceled)?;
            if inspected >= MAX_ENTRIES {
                return Err(io::Error::other(format!(
                    "Folder przekracza limit {MAX_ENTRIES} plików i folderów. Wskaż mniejszy zakres."
                )));
            }
            inspected += 1;
            let entry = entry?;
            let metadata = match entry.metadata() {
                Ok(metadata) => metadata,
                Err(error) if error.kind() == io::ErrorKind::NotFound => continue,
                Err(error) => return Err(error),
            };
            let attributes = metadata.file_attributes();
            let hidden = parent_hidden || attributes & FILE_ATTRIBUTE_HIDDEN != 0;
            if metadata.is_file() {
                let path = entry.path();
                if hidden {
                    scanned.hidden.insert(path.clone());
                }
                scanned.stamps.insert(
                    path,
                    Stamp {
                        created: metadata.creation_time(),
                        modified: metadata.last_write_time(),
                        length: metadata.len(),
                    },
                );
            } else if metadata.is_dir() && attributes & FILE_ATTRIBUTE_REPARSE_POINT == 0 {
                pending.push((entry.path(), hidden));
            }
        }
    }
    Ok(scanned)
}

fn update_changes(
    changes: &mut Vec<Change>,
    folder: &Path,
    previous: &Snapshot,
    next: &ScannedFolder,
    when: SystemTime,
    show_hidden: bool,
) -> usize {
    changes.retain_mut(|change| {
        if change.folder != folder {
            return true;
        }
        let unchanged = previous
            .get(&change.path)
            .zip(next.stamps.get(&change.path))
            .is_some_and(|(previous, next)| previous == next);
        if unchanged {
            change.hidden = Some(next.hidden.contains(&change.path));
        }
        unchanged
    });
    let mut count = 0;
    for (path, stamp) in &next.stamps {
        let kind = match previous.get(path) {
            Some(before) if before == stamp => continue,
            Some(_) => Kind::Modified,
            None => Kind::New,
        };
        let hidden = next.hidden.contains(path);
        count += usize::from(show_hidden || !hidden);
        changes.push(Change {
            path: path.clone(),
            folder: folder.to_path_buf(),
            kind,
            detected: when,
            modified: stamp.modified,
            hidden: Some(hidden),
        });
    }
    changes.sort_by(|left, right| {
        right
            .detected
            .cmp(&left.detected)
            .then_with(|| right.modified.cmp(&left.modified))
            .then_with(|| left.path.cmp(&right.path))
    });
    changes.truncate(MAX_CHANGES);
    count
}

struct WatchStore {
    path: PathBuf,
    saved: Option<Vec<u8>>,
}

impl WatchStore {
    fn load() -> io::Result<(Self, WatchList)> {
        let path = settings_file_path().with_file_name("watched-files.json");
        let saved = Self::read(&path)?;
        let list = match saved.as_deref() {
            Some(bytes) => serde_json::from_slice(bytes).map_err(io::Error::other)?,
            None => WatchList::default(),
        };
        Ok((Self { path, saved }, list))
    }

    fn read(path: &Path) -> io::Result<Option<Vec<u8>>> {
        match fs::read(path) {
            Ok(bytes) => Ok(Some(bytes)),
            Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(None),
            Err(error) => Err(error),
        }
    }

    fn save(&mut self, list: &WatchList) -> io::Result<()> {
        self.save_bytes(serde_json::to_vec(list).map_err(io::Error::other)?)
    }

    fn save_bytes(&mut self, bytes: Vec<u8>) -> io::Result<()> {
        let lock_path = self.path.with_extension("lock");
        fs::create_dir_all(self.path.parent().expect("settings path has a parent"))?;
        let lock = fs::OpenOptions::new()
            .read(true)
            .write(true)
            .create(true)
            .truncate(false)
            .open(lock_path)?;
        lock.try_lock().map_err(io::Error::other)?;
        if Self::read(&self.path)? != self.saved {
            return Err(io::Error::other(
                "Inne okno zapisało nowszy wykaz. Zamknij i ponownie otwórz widok zmian.",
            ));
        }
        if self.saved.as_ref() == Some(&bytes) {
            return Ok(());
        }
        settings_io::write_settings(&self.path, &bytes)?;
        self.saved = Some(bytes);
        Ok(())
    }
}

struct ScanSlot;

impl Drop for ScanSlot {
    fn drop(&mut self) {
        SCANNING.store(false, Ordering::Release);
    }
}

struct ScanResult {
    list: WatchList,
    report: ScanReport,
    encoded: Option<Vec<u8>>,
}

struct ScanRequest {
    receiver: Receiver<io::Result<ScanResult>>,
    canceled: Arc<AtomicBool>,
}

impl Drop for ScanRequest {
    fn drop(&mut self) {
        self.canceled.store(true, Ordering::Release);
    }
}

pub(super) struct ScanNotice {
    pub(super) text: String,
    pub(super) important: bool,
}

pub(super) struct WatchSession {
    store: WatchStore,
    list: Arc<WatchList>,
    details: Vec<String>,
    queued: bool,
    request: Option<ScanRequest>,
    hidden: bool,
    restore_focus: Option<PathBuf>,
}

impl WatchSession {
    fn open(hidden: bool) -> io::Result<Self> {
        let (store, list) = WatchStore::load()?;
        let queued = !list.folders.is_empty();
        Ok(Self {
            store, list: Arc::new(list), details: Vec::new(), queued, request: None, hidden,
            restore_focus: None,
        })
    }

    pub(super) fn scanning(&self) -> bool {
        self.queued || self.request.is_some()
    }

    pub(super) fn entries(&self, announce_folder: bool) -> Vec<Entry> {
        self.list.entries(!self.details.is_empty(), self.scanning(), self.hidden, announce_folder)
    }

    pub(super) fn paths(&self) -> Vec<PathBuf> {
        self.list.changes.iter().map(|change| change.path.clone()).collect()
    }

    pub(super) fn preferred_file(&self, path: Option<&Path>) -> Option<Target> {
        self.list.preferred_file(path)
    }

    pub(super) fn restored_focus(&mut self, current: Option<&Path>) -> Option<Target> {
        let restored = self.restore_focus.take();
        self.preferred_file(current).or_else(|| self.preferred_file(restored.as_deref()))
    }

    pub(super) fn request_scan(&mut self) {
        if self.request.is_none() {
            self.queued = !self.list.folders.is_empty();
        }
    }

    fn invalidate_scan(&mut self) {
        self.queued &= !self.list.folders.is_empty();
        if let Some(request) = &self.request {
            request.canceled.store(true, Ordering::Release);
            self.queued = !self.list.folders.is_empty();
        }
    }

    fn start_scan(&mut self) -> io::Result<()> {
        if !self.queued || self.request.is_some()
            || SCANNING.compare_exchange(false, true, Ordering::AcqRel, Ordering::Acquire).is_err()
        {
            return Ok(());
        }
        let slot = ScanSlot;
        self.queued = false;
        let (sender, receiver) = mpsc::channel();
        let canceled = Arc::new(AtomicBool::new(false));
        let worker_cancel = Arc::clone(&canceled);
        let list = Arc::clone(&self.list);
        let hidden = self.hidden;
        thread::Builder::new().spawn(move || {
            let result = Arc::unwrap_or_clone(list).scan(hidden, &worker_cancel).and_then(|(list, report)| {
                let encoded = (report.checked > 0).then(|| serde_json::to_vec(&list))
                    .transpose().map_err(io::Error::other)?;
                Ok(ScanResult { list, report, encoded })
            });
            drop(slot);
            let _ = sender.send(result);
        })?;
        self.request = Some(ScanRequest { receiver, canceled });
        Ok(())
    }

    pub(super) fn poll(&mut self) -> Option<ScanNotice> {
        if let Some(request) = &self.request {
            let result = match request.receiver.try_recv() {
                Ok(result) => result,
                Err(mpsc::TryRecvError::Empty) => return None,
                Err(error) => Err(io::Error::other(error)),
            };
            let canceled = request.canceled.load(Ordering::Acquire);
            self.request = None;
            if !canceled {
                return Some(match result.and_then(|result| self.commit_scan(result)) {
                    Ok(notice) => notice,
                    Err(error) => self.scan_error(error),
                });
            }
        }
        if let Err(error) = self.start_scan() {
            return Some(self.scan_error(error));
        }
        None
    }

    fn scan_error(&mut self, error: io::Error) -> ScanNotice {
        self.details = vec![error.to_string()];
        ScanNotice {
            text: format!("Nie udało się odświeżyć wykazu zmian. Szczegóły są pod „{SCAN_DETAILS}”."),
            important: true,
        }
    }

    fn commit_scan(&mut self, result: ScanResult) -> io::Result<ScanNotice> {
        let initialized = result.list.folders.iter().zip(&self.list.folders)
            .any(|(new, old)| old.last_scan.is_none() && new.last_scan.is_some());
        if let Some(encoded) = result.encoded {
            self.store.save_bytes(encoded)?;
        }
        let incomplete = result.report.incomplete_message();
        self.details = result.report.details;
        self.list = Arc::new(result.list);
        if let Some(text) = incomplete {
            return Ok(ScanNotice { text, important: true });
        }
        let visible = self.list.changes.iter().filter(|change| change.is_visible(self.hidden)).count();
        let text = if initialized {
            "Zapisano stan początkowy. Kolejne sprawdzenie pokaże zmiany.".to_owned()
        } else if visible == 0 {
            "Brak nowych i zmienionych plików.".to_owned()
        } else {
            format!("Pozycji w wykazie zmian: {visible}.")
        };
        Ok(ScanNotice { text, important: false })
    }
}

fn canonical_watch_folder(path: &Path) -> io::Result<PathBuf> {
    if !path.is_absolute() {
        return Err(io::Error::other("Wpisz pełną ścieżkę folderu."));
    }
    let directory = fs::canonicalize(path)?;
    if !directory.is_dir() {
        return Err(io::Error::other("Wskazana ścieżka nie jest folderem."));
    }
    let printed = directory
        .to_str()
        .ok_or_else(|| io::Error::other("Nie można odczytać nazwy folderu."))?;
    if let Some(network_path) = printed.strip_prefix(r"\\?\UNC\") {
        Ok(PathBuf::from(format!(r"\\{network_path}")))
    } else {
        Ok(printed
            .strip_prefix(r"\\?\")
            .filter(|path| path.as_bytes().get(1) == Some(&b':'))
            .map(PathBuf::from)
            .unwrap_or(directory))
    }
}

impl AppState {
    pub(super) unsafe fn show_watched_changes(&mut self, panel_index: usize) {
        let mut history = match WatchSession::open(self.view_options.show_hidden) {
            Ok(value) => value,
            Err(error) => {
                self.report_error(format!("Nie udało się otworzyć wykazu zmian. {error}"));
                return;
            }
        };
        let mut preferred = None;
        let mut view = ResultView::default();
        loop {
            let paths = history.paths();
            view.marked.retain(|path| paths.contains(path));
            let announcement = self.take_window_speech();
            let selection = command_picker::show_watched_changes(
                self.hwnd,
                &mut history,
                preferred,
                &self.nvda,
                self.view_options,
                &self.settings.keyboard_shortcuts,
                &self.settings.quick_filters,
                &mut view,
                self.file_undo.unavailable(),
                announcement.as_deref(),
            );
            let (mut selection, position) = match selection {
                Ok(result) => result,
                Err(error) => { self.report_error(error); return; }
            };
            let paths = history.paths();
            let mut focused = position.focused.and_then(|index| paths.get(index)).cloned();
            preferred = history.preferred_file(focused.as_deref());
            if selection == Some(Target::FileResultCommands) {
                match self.choose_file_result_command(&position.files(Mode::ChangedFiles, |index| paths.get(index).map(PathBuf::as_path)), &view.marked, None) {
                    Ok(Some(command)) => selection = Some(command),
                    Ok(None) => continue,
                    Err(error) => { self.report_error(error); continue; }
                }
            }
            match selection {
                Some(Target::FileResultCommand(command)) => {
                    let files = position.files(Mode::ChangedFiles, |index| paths.get(index).map(PathBuf::as_path));
                    let action = command.prepare(&files, &mut view.marked, clipboard_files::has_file_paths());
                    let changed = match self.run_file_result_action(panel_index, action) {
                        ResultMutation::Renamed(from, to) => {
                            history.invalidate_scan();
                            Arc::make_mut(&mut history.list).renamed(&from, &to);
                            if view.marked.remove(&from) { view.marked.insert(to.clone()); }
                            focused = Some(to);
                            true
                        }
                        ResultMutation::Copied(copied) => {
                            history.invalidate_scan();
                            view.marked.retain(|path| !copied.contains(path));
                            false
                        }
                        ResultMutation::Moved(moved) => {
                            history.invalidate_scan();
                            if let Some(index) = position.focused && paths.get(index).is_some_and(|path| moved.contains(path)) {
                                focused = neighboring_file(&paths, &position.visible, index, |path| !moved.contains(path));
                            }
                            Arc::make_mut(&mut history.list).remove_moved(&moved)
                        }
                        ResultMutation::Undone(changes) => {
                            view.reconcile_undo(&mut focused, &changes);
                            if history.list.folders.iter().any(|folder| changes.touched(&folder.path)) {
                                history.invalidate_scan();
                                history.request_scan();
                                focused = focused.or_else(|| changes.restored_paths().next().map(Path::to_path_buf));
                                history.restore_focus = focused.clone();
                            }
                            false
                        }
                        ResultMutation::Focused(path) => {
                            focused = Some(path);
                            false
                        }
                        ResultMutation::None => false,
                    };
                    if changed && let Err(error) = history.store.save(&history.list) {
                        self.report_error(format!("Nie udało się zapisać wykazu zmian. {error}"));
                    }
                    preferred = history.preferred_file(focused.as_deref());
                }
                Some(Target::FileResultFilters(index)) => {
                    let path = index.and_then(|index| paths.get(index)).or(focused.as_ref());
                    if let Some(filter) = self.choose_file_result_filter(
                        path.map(PathBuf::as_path), view.filter.is_some(), Mode::FileResultFilters { search: false },
                    ) {
                        self.notify_in_next_window(view.apply_filter(filter));
                    }
                }
                Some(Target::AddWatchedFolder) => {
                    if self.add_watched_folder(panel_index, &mut history.store, &mut history.list) {
                        history.invalidate_scan();
                        history.request_scan();
                    }
                }
                Some(Target::ManageWatchedFolders) => {
                    if self.manage_watched_folders(&mut history.store, &mut history.list) {
                        history.invalidate_scan();
                        history.details.clear();
                    }
                }
                Some(Target::WatchScanDetails) => {
                    show_info_prompt(
                        self.hwnd,
                        "Wynik sprawdzenia folderów",
                        history.details.clone(),
                        Some(&self.nvda),
                    );
                    preferred = Some(Target::WatchScanDetails);
                }
                Some(Target::ChangedFile { index, action }) => {
                    let Some(change) = history.list.changes.get(index) else {
                        continue;
                    };
                    let path = change.path.clone();
                    match action {
                        HistoryAction::Open if path.is_file() => {
                            match self.open_and_record_local_file(&path) {
                                Ok(()) => self.notify(format!("Otwieram {}", display_name(&path))),
                                Err(error) => self.report_error(error),
                            }
                            return;
                        }
                        HistoryAction::ShowFolder
                            if let Some(folder) =
                                path.parent().filter(|folder| folder.is_dir()) =>
                        {
                            self.open_local_location(panel_index, folder.to_path_buf(), Some(path));
                            return;
                        }
                        HistoryAction::Remove => {
                            let mut next = (*history.list).clone();
                            next.changes.remove(index);
                            if self.save_changed_files(&mut history.store, &mut history.list, next) {
                                history.invalidate_scan();
                                view.marked.remove(&path);
                                self.notify_in_next_window(
                                    "Ukryto wpis do następnej zmiany pliku.",
                                );
                                let next = neighboring_file(&paths, &position.visible, index, |_| true);
                                preferred = history.preferred_file(next.as_deref());
                            }
                        }
                        _ => {
                            self.notify_in_next_window("Plik lub jego folder jest niedostępny.");
                            preferred = Some(Target::ChangedFile {
                                index,
                                action: HistoryAction::Open,
                            });
                        }
                    }
                }
                _ => return,
            }
        }
    }

    unsafe fn add_watched_folder(
        &mut self,
        panel_index: usize,
        store: &mut WatchStore,
        list: &mut Arc<WatchList>,
    ) -> bool {
        let initial = self.panels[panel_index]
            .current_dir()
            .map(|folder| folder.display().to_string())
            .unwrap_or_default();
        let Some(input) = show_input_dialog(
            self.hwnd,
            "Dodaj obserwowany folder",
            "Pełna ścieżka folderu z podfolderami",
            &initial,
            Some(&self.nvda),
        ) else {
            return false;
        };
        let candidate = PathBuf::from(input.trim());
        match run_read_only_worker(
            self.hwnd,
            "Sprawdzanie folderu",
            Vec::new(),
            &self.nvda,
            move |_| canonical_watch_folder(&candidate),
        ) {
            Ok(Some(Ok(path))) => {
                if list
                    .folders
                    .iter()
                    .any(|folder| path.starts_with(&folder.path) || folder.path.starts_with(&path))
                {
                    self.notify_in_next_window("Ten folder lub część jego drzewa już jest obserwowana.");
                    return false;
                }
                let mut next = (**list).clone();
                next.folders.push(Folder {
                    path,
                    last_scan: None,
                });
                self.save_changed_files(store, list, next)
            }
            Ok(None) => false,
            Ok(Some(Err(error))) | Err(error) => {
                self.report_error(format!("Nie udało się dodać folderu. {error}"));
                false
            }
        }
    }

    unsafe fn manage_watched_folders(&mut self, store: &mut WatchStore, list: &mut Arc<WatchList>) -> bool {
        let entries: Vec<_> = list
            .folders
            .iter()
            .enumerate()
            .map(|(index, folder)| Entry {
                search_name: Some(display_name(&folder.path)),
                target: Target::Choice(index),
                label: format!("Przestań obserwować folder {}", folder.path.display()),
            })
            .collect();
        let result = command_picker::show(self.hwnd, Mode::WatchedFolders, &entries, &self.nvda);
        match result {
            Ok(Some(Target::Choice(index))) if let Some(folder) = list.folders.get(index) => {
                if confirm_yes_no(
                    self.hwnd,
                    "Przestań obserwować folder",
                    format!(
                        "Czy usunąć folder {} z obserwowanych? Pliki pozostaną na dysku.",
                        folder.path.display()
                    ),
                    &self.nvda,
                ) {
                    let mut next = (**list).clone();
                    next.folders.remove(index);
                    next.changes.retain(|change| change.folder != folder.path);
                    return self.save_changed_files(store, list, next);
                }
            }
            Err(error) => self.report_error(error),
            _ => {}
        }
        false
    }

    fn save_changed_files(
        &mut self,
        store: &mut WatchStore,
        list: &mut Arc<WatchList>,
        next: WatchList,
    ) -> bool {
        if let Err(error) = store.save(&next) {
            self.report_error(format!("Nie udało się zapisać wykazu zmian. {error}"));
            return false;
        }
        *list = Arc::new(next);
        true
    }
}

pub(super) fn neighboring_file(paths: &[PathBuf], visible: &[usize], index: usize, available: impl Fn(&Path) -> bool) -> Option<PathBuf> {
    let row = visible.iter().position(|&candidate| candidate == index)?;
    visible[row + 1..].iter().chain(visible[..row].iter().rev())
        .filter_map(|&candidate| paths.get(candidate)).find(|path| available(path)).cloned()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn pending_scan(root: &Path) -> (WatchSession, Sender<io::Result<ScanResult>>, ScanResult) {
        let watched = root.join("Folder");
        fs::create_dir_all(&watched).unwrap();
        let canceled = AtomicBool::new(false);
        let baseline = scan_folder(&watched, &canceled).unwrap();
        let cached = watched.join("Wcześniejszy plik.txt");
        fs::write(&cached, "wcześniej").unwrap();
        let (list, _) = WatchList {
            folders: vec![Folder { path: watched.clone(), last_scan: Some(baseline.stamps) }],
            ..Default::default()
        }.scan(false, &canceled).unwrap();
        let mut store = WatchStore { path: root.join("watched-files.json"), saved: None };
        store.save(&list).unwrap();
        fs::write(watched.join("Nowy plik.txt"), "nowy").unwrap();
        let (updated, report) = list.clone().scan(false, &canceled).unwrap();
        let encoded = Some(serde_json::to_vec(&updated).unwrap());
        let (sender, receiver) = mpsc::channel();
        let history = WatchSession {
            store, list: Arc::new(list), details: Vec::new(), queued: false,
            request: Some(ScanRequest { receiver, canceled: Arc::new(AtomicBool::new(false)) }),
            hidden: false, restore_focus: None,
        };
        (history, sender, ScanResult { list: updated, report, encoded })
    }

    #[test]
    fn pending_scan_keeps_cached_rows_and_applies_the_new_snapshot_on_completion() {
        let root = unique_temp_file_path("AmigaFmTests", "watched-background").unwrap();
        let (mut history, sender, updated) = pending_scan(&root);
        let cached = history.paths();
        assert_eq!(cached.len(), 1);
        assert!(history.scanning());
        assert!(history.entries(false).iter().any(|entry| entry.label.contains("Wcześniejszy plik")));
        assert!(history.poll().is_none());
        sender.send(Ok(updated)).unwrap();
        let notice = history.poll().unwrap();
        assert!(!notice.important);
        assert!(!history.scanning());
        assert_eq!(history.paths().len(), 2);
        assert!(history.restored_focus(cached.first().map(PathBuf::as_path)).is_some());
        assert_eq!(WatchStore::read(&history.store.path).unwrap(), history.store.saved);
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn an_invalidated_scan_cannot_put_a_removed_folder_back_into_history() {
        let root = unique_temp_file_path("AmigaFmTests", "watched-background-invalidation").unwrap();
        let (mut history, sender, updated) = pending_scan(&root);
        let empty = WatchList::default();
        history.store.save(&empty).unwrap();
        history.list = Arc::new(empty);
        history.invalidate_scan();
        sender.send(Ok(updated)).unwrap();
        assert!(history.poll().is_none());
        assert!(!history.scanning());
        assert!(history.paths().is_empty());
        let saved: WatchList = serde_json::from_slice(&fs::read(&history.store.path).unwrap()).unwrap();
        assert!(saved.folders.is_empty() && saved.changes.is_empty());
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn file_operations_keep_the_watched_history_in_sync_with_the_next_scan() {
        let root = unique_temp_file_path("AmigaFmTests", "watched-file-operations").unwrap();
        let watched = root.join("Obserwowane");
        fs::create_dir_all(&watched).unwrap();
        let canceled = AtomicBool::new(false);
        let baseline = scan_folder(&watched, &canceled).unwrap();
        let list = WatchList {
            folders: vec![Folder { path: watched.clone(), last_scan: Some(baseline.stamps) }],
            ..Default::default()
        };
        let first = watched.join("Pierwszy.txt");
        let second = watched.join("Drugi.bin");
        fs::write(&first, b"pierwszy").unwrap();
        fs::write(&second, b"drugi").unwrap();
        let (mut list, _) = list.scan(false, &canceled).unwrap();
        assert_eq!(list.changes.len(), 2);

        let renamed = watched.join("Nowa nazwa.txt");
        fs::rename(&first, &renamed).unwrap();
        list.renamed(&first, &renamed);
        assert_eq!(list.changes.len(), 2);
        assert!(list.preferred_file(Some(&renamed)).is_some());
        assert!(list.preferred_file(Some(&first)).is_none());
        let (mut list, report) = list.scan(false, &canceled).unwrap();
        assert!(report.details[0].ends_with("sprawdzenia: 0."));
        assert_eq!(list.changes.iter().filter(|change| change.path == renamed).count(), 1);

        let destination = root.join("Drugi.bin");
        fs::rename(&second, &destination).unwrap();
        assert!(list.remove_moved(&HashSet::from([second.clone()])));
        assert_eq!(list.changes.len(), 1);
        assert!(list.preferred_file(Some(&renamed)).is_some());
        assert!(!list.folders[0].last_scan.as_ref().unwrap().contains_key(&second));
        fs::rename(&destination, &second).unwrap();
        let (list, report) = list.scan(false, &canceled).unwrap();
        assert!(report.details[0].ends_with("sprawdzenia: 1."));
        assert_eq!(list.changes.len(), 2);
        assert!(list.preferred_file(Some(&second)).is_some());
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn focus_returns_to_a_visible_neighbor_after_hiding_or_moving_a_file() {
        let paths = ["Pierwszy.txt", "Ukryty przez filtr.wav", "Drugi.txt", "Trzeci.txt"].map(PathBuf::from);
        assert_eq!(neighboring_file(&paths, &[0, 2, 3], 2, |_| true), Some(paths[3].clone()));
        assert_eq!(neighboring_file(&paths, &[0, 2, 3], 2, |path| path != paths[3]), Some(paths[0].clone()));
        assert_eq!(neighboring_file(&paths, &[2], 2, |_| true), None);
    }

    #[test]
    fn failed_folders_keep_their_baseline_while_available_folders_are_checked() {
        let root = unique_temp_file_path("AmigaFmTests", "watched-folders").unwrap();
        let available = root.join("Dostępny");
        let missing = root.join("Niedostępny");
        fs::create_dir_all(&available).unwrap();
        let saved = Snapshot::from([(
            missing.join("Wcześniejszy plik.txt"),
            Stamp {
                created: 1,
                modified: 2,
                length: 3,
            },
        )]);
        let list = WatchList {
            folders: vec![
                Folder {
                    path: missing,
                    last_scan: Some(saved.clone()),
                },
                Folder {
                    path: available.clone(),
                    last_scan: None,
                },
            ],
            changes: Vec::new(),
        };
        let canceled = AtomicBool::new(false);
        let (list, report) = list.scan(false, &canceled).unwrap();
        assert_eq!(list.folders[0].last_scan.as_ref(), Some(&saved));
        assert_eq!(list.folders[1].last_scan.as_ref(), Some(&Snapshot::new()));
        assert!(
            report
                .incomplete_message()
                .unwrap()
                .starts_with("Sprawdzono 1 z 2")
        );
        assert!(report.details[0].contains("Folder jest niedostępny"));
        fs::remove_dir(&available).unwrap();
        fs::remove_dir(&root).unwrap();

        let (_, report) = list.scan(false, &canceled).unwrap();
        assert!(
            report
                .incomplete_message()
                .unwrap()
                .starts_with("Nie udało się sprawdzić żadnego")
        );
    }

    #[test]
    fn a_followup_scan_records_new_and_modified_files_and_keeps_dismissed_entries_hidden() {
        let folder = PathBuf::from(r"C:\Pobrane");
        let first = folder.join("pierwszy.txt");
        let second = folder.join("drugi.txt");
        let before = Stamp {
            created: 1,
            modified: 1,
            length: 10,
        };
        let after = Stamp {
            created: 1,
            modified: 3,
            length: 10,
        };
        let initial = Snapshot::from([(first.clone(), before.clone())]);
        let updated = ScannedFolder {
            stamps: Snapshot::from([(first.clone(), after), (second.clone(), before)]),
            hidden: HashSet::new(),
        };
        let mut changes = Vec::new();
        let now = SystemTime::now();
        assert_eq!(
            update_changes(&mut changes, &folder, &initial, &updated, now, false),
            2
        );
        assert_eq!(changes[0].path, first);
        assert!(changes[0].kind == Kind::Modified);
        assert!(changes[1].kind == Kind::New);
        changes.remove(0);
        assert_eq!(
            update_changes(&mut changes, &folder, &updated.stamps, &updated, now, false),
            0
        );
        assert_eq!(changes[0].path, second);
        assert_eq!(changes.len(), 1);
        assert_eq!(
            update_changes(
                &mut changes,
                &folder,
                &updated.stamps,
                &ScannedFolder::default(),
                now,
                false
            ),
            0
        );
        assert!(changes.is_empty());
    }

    #[test]
    fn observed_changes_respect_hidden_attributes_without_replacing_the_history() {
        use windows_sys::Win32::Storage::FileSystem::SetFileAttributesW;

        let root = unique_temp_file_path("AmigaFmTests", "watched-hidden").unwrap();
        let subfolder = root.join("Ukryty folder");
        let visible = root.join("Widoczny.txt");
        let hidden = root.join("Ukryty.txt");
        let child = subfolder.join("W podfolderze.txt");
        fs::create_dir_all(&subfolder).unwrap();
        for path in [&visible, &hidden, &child] {
            fs::write(path, "Treść próby").unwrap();
        }
        for path in [&hidden, &subfolder] {
            assert_ne!(
                unsafe { SetFileAttributesW(path_wide(path).as_ptr(), FILE_ATTRIBUTE_HIDDEN) },
                0
            );
        }
        let list = WatchList {
            folders: vec![Folder {
                path: root.clone(),
                last_scan: Some(Snapshot::new()),
            }],
            changes: Vec::new(),
        };
        let canceled = AtomicBool::new(false);
        let (list, report) = list.scan(false, &canceled).unwrap();
        assert!(report.details[0].ends_with("sprawdzenia: 1."));
        let files = |show_hidden| {
            list.entries(false, false, show_hidden, true)
                .into_iter()
                .filter_map(|row| row.search_name)
                .collect::<HashSet<_>>()
        };
        assert_eq!(files(false), HashSet::from(["Widoczny.txt".to_owned()]));
        assert_eq!(
            files(true),
            HashSet::from([
                "Widoczny.txt".to_owned(),
                "Ukryty.txt".to_owned(),
                "W podfolderze.txt".to_owned(),
            ])
        );

        // An older profile had change records with no visibility metadata.
        let mut legacy = serde_json::to_value(&list).unwrap();
        for change in legacy["changes"].as_array_mut().unwrap() {
            change.as_object_mut().unwrap().remove("hidden");
        }
        let restored: WatchList = serde_json::from_value(legacy).unwrap();
        let (rescanned, report) = restored.scan(true, &canceled).unwrap();
        assert!(report.details[0].ends_with("sprawdzenia: 0."));
        assert_eq!(
            serde_json::to_value(&rescanned.changes).unwrap(),
            serde_json::to_value(&list.changes).unwrap()
        );
        for path in [&visible, &hidden, &child] {
            fs::remove_file(path).unwrap();
        }
        fs::remove_dir(subfolder).unwrap();
        fs::remove_dir(root).unwrap();
    }
}
