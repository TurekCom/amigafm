use super::*;
use std::cell::Cell;
use std::os::windows::io::{AsRawHandle, FromRawHandle, OwnedHandle};
use std::sync::{Condvar, MutexGuard, PoisonError};
use windows_sys::Win32::{
    Foundation::{HANDLE, INVALID_HANDLE_VALUE, WAIT_OBJECT_0},
    Storage::FileSystem::{
        FILE_NOTIFY_CHANGE_ATTRIBUTES, FILE_NOTIFY_CHANGE_DIR_NAME, FILE_NOTIFY_CHANGE_FILE_NAME,
        FILE_NOTIFY_CHANGE_LAST_WRITE, FILE_NOTIFY_CHANGE_SIZE, FindCloseChangeNotification,
        FindFirstChangeNotificationW, FindNextChangeNotification,
    },
    System::Threading::{
        CreateEventW, INFINITE, ResetEvent, SetEvent, WaitForMultipleObjects, WaitForSingleObject,
    },
    UI::{
        Input::KeyboardAndMouse::IsWindowEnabled,
        WindowsAndMessaging::{
            IsIconic, LB_DELETESTRING, LB_GETCARETINDEX, LB_GETTOPINDEX, LB_INSERTSTRING,
            WM_SETREDRAW,
        },
    },
};

const SETTLE: Duration = Duration::from_millis(350);
const RELEASE_LIMIT: Duration = Duration::from_secs(2);

fn event(manual_reset: i32) -> Option<OwnedHandle> {
    unsafe {
        let event = CreateEventW(null(), manual_reset, 0, null());
        (!event.is_null()).then(|| OwnedHandle::from_raw_handle(event))
    }
}

// A watcher holds its folder open, and Windows then refuses to rename, move or delete
// any folder above it. Each open watcher is listed here so that it can be asked to let go.
static LEASES: Mutex<Vec<Arc<Lease>>> = Mutex::new(Vec::new());

struct Lease {
    path: PathBuf,
    state: Mutex<LeaseState>,
    changed: Condvar,
    // Wakes the watcher; set while somebody holds it back.
    asked: Option<OwnedHandle>,
}

struct LeaseState {
    open: bool,
    holds: usize,
}

impl Lease {
    fn lock(&self) -> MutexGuard<'_, LeaseState> {
        self.state.lock().unwrap_or_else(PoisonError::into_inner)
    }
}

fn comparable(path: &Path) -> PathBuf {
    let text = path.to_string_lossy().to_lowercase();
    PathBuf::from(text.strip_prefix(r"\\?\").unwrap_or(&text))
}

/// Keeps the watchers in a folder away from it. They come back when this is dropped,
/// whether the operation succeeded or not.
pub(super) struct Released(Vec<Arc<Lease>>);

pub(super) fn release_below(folder: &Path) -> Released {
    let folder = comparable(folder);
    let leases = LEASES.lock().unwrap_or_else(PoisonError::into_inner);
    let below: Vec<_> = leases.iter().filter(|lease| lease.path.starts_with(&folder)).cloned().collect();
    drop(leases);
    for lease in &below {
        lease.lock().holds += 1;
        if let Some(asked) = &lease.asked {
            unsafe { SetEvent(asked.as_raw_handle()) };
        }
    }
    let deadline = Instant::now() + RELEASE_LIMIT;
    for lease in &below {
        let left = deadline.saturating_duration_since(Instant::now());
        let _ = lease.changed.wait_timeout_while(lease.lock(), left, |state| state.open);
    }
    Released(below)
}

impl Drop for Released {
    fn drop(&mut self) {
        for lease in &self.0 {
            lease.lock().holds -= 1;
            lease.changed.notify_all();
        }
    }
}

// A loader sleeps on a quiet folder until something changes, possibly for hours.
// Canceling it therefore has to wake the thread, not only set the flag.
pub(super) struct LoadToken {
    canceled: AtomicBool,
    wake: Option<OwnedHandle>,
    // Set when the main window may have been restored; resets by itself.
    shown: Option<OwnedHandle>,
    // The user can change the order while the loader watches the folder.
    sort: Mutex<PanelSort>,
}

impl LoadToken {
    pub(super) fn new(sort: PanelSort) -> Self {
        Self {
            canceled: AtomicBool::new(false),
            wake: event(1),
            shown: event(0),
            sort: Mutex::new(sort),
        }
    }

    pub(super) fn set_sort(&self, sort: PanelSort) {
        *self
            .sort
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner) = sort;
    }

    pub(super) fn cancel(&self) {
        self.canceled.store(true, Ordering::Release);
        if let Some(wake) = &self.wake {
            unsafe {
                SetEvent(wake.as_raw_handle());
            }
        }
    }

    pub(super) fn window_shown(&self) {
        if let Some(shown) = &self.shown {
            unsafe {
                SetEvent(shown.as_raw_handle());
            }
        }
    }

    // Sleep for a while. True means that the loader was canceled.
    pub(super) fn pause(&self, time: Duration) -> bool {
        match &self.wake {
            Some(wake) => unsafe {
                WaitForSingleObject(wake.as_raw_handle(), time.as_millis() as u32);
            },
            None => thread::sleep(time),
        }
        self.canceled.load(Ordering::Acquire)
    }

    pub(super) fn flag(&self) -> &AtomicBool {
        &self.canceled
    }
}

pub(super) struct Watch<'a> {
    path: &'a Path,
    handle: Cell<HANDLE>,
    lease: Arc<Lease>,
}

impl Drop for Watch<'_> {
    fn drop(&mut self) {
        LEASES.lock().unwrap_or_else(PoisonError::into_inner).retain(|lease| !Arc::ptr_eq(lease, &self.lease));
        self.close(&mut self.lease.lock());
    }
}

fn first_change(path: &Path) -> Option<HANDLE> {
    let flags = FILE_NOTIFY_CHANGE_FILE_NAME
        | FILE_NOTIFY_CHANGE_DIR_NAME
        | FILE_NOTIFY_CHANGE_ATTRIBUTES
        | FILE_NOTIFY_CHANGE_SIZE
        | FILE_NOTIFY_CHANGE_LAST_WRITE;
    let handle = unsafe { FindFirstChangeNotificationW(path_wide(path).as_ptr(), 0, flags) };
    (handle != INVALID_HANDLE_VALUE).then_some(handle)
}

impl<'a> Watch<'a> {
    pub(super) fn open(path: &'a Path) -> Option<Self> {
        if is_unc_path(path) || !file_details::is_local_volume(path) {
            return None;
        }
        let handle = first_change(path)?;
        let lease = Arc::new(Lease {
            path: comparable(path),
            state: Mutex::new(LeaseState { open: true, holds: 0 }),
            changed: Condvar::new(),
            asked: event(1),
        });
        LEASES.lock().unwrap_or_else(PoisonError::into_inner).push(lease.clone());
        Some(Self { path, handle: Cell::new(handle), lease })
    }

    fn close(&self, state: &mut LeaseState) {
        let handle = self.handle.replace(INVALID_HANDLE_VALUE);
        if handle != INVALID_HANDLE_VALUE {
            unsafe { FindCloseChangeNotification(handle) };
        }
        state.open = false;
        self.lease.changed.notify_all();
    }

    // Let go of the folder while somebody works on a folder above it. True means that
    // changes may have been missed, None that the loader was canceled or the folder is gone.
    fn step_aside(&self, token: &LoadToken) -> Option<bool> {
        let mut state = self.lease.lock();
        if state.holds == 0 {
            // The request may have ended before this watcher noticed it. Holds grow before
            // the event is set, so a newer request cannot be lost here.
            if let Some(asked) = &self.lease.asked {
                unsafe { ResetEvent(asked.as_raw_handle()) };
            }
            return Some(false);
        }
        self.close(&mut state);
        // A replaced folder can be missing for a moment after its watcher is let back.
        let mut attempts = 20;
        while attempts > 0 {
            if token.canceled.load(Ordering::Acquire) {
                return None;
            }
            if state.holds == 0 {
                if let Some(handle) = first_change(self.path) {
                    self.handle.set(handle);
                    state.open = true;
                    if let Some(asked) = &self.lease.asked {
                        unsafe { ResetEvent(asked.as_raw_handle()) };
                    }
                    return Some(true);
                }
                attempts -= 1;
            }
            state = self.lease.changed.wait_timeout(state, Duration::from_millis(100))
                .unwrap_or_else(PoisonError::into_inner).0;
        }
        None
    }

    // Sleep while nobody can see the list. False means that the loader has to end.
    fn wait_until_shown(&self, token: &LoadToken, owner: HWND) -> bool {
        while !owner.is_null() && unsafe { IsIconic(owner) } != 0 {
            if let (Some(wake), Some(shown), Some(asked)) = (&token.wake, &token.shown, &self.lease.asked) {
                let handles = [wake.as_raw_handle(), shown.as_raw_handle(), asked.as_raw_handle()];
                unsafe { WaitForMultipleObjects(3, handles.as_ptr(), 0, INFINITE) };
            } else {
                token.pause(SETTLE);
            }
            if token.canceled.load(Ordering::Acquire) || self.step_aside(token).is_none() {
                return false;
            }
        }
        true
    }

    fn changed(&self) -> bool {
        unsafe { WaitForSingleObject(self.handle.get(), 0) == WAIT_OBJECT_0 }
    }

    // Sleep until the folder changes. False means that the loader was canceled or asked to let go.
    fn wait_for_change(&self, token: &LoadToken) -> bool {
        let (Some(wake), Some(asked)) = (&token.wake, &self.lease.asked) else {
            while !token.pause(SETTLE) && self.lease.lock().holds == 0 {
                if self.changed() {
                    return true;
                }
            }
            return false;
        };
        let handles = [wake.as_raw_handle(), self.handle.get(), asked.as_raw_handle()];
        unsafe { WaitForMultipleObjects(3, handles.as_ptr(), 0, INFINITE) == WAIT_OBJECT_0 + 1 }
    }

    // Keep the original loader alive. Its cancellation token and generation also
    // guard rescan results when the user has already navigated somewhere else.
    pub(super) fn run(
        self,
        token: &LoadToken,
        owner: HWND,
        show_hidden: bool,
        mut dirty: bool,
        mut publish: impl FnMut(Vec<PanelEntry>, PanelSort) -> bool,
    ) {
        let cancel = token.flag();
        let blocked = || !owner.is_null() && unsafe { IsWindowEnabled(owner) } == 0;
        let mut last_scan = Instant::now();
        // Rescan a slow or huge folder less often, but keep it reasonably fresh.
        let mut rest = Duration::ZERO;
        // The notification fires once and then stays quiet until it is armed again.
        let mut armed = true;
        while !cancel.load(Ordering::Relaxed) {
            match self.step_aside(token) {
                None => break,
                Some(true) => (dirty, armed) = (true, true),
                Some(false) => {}
            }
            if !dirty {
                if !self.wait_for_change(token) {
                    continue;
                }
                dirty = true;
                armed = false;
            }
            if !self.wait_until_shown(token, owner) {
                break;
            }
            // Do not wait forever for a quiet folder during a download.
            let mut due = last_scan.elapsed() >= rest.max(Duration::from_secs(2));
            if !due || blocked() {
                // Let the changes settle, waking up once for a whole burst.
                if !armed && !self.arm() {
                    break;
                }
                armed = true;
                if token.pause(SETTLE) {
                    break;
                }
                if self.changed() {
                    armed = false;
                } else {
                    due = last_scan.elapsed() >= rest;
                }
                if !due || blocked() {
                    continue;
                }
            }
            // Arm before reading so changes during the scan are not lost.
            if !armed && !self.arm() {
                break;
            }
            armed = true;
            last_scan = Instant::now();
            dirty = false;
            let Ok(mut rows) = read_filesystem_entries(self.path, show_hidden, cancel) else {
                // Do not replace a usable listing or open an error dialog in the background.
                continue;
            };
            if cancel.load(Ordering::Relaxed) {
                break;
            }
            let sort = *token
                .sort
                .lock()
                .unwrap_or_else(std::sync::PoisonError::into_inner);
            sort.apply(&mut rows);
            rest = (last_scan.elapsed() * 10).min(Duration::from_secs(5));
            if !publish(rows, sort) {
                break;
            }
        }
    }

    fn arm(&self) -> bool {
        unsafe { FindNextChangeNotification(self.handle.get()) != 0 }
    }
}

fn same_label(a: &PanelEntry, b: &PanelEntry, options: ViewOptions) -> bool {
    a.path == b.path
        && a.kind == b.kind
        && a.name == b.name
        && a.link_target.is_some() == b.link_target.is_some()
        && (!options.show_size || a.size_bytes == b.size_bytes)
        && (!options.show_type || a.type_label == b.type_label)
        && (!options.show_created || a.created_label == b.created_label)
        && (!options.show_modified || a.modified_label == b.modified_label)
}

impl PanelModel {
    // Return the changed middle of the visible list, leaving unchanged rows in
    // the native listbox so that a new file does not reset focus or scroll.
    pub(super) fn replace_local_rows(
        &mut self,
        rows: Vec<PanelEntry>,
        options: ViewOptions,
    ) -> (usize, usize, usize) {
        let old_rows: Vec<_> = self.filter.indices(self.entries.len()).collect();
        let old_row = self
            .filter
            .row_index(self.selected, self.entries.len())
            .unwrap_or(0);
        let mut entries = Self::base_entries(&self.location);
        entries.extend(rows);
        let old = std::mem::replace(&mut self.entries, entries);
        self.filter.rebuild(&self.entries);
        let new_len = self.filter.len(self.entries.len());
        let entry_at = |row| {
            self.filter
                .entry_index(row, self.entries.len())
                .map(|i| &self.entries[i])
        };
        let same = |a: usize, b| same_label(&old[old_rows[a]], entry_at(b).unwrap(), options);
        let common = old_rows.len().min(new_len);
        let start = (0..common).take_while(|&i| same(i, i)).count();
        let tail = (0..common - start)
            .take_while(|&i| same(old_rows.len() - 1 - i, new_len - 1 - i))
            .count();

        let original = old.get(self.selected);
        self.selected = original
            .and_then(|selected| {
                self.filter.indices(self.entries.len()).find(|&index| {
                    let entry = &self.entries[index];
                    entry.path == selected.path && entry.kind == selected.kind
                })
            })
            .or_else(|| {
                self.filter
                    .entry_index(old_row.min(new_len.saturating_sub(1)), self.entries.len())
            })
            .unwrap_or(0);
        if !self.marked.is_empty() {
            let present: HashSet<_> = self
                .entries
                .iter()
                .filter_map(PanelEntry::mark_key)
                .collect();
            self.marked.retain(|p| present.contains(p));
        }
        if start + tail != old_rows.len() || start + tail != new_len {
            // The anchor is a visible row, so inserting above a Shift
            // selection also has to move its anchor, even under a filter.
            if let Some(range) = &mut self.range_selection {
                let anchor = old_rows.get(range.anchor).and_then(|&i| old.get(i));
                let mapped = anchor.and_then(|a| {
                    (0..new_len).find(|&r| {
                        entry_at(r).is_some_and(|b| a.path == b.path && a.kind == b.kind)
                    })
                });
                if let Some(row) = mapped {
                    range.anchor = row;
                } else {
                    self.range_selection = None;
                }
            }
            self.name_jump.reset();
        }
        (start, old_rows.len() - tail, new_len - tail)
    }
}

impl AppState {
    pub(super) unsafe fn apply_folder_update(
        &mut self,
        index: usize,
        mut entries: Vec<PanelEntry>,
        sort: PanelSort,
    ) {
        let panel = &mut self.panels[index];
        let options = self.view_options;
        if !options.auto_refresh_local
            || panel.loading
            || panel.is_search_active()
            || !matches!(panel.location, PanelLocation::Filesystem(_))
        {
            return;
        }
        if options.sort != sort {
            options.sort.apply(&mut entries);
        }
        let list = panel.list_hwnd;
        let old_row = panel.filter.row_index(panel.selected, panel.entries.len());
        let (start, old_end, new_end) = panel.replace_local_rows(entries, options);
        if start == old_end && start == new_end {
            return;
        }
        let top = SendMessageW(list, LB_GETTOPINDEX, 0, 0).max(0) as usize;
        let selected = panel.filter.row_index(panel.selected, panel.entries.len());
        SendMessageW(list, WM_SETREDRAW, 0, 0);
        for row in (start..old_end).rev() {
            SendMessageW(list, LB_DELETESTRING, row, 0);
        }
        for row in start..new_end {
            let index = panel.filter.entry_index(row, panel.entries.len()).unwrap();
            let entry = &panel.entries[index];
            let marked = entry.mark_key().is_some_and(|p| panel.marked.contains(p));
            let label = wide(&entry.visual_label(marked, options, None));
            SendMessageW(list, LB_INSERTSTRING, row, label.as_ptr() as LPARAM);
        }
        let cursor = selected.unwrap_or(usize::MAX);
        // Inserting before the selection shifts LB_GETCURSEL but can leave the
        // keyboard caret (and the accessible focus) at the old row.
        if SendMessageW(list, LB_GETCURSEL, 0, 0) as usize != cursor
            || (selected.is_some() && SendMessageW(list, LB_GETCARETINDEX, 0, 0) as usize != cursor)
        {
            SendMessageW(list, LB_SETCURSEL, cursor, 0);
        }
        if let Some(row) = selected {
            let offset = old_row.unwrap_or(0).saturating_sub(top);
            SendMessageW(list, LB_SETTOPINDEX, row.saturating_sub(offset), 0);
        }
        SendMessageW(list, WM_SETREDRAW, 1, 0);
        InvalidateRect(list, null(), 1);
        if self.active_panel == index && GetFocus() == list {
            self.update_media_preview_for_focus();
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn listbox_caret_tracks_selection_when_a_previous_file_appears_and_disappears() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let root = PathBuf::from(r"C:\Test");
        let file = |name: &str| PanelEntry {
            name: name.into(),
            path: Some(root.join(name)),
            kind: EntryKind::File,
            ..PanelEntry::loading()
        };
        unsafe {
            let parent = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                null(),
                0,
                0,
                0,
                800,
                600,
                null_mut(),
                null_mut(),
                GetModuleHandleW(null()),
                null(),
            );
            assert!(!parent.is_null());
            app.hwnd = parent;
            app.create_controls().unwrap();
            let panel = &mut app.panels[0];
            panel.location = PanelLocation::Filesystem(root.clone());
            panel.entries = PanelModel::base_entries(&panel.location);
            panel.entries.extend([file("B"), file("D")]);
            panel.loading = false;
            panel.selected = 1;
            let list = panel.list_hwnd;
            app.rebuild_panel(0);
            for (names, expected) in [(vec!["A", "B", "D"], 2), (vec!["B", "D"], 1)] {
                app.apply_folder_update(
                    0,
                    names.into_iter().map(file).collect(),
                    PanelSort::default(),
                );
                assert_eq!(SendMessageW(list, LB_GETCURSEL, 0, 0), expected);
                assert_eq!(SendMessageW(list, LB_GETCARETINDEX, 0, 0), expected);
            }
            DestroyWindow(parent);
        }
    }

    #[test]
    fn additions_obey_current_sort_and_keep_the_range_anchor_in_each_panel() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let root = PathBuf::from(r"C:\Test");
        let file = |name: &str| PanelEntry {
            name: name.into(),
            path: Some(root.join(name)),
            kind: EntryKind::File,
            ..PanelEntry::loading()
        };
        for (index, panel) in app.panels.iter_mut().enumerate() {
            panel.location = PanelLocation::Filesystem(root.clone());
            let sort = PanelSort {
                descending: index != 0,
                ..PanelSort::default()
            };
            let options = ViewOptions {
                sort,
                ..ViewOptions::default()
            };
            let mut rows = vec![file("B.txt"), file("D.txt")];
            sort.apply(&mut rows);
            panel.entries = PanelModel::base_entries(&panel.location);
            panel.entries.extend(rows);
            panel.selected = 2;
            let paths = [
                None,
                panel.entries[1].path.as_deref(),
                panel.entries[2].path.as_deref(),
            ];
            range_selection::extend(&mut panel.range_selection, &mut panel.marked, 1, 2, |i| {
                paths[i]
            });
            let current = panel.selected_entry().unwrap().name.clone();
            let mut fresh = ["D.txt", "B.txt", "C.txt", "A.txt", "E.txt"].map(file);
            sort.apply(&mut fresh);
            panel.replace_local_rows(fresh.into(), options);
            assert_eq!(panel.entries[3].name, "C.txt");
            assert_eq!(panel.selected_entry().unwrap().name, current);
            assert_eq!(panel.range_selection.as_ref().unwrap().anchor, 2);
            assert_eq!(panel.marked.len(), 2);
        }
    }

    #[test]
    fn watcher_reports_local_add_resize_and_removal_and_can_stop() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("recording.wav");
        let token = Arc::new(LoadToken::new(PanelSort::default()));
        let stop = token.clone();
        let root = dir.path().to_owned();
        let (tx, rx) = mpsc::channel();
        let task = thread::spawn(move || {
            let watcher = Watch::open(&root).expect("local folder");
            tx.send(None).unwrap();
            watcher.run(&stop, null_mut(), false, false, |entries, _| {
                tx.send(Some(entries)).is_ok()
            });
        });
        let next = || {
            rx.recv_timeout(Duration::from_secs(20))
                .expect("folder update")
        };
        assert!(next().is_none());
        fs::write(&path, b"abc").unwrap();
        let rows = next().unwrap();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0].size_bytes, Some(3));
        fs::write(&path, b"abcdef").unwrap();
        assert_eq!(next().unwrap()[0].size_bytes, Some(6));
        fs::remove_file(&path).unwrap();
        assert!(next().unwrap().is_empty());
        token.cancel();
        task.join().unwrap();
    }

    #[test]
    fn a_watched_folder_does_not_block_operations_on_the_folders_above() {
        let dir = tempfile::tempdir().unwrap();
        let album = dir.path().join("Album");
        let disc = album.join("CD1");
        fs::create_dir_all(&disc).unwrap();
        let token = Arc::new(LoadToken::new(PanelSort::default()));
        let (stop, watched) = (token.clone(), disc.clone());
        let (tx, rx) = mpsc::channel();
        let task = thread::spawn(move || {
            let watcher = Watch::open(&watched).expect("local folder");
            tx.send(0).unwrap();
            watcher.run(&stop, null_mut(), false, false, |rows, _| tx.send(rows.len()).is_ok());
        });
        let next = || rx.recv_timeout(Duration::from_secs(20)).expect("folder update");
        next();
        let moved = dir.path().join("Nowy album");
        // The handle of the watcher really is in the way.
        assert_eq!(fs::rename(&album, &moved).unwrap_err().kind(), io::ErrorKind::PermissionDenied);

        // A failed operation leaves the watcher working.
        fs::write(&moved, b"occupied").unwrap();
        assert!(transfer_io::rename_new(&album, &moved).is_err());
        assert_eq!(next(), 0);
        fs::write(disc.join("1.txt"), b"").unwrap();
        while next() != 1 {}
        fs::remove_file(&moved).unwrap();

        transfer_io::rename_new(&album, &moved).unwrap();
        // The folder comes back under its name, for example when it is replaced or undone.
        transfer_io::rename_new(&moved, &album).unwrap();
        fs::write(disc.join("2.txt"), b"").unwrap();
        while next() != 2 {}

        assert!(delete_local_path(&album, &mut None, &mut Default::default()).unwrap() == OperationResult::Done);
        assert!(!album.exists());
        token.cancel();
        task.join().unwrap();
        assert!(LEASES.lock().unwrap().iter().all(|lease| lease.path != comparable(&disc)));
    }

    #[test]
    fn a_request_that_ended_before_the_watcher_noticed_it_does_not_keep_it_awake() {
        let dir = tempfile::tempdir().unwrap();
        let disc = dir.path().join("CD1");
        fs::create_dir(&disc).unwrap();
        let token = LoadToken::new(PanelSort::default());
        let watcher = Watch::open(&disc).expect("local folder");
        let asked = || unsafe {
            WaitForSingleObject(watcher.lease.asked.as_ref().unwrap().as_raw_handle(), 0) == WAIT_OBJECT_0
        };
        // The folder is still being read, so nobody lets go of it in time.
        drop(release_below(dir.path()));
        assert!(asked() && watcher.lease.lock().open);
        assert_eq!(watcher.step_aside(&token), Some(false));
        assert!(!asked());
        // It still notices changes and the next request.
        fs::write(disc.join("1.txt"), b"").unwrap();
        assert!(watcher.wait_for_change(&token));
        thread::scope(|scope| {
            let request = scope.spawn(|| drop(release_below(dir.path())));
            while !asked() {
                thread::sleep(Duration::from_millis(1));
            }
            assert_eq!(watcher.step_aside(&token), Some(true));
            request.join().unwrap();
        });
        assert!(!asked() && watcher.lease.lock().open);
    }

    #[test]
    fn canceling_wakes_a_watcher_of_a_quiet_folder() {
        let dir = tempfile::tempdir().unwrap();
        let root = dir.path().to_owned();
        let token = Arc::new(LoadToken::new(PanelSort::default()));
        assert!(token.wake.is_some());
        let stop = token.clone();
        let (tx, rx) = mpsc::channel();
        thread::spawn(move || {
            let watcher = Watch::open(&root).expect("local folder");
            assert!(!stop.pause(Duration::from_millis(1)) && !watcher.changed());
            tx.send(()).unwrap();
            watcher.run(&stop, null_mut(), false, false, |_, _| true);
            tx.send(()).unwrap();
        });
        rx.recv_timeout(Duration::from_secs(20))
            .expect("watcher started");
        // Nothing changes here, so without a cancel the watcher sleeps on.
        assert!(rx.recv_timeout(Duration::from_millis(900)).is_err());
        token.cancel();
        rx.recv_timeout(Duration::from_secs(20))
            .expect("watcher stopped");
    }

    #[test]
    fn a_minimized_window_reads_the_folder_once_after_it_is_restored() {
        use windows_sys::Win32::UI::WindowsAndMessaging::{SW_MINIMIZE, SW_SHOWNOACTIVATE};
        let dir = tempfile::tempdir().unwrap();
        let root = dir.path().to_owned();
        let token = Arc::new(LoadToken::new(PanelSort::default()));
        let stop = token.clone();
        let (tx, rx) = mpsc::channel();
        unsafe {
            let owner = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                null(),
                WS_OVERLAPPEDWINDOW,
                0,
                0,
                400,
                300,
                null_mut(),
                null_mut(),
                GetModuleHandleW(null()),
                null(),
            );
            assert!(!owner.is_null());
            ShowWindow(owner, SW_MINIMIZE);
            assert_ne!(IsIconic(owner), 0);
            let window = owner as usize;
            let task = thread::spawn(move || {
                let watcher = Watch::open(&root).expect("local folder");
                tx.send(0).unwrap();
                watcher.run(&stop, window as HWND, false, false, |rows, _| {
                    tx.send(rows.len()).is_ok()
                });
            });
            rx.recv_timeout(Duration::from_secs(20)).unwrap();
            for name in ["1.txt", "2.txt"] {
                fs::write(dir.path().join(name), b"").unwrap();
                assert!(rx.recv_timeout(Duration::from_millis(1500)).is_err());
            }
            ShowWindow(owner, SW_SHOWNOACTIVATE);
            assert_eq!(IsIconic(owner), 0);
            token.window_shown();
            assert_eq!(rx.recv_timeout(Duration::from_secs(20)).unwrap(), 2);
            token.cancel();
            task.join().unwrap();
            DestroyWindow(owner);
        }
    }

    #[test]
    fn watcher_follows_a_sort_change_and_reports_the_order_it_used() {
        let dir = tempfile::tempdir().unwrap();
        fs::write(dir.path().join("A.txt"), b"").unwrap();
        let root = dir.path().to_owned();
        let token = Arc::new(LoadToken::new(PanelSort::default()));
        let stop = token.clone();
        let (tx, rx) = mpsc::channel();
        let task = thread::spawn(move || {
            let watcher = Watch::open(&root).expect("local folder");
            tx.send(None).unwrap();
            watcher.run(&stop, null_mut(), false, false, |rows, sort| {
                tx.send(Some((rows[0].name.clone(), sort))).is_ok()
            });
        });
        rx.recv_timeout(Duration::from_secs(20)).unwrap();
        let sort = PanelSort {
            descending: true,
            ..PanelSort::default()
        };
        token.set_sort(sort);
        fs::write(dir.path().join("B.txt"), b"").unwrap();
        let (first, used) = rx.recv_timeout(Duration::from_secs(20)).unwrap().unwrap();
        assert_eq!(first, "B.txt");
        assert!(used == sort);
        token.cancel();
        task.join().unwrap();
    }

    #[test]
    fn a_burst_of_writes_is_published_a_few_times_and_ends_with_the_final_state() {
        let dir = tempfile::tempdir().unwrap();
        let root = dir.path().to_owned();
        let token = Arc::new(LoadToken::new(PanelSort::default()));
        let stop = token.clone();
        let (tx, rx) = mpsc::channel();
        let task = thread::spawn(move || {
            let watcher = Watch::open(&root).expect("local folder");
            tx.send(0).unwrap();
            watcher.run(&stop, null_mut(), false, false, |rows, _| {
                tx.send(rows[0].size_bytes.unwrap()).is_ok()
            });
        });
        rx.recv_timeout(Duration::from_secs(20)).unwrap();
        for size in 1..=100 {
            fs::write(dir.path().join("download.bin"), vec![b'x'; size]).unwrap();
            thread::sleep(Duration::from_millis(5));
        }
        let mut updates = 0;
        while rx
            .recv_timeout(Duration::from_secs(20))
            .expect("folder update")
            != 100
        {
            updates += 1;
        }
        assert!(updates < 10, "{updates} rescans for one burst");
        token.cancel();
        task.join().unwrap();
    }

    #[test]
    fn auto_refresh_defaults_on_and_respects_saved_opt_out() {
        let old: ViewOptions = serde_json::from_str("{}").unwrap();
        assert!(old.auto_refresh_local);
        let disabled = ViewOptions {
            auto_refresh_local: false,
            ..old
        };
        let saved = serde_json::to_string(&disabled).unwrap();
        assert!(
            !serde_json::from_str::<ViewOptions>(&saved)
                .unwrap()
                .auto_refresh_local
        );
    }
}
