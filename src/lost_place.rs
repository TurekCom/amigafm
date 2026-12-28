use super::*;
use std::path::{Component, Prefix};
use windows_sys::Win32::Foundation::*;

/// A folder that could not be read because it is gone or its drive or server is
/// unavailable, together with the nearest place that still works.
pub(super) struct LostPlace {
    path: PathBuf,
    what: String,
    root_lost: bool,
    refuge: Option<PathBuf>,
}

/// Errors of a drive that is waking up or a connection dropped while idle. The next try can succeed.
pub(super) const RETRY_DELAY: Duration = Duration::from_secs(1);

pub(super) fn may_pass(error: &io::Error) -> bool {
    matches!(error.raw_os_error().map(|code| code as u32),
        Some(ERROR_NETNAME_DELETED | ERROR_UNEXP_NET_ERR | ERROR_SEM_TIMEOUT | ERROR_NOT_READY))
}

/// Reads again once after an error that may pass, unless the wait was canceled.
pub(super) fn read_with_retry<T>(mut read: impl FnMut() -> io::Result<T>, canceled: impl FnOnce() -> bool) -> io::Result<T> {
    match read() {
        Err(error) if may_pass(&error) && !canceled() => read(),
        result => result,
    }
}

impl LostPlace {
    /// The same for an archive whose file is gone; None when the file is still there.
    pub(super) fn find_archive(path: &Path, exists: impl Fn(&Path) -> bool) -> Option<Self> {
        let mut lost = Self::find(path, &fs::metadata(path).err()?, exists)?;
        if !lost.root_lost {
            lost.what = format!("Archiwum {} jest niedostępne", display_name(path));
        }
        Some(lost)
    }

    /// Runs on the loading thread, because asking a dead server can take long.
    pub(super) fn find(path: &Path, error: &io::Error, exists: impl Fn(&Path) -> bool) -> Option<Self> {
        let root = path.ancestors().last()?;
        let root_lost = match error.raw_os_error().map(|code| code as u32) {
            Some(ERROR_NOT_READY | ERROR_REM_NOT_LIST | ERROR_BAD_NETPATH | ERROR_DEV_NOT_EXIST | ERROR_NETNAME_DELETED
                | ERROR_BAD_NET_NAME | ERROR_SEM_TIMEOUT | ERROR_UNEXP_NET_ERR | ERROR_NO_NETWORK | ERROR_NO_NET_OR_BAD_PATH
                | ERROR_NETWORK_UNREACHABLE | ERROR_HOST_UNREACHABLE | ERROR_CONNECTION_UNAVAIL
                | ERROR_DEVICE_NOT_CONNECTED) => true,
            _ if matches!(error.kind(), io::ErrorKind::NotFound | io::ErrorKind::NotADirectory) => !exists(root),
            _ => return None,
        };
        let refuge = if root_lost { None } else {
            path.ancestors().skip(1).find(|folder| exists(folder)).map(Path::to_path_buf)
        };
        let what = if root_lost { root_name(root) } else { format!("Folder {}", display_name(path)) };
        Some(Self { path: path.to_path_buf(), what: format!("{what} jest niedostępny"), root_lost, refuge })
    }

    fn message(&self, favorite: Option<&str>) -> String {
        match favorite {
            Some(name) => format!("Nie można otworzyć folderu „{name}”. {}", self.what),
            None => self.what.clone(),
        }
    }

    // The place shown before still works, unless it was lost together with this one.
    fn keeps(&self, location: &PanelLocation) -> bool {
        let path = match location {
            PanelLocation::Filesystem(path) => path,
            PanelLocation::Archive(archive) => &archive.archive_path,
            _ => return true,
        };
        let lost = if self.root_lost { self.path.ancestors().last().unwrap_or(&self.path) } else { &self.path };
        !path.ancestors().any(|folder| transfer_destinations::same_path(folder, lost))
    }
}

pub(super) fn can_be_read(path: &Path) -> bool {
    match fs::metadata(path) {
        Ok(metadata) => metadata.is_dir(),
        Err(error) => error.kind() == io::ErrorKind::PermissionDenied,
    }
}

fn root_name(root: &Path) -> String {
    match root.components().next() {
        Some(Component::Prefix(prefix)) => match prefix.kind() {
            Prefix::Disk(letter) | Prefix::VerbatimDisk(letter) => format!("Dysk {}", char::from(letter).to_ascii_uppercase()),
            _ => format!("Udział {}", root.display().to_string().trim_end_matches('\\')),
        },
        _ => root.display().to_string(),
    }
}

impl AppState {
    // Going back in the other panel must not move the focus there.
    pub(super) unsafe fn return_to_visit(&mut self, index: usize, visit: panel_navigation::Visit) {
        if self.active_panel == index {
            self.request_visit(index, visit);
        } else {
            self.panels[index].location = visit.location().clone();
            self.start_panel_load(index, None);
        }
    }

    /// Reads again the panels that show something moved away, except those already read.
    pub(super) unsafe fn refresh_panels_left_behind(&mut self, gone: &HashSet<PathBuf>, done: [bool; 2]) {
        for (index, done) in done.into_iter().enumerate() {
            let panel = &mut self.panels[index];
            if done || !gone.iter().any(|path| panel.includes_local_path(path) || panel.is_within(path)) {
                continue;
            }
            panel.marked.retain(|path| !gone.contains(path));
            let preferred = panel.selected_entry().and_then(|entry| entry.path.clone()).filter(|path| !gone.contains(path));
            if let Err(error) = self.refresh_panel_after_mutation(index, preferred) {
                self.report_error(error);
            }
        }
    }

    /// Says once what is unavailable and shows a place that works.
    pub(super) unsafe fn leave_lost_place(&mut self, index: usize, lost: LostPlace, favorite: Option<String>) {
        let mut message = lost.message(favorite.as_deref());
        if self.active_panel != index {
            message.insert_str(0, "Drugi panel: ");
        }
        let panel = &mut self.panels[index];
        panel.loading = false;
        if let Some(previous) = panel.history.current().filter(|visit| lost.keeps(visit.location())) {
            self.return_to_visit(index, previous);
        } else {
            let (location, select) = match lost.refuge {
                Some(folder) => {
                    let name = if folder.parent().is_some() { format!("folder {}", display_name(&folder)) } else {
                        root_name(&folder).replacen("Dysk", "dysk", 1).replacen("Udział", "udział", 1)
                    };
                    message.push_str(&format!(". Pokazuję {name}"));
                    panel.last_filesystem_path = folder.clone();
                    (PanelLocation::Filesystem(folder), None)
                }
                None => {
                    message.push_str(". Pokazuję dyski");
                    (PanelLocation::Drives, lost.path.ancestors().last().map(Path::to_path_buf))
                }
            };
            panel.location = location;
            panel.marked.clear();
            self.start_panel_load(index, select);
        }
        self.notify_result(message);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_lost_drive_or_share_leads_to_the_drives_and_a_lost_folder_to_its_nearest_parent() {
        let missing = io::Error::from_raw_os_error(ERROR_PATH_NOT_FOUND as i32);
        let deep = Path::new(r"E:\Zdjęcia\2026\Lato");
        let lost = LostPlace::find(deep, &missing, |_| false).unwrap();
        assert!(lost.root_lost && lost.refuge.is_none());
        assert_eq!(lost.what, "Dysk E jest niedostępny");
        let gone = LostPlace::find(deep, &missing, |path| path.ancestors().count() <= 2).unwrap();
        assert_eq!(gone.refuge.as_deref(), Some(Path::new(r"E:\Zdjęcia")));
        assert_eq!(gone.message(Some("Wakacje")), "Nie można otworzyć folderu „Wakacje”. Folder Lato jest niedostępny");

        // A dead server is not asked again.
        let offline = io::Error::from_raw_os_error(ERROR_BAD_NETPATH as i32);
        let share = LostPlace::find(Path::new(r"\\serwer\dane\Rok"), &offline, |_| panic!("asked again")).unwrap();
        assert_eq!(share.what, r"Udział \\serwer\dane jest niedostępny");
        assert!(LostPlace::find(deep, &io::ErrorKind::PermissionDenied.into(), |_| true).is_none());

        let folder = |path: &str| PanelLocation::Filesystem(path.into());
        assert!(!lost.keeps(&folder(r"e:\Muzyka")) && lost.keeps(&folder(r"D:\Muzyka")) && lost.keeps(&PanelLocation::Drives));
        assert!(gone.keeps(&folder(r"E:\Zdjęcia\2026")) && !gone.keeps(&folder(r"E:\Zdjęcia\2026\Lato\1")));
    }

    #[test]
    fn a_passing_error_is_tried_once_more_and_a_dead_server_is_not() {
        let attempts = |code: u32, works_later: bool, cancel: bool| {
            let mut count = 0;
            let result = read_with_retry(|| {
                count += 1;
                if works_later && count > 1 { Ok(()) } else { Err(io::Error::from_raw_os_error(code as i32)) }
            }, || cancel);
            (count, result.map_err(|error| error.raw_os_error().unwrap() as u32))
        };
        for code in [ERROR_NETNAME_DELETED, ERROR_UNEXP_NET_ERR, ERROR_SEM_TIMEOUT, ERROR_NOT_READY] {
            assert_eq!(attempts(code, true, false), (2, Ok(())));
            assert_eq!(attempts(code, false, false), (2, Err(code)));
            assert_eq!(attempts(code, true, true), (1, Err(code)));
            // After the second failure the place is lost.
            let error = io::Error::from_raw_os_error(code as i32);
            assert!(LostPlace::find(Path::new(r"\\serwer\dane\Rok"), &error, |_| true).unwrap().root_lost);
        }
        for code in [ERROR_BAD_NETPATH, ERROR_BAD_NET_NAME, ERROR_PATH_NOT_FOUND, ERROR_ACCESS_DENIED] {
            assert_eq!(attempts(code, true, false), (1, Err(code)));
        }
    }

    #[test]
    fn the_other_panel_leaves_a_deleted_folder_and_an_archive_in_it() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let dir = tempfile::tempdir().unwrap();
        let (album, other) = (dir.path().join("Album"), dir.path().join("Inny"));
        fs::create_dir(&other).unwrap();
        unsafe {
            let parent = CreateWindowExW(0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 800, 600,
                null_mut(), null_mut(), GetModuleHandleW(null()), null());
            app.hwnd = parent;
            app.create_controls().unwrap();
            let load = |app: &mut AppState| {
                let start = Instant::now();
                // The active panel speaks and clears the result when it finishes after the other one.
                let mut results = Vec::new();
                while app.panels.iter().any(|panel| panel.loading) {
                    assert!(start.elapsed() < Duration::from_secs(20));
                    app.process_panel_load_messages();
                    results.extend(app.result_speech.as_ref().map(|(text, _)| text.clone()));
                    thread::sleep(Duration::from_millis(1));
                }
                results
            };
            app.active_panel = 0;
            app.panels[0].location = PanelLocation::Filesystem(dir.path().to_path_buf());
            for (shown, said) in [
                (PanelLocation::Filesystem(album.join("CD1")), "Drugi panel: Folder CD1 jest niedostępny. Pokazuję folder"),
                (PanelLocation::Archive(ArchiveLocation::root(album.join("a.zip"))),
                    "Drugi panel: Archiwum a.zip jest niedostępne. Pokazuję folder"),
            ] {
                fs::create_dir_all(album.join("CD1")).unwrap();
                fs::write(album.join("CD1").join("1.txt"), b"").unwrap();
                app.panels[1].history = Default::default();
                app.panels[1].location = shown;
                app.start_panel_load(0, None);
                if matches!(app.panels[1].location, PanelLocation::Filesystem(_)) {
                    app.start_panel_load(1, None);
                }
                load(&mut app);
                fs::remove_dir_all(&album).unwrap();
                app.refresh_after_deletion(0, &HashSet::from([album.clone()])).unwrap();
                let results = load(&mut app);
                assert_eq!(app.panels[1].location, PanelLocation::Filesystem(dir.path().to_path_buf()));
                assert!(results.iter().any(|text| text.contains(said)), "{results:?}");
                assert_eq!(app.active_panel, 0);
            }
            // The same after a move to a server, where no local path replaces the old one.
            fs::create_dir_all(album.join("CD1")).unwrap();
            app.panels[1].location = PanelLocation::Filesystem(album.join("CD1"));
            app.start_panel_load(1, None);
            load(&mut app);
            fs::remove_dir_all(&album).unwrap();
            app.refresh_panels_left_behind(&HashSet::from([album.clone()]), [true, false]);
            assert!(!app.panels[0].loading && app.panels[1].loading);
            load(&mut app);
            assert_eq!(app.panels[1].location, PanelLocation::Filesystem(dir.path().to_path_buf()));
            // A folder elsewhere stays as it was.
            app.panels[1].location = PanelLocation::Filesystem(other.clone());
            app.start_panel_load(1, None);
            load(&mut app);
            app.refresh_after_deletion(0, &HashSet::from([album.clone()])).unwrap();
            assert!(!app.panels[1].loading);
            load(&mut app);
            assert_eq!(app.panels[1].location, PanelLocation::Filesystem(other));
            DestroyWindow(parent);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn a_failed_folder_is_reported_once_and_replaced_by_a_working_place() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let dir = tempfile::tempdir().unwrap();
        let drives = unsafe { windows_sys::Win32::Storage::FileSystem::GetLogicalDrives() };
        let free = (b'A'..=b'Z').rev().find(|letter| drives & (1 << (letter - b'A')) == 0).unwrap() as char;
        unsafe {
            let parent = CreateWindowExW(0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 800, 600,
                null_mut(), null_mut(), GetModuleHandleW(null()), null());
            assert!(!parent.is_null());
            app.hwnd = parent;
            app.create_controls().unwrap();
            let open = |app: &mut AppState, path: &Path| {
                app.panels[0].location = PanelLocation::Filesystem(path.to_path_buf());
                app.status_line.clear();
                app.start_panel_load(0, None);
                let start = Instant::now();
                let mut reports = Vec::new();
                while app.panels[0].loading {
                    assert!(start.elapsed() < Duration::from_secs(20));
                    app.process_panel_load_messages();
                    if app.status_line.contains("niedostępny") && reports.last() != Some(&app.status_line) {
                        reports.push(app.status_line.clone());
                    }
                    thread::sleep(Duration::from_millis(1));
                }
                reports
            };
            // The folder disappears with the panel in it.
            let shown = dir.path().join("Rok").join("Lato");
            fs::create_dir_all(&shown).unwrap();
            assert!(open(&mut app, &shown).is_empty());
            fs::remove_dir_all(dir.path().join("Rok")).unwrap();
            assert_eq!(open(&mut app, &shown),
                [format!("Folder Lato jest niedostępny. Pokazuję folder {}", display_name(dir.path()))]);
            assert_eq!(app.panels[0].location, PanelLocation::Filesystem(dir.path().to_path_buf()));

            // A jump to a missing drive leaves the panel where it was.
            let missing = PathBuf::from(format!(r"{free}:\Zdjęcia"));
            assert_eq!(open(&mut app, &missing), [format!("Dysk {free} jest niedostępny")]);
            assert_eq!(app.panels[0].location, PanelLocation::Filesystem(dir.path().to_path_buf()));

            // Without another place it shows the drives.
            app.panels[0].history = Default::default();
            assert_eq!(open(&mut app, &missing), [format!("Dysk {free} jest niedostępny. Pokazuję dyski")]);
            assert_eq!(app.panels[0].location, PanelLocation::Drives);
            DestroyWindow(parent);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }
}
