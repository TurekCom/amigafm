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

impl LostPlace {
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
    /// Says once what is unavailable and shows a place that works.
    pub(super) unsafe fn leave_lost_place(&mut self, index: usize, lost: LostPlace, favorite: Option<String>) {
        let mut message = lost.message(favorite.as_deref());
        let panel = &mut self.panels[index];
        panel.loading = false;
        if let Some(previous) = panel.history.current().filter(|visit| lost.keeps(visit.location())) {
            if self.active_panel == index {
                self.request_visit(index, previous);
            } else {
                self.panels[index].location = previous.location().clone();
                self.start_panel_load(index, None);
            }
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
