use super::*;
use windows_sys::Win32::{
    Storage::FileSystem::{GetDiskFreeSpaceExW, GetVolumeInformationW},
    System::Diagnostics::Debug::{GetThreadErrorMode, SEM_FAILCRITICALERRORS, SetThreadErrorMode},
    UI::WindowsAndMessaging::{LB_DELETESTRING, LB_GETTOPINDEX, LB_INSERTSTRING},
};

#[derive(Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
pub(super) struct Options {
    pub total: bool,
    pub used: bool,
    pub free: bool,
    pub filesystem: bool,
    pub percent: bool,
}

impl Default for Options {
    fn default() -> Self {
        Self { total: true, used: true, free: true, filesystem: true, percent: true }
    }
}

impl Options {
    fn needs_space(self) -> bool {
        self.total || self.used || self.free || self.percent
    }
}

#[derive(Clone)]
pub(super) struct Info {
    space: Option<Space>,
    filesystem: Option<String>,
}

#[derive(Clone, Copy)]
struct Space {
    total: u64,
    free: u64,
}

impl Info {
    fn read(path: &Path, options: Options) -> Self {
        let root = path_wide(path);
        let mut total = 0;
        let mut free = 0;
        let mut name = [0u16; 256];
        // This thread is dedicated to one volume. An empty reader must not open a system dialog.
        unsafe { SetThreadErrorMode(GetThreadErrorMode() | SEM_FAILCRITICALERRORS, null_mut()); }
        let space = (options.needs_space()
            && unsafe { GetDiskFreeSpaceExW(root.as_ptr(), &mut free, &mut total, null_mut()) } != 0
            && free <= total && total > 0)
            .then_some(Space { total, free });
        let filesystem = (options.filesystem && unsafe {
            GetVolumeInformationW(root.as_ptr(), null_mut(), 0, null_mut(), null_mut(),
                null_mut(), name.as_mut_ptr(), name.len() as u32)
        } != 0).then(|| {
            let end = name.iter().position(|&unit| unit == 0).unwrap_or(name.len());
            String::from_utf16_lossy(&name[..end])
        }).filter(|s| !s.is_empty());
        Self { space, filesystem }
    }
}

impl PanelEntry {
    pub(super) fn drive_details(&self, options: Options) -> Vec<String> {
        let Some(info) = &self.drive_info else { return Vec::new(); };
        let mut fields = Vec::new();
        if let Some(Space { total, free }) = info.space {
            let size = |bytes| format_bytes(bytes).replace('.', ",");
            if options.total {
                fields.push(format!("rozmiar {}", size(total)));
            }
            if options.used {
                fields.push(format!("zajęte {}", size(total - free)));
            }
            if options.free {
                fields.push(format!("wolne {}", size(free)));
            }
        }
        if options.filesystem && let Some(fs) = &info.filesystem {
            fields.push(format!("system plików {fs}"));
        }
        if options.percent && let Some(Space { total, free }) = info.space {
            let used = (total - free) as u128;
            let tenths = (used * 1000 + total as u128 / 2) / total as u128;
            let value = match tenths {
                0 if used > 0 => "poniżej 0,1".into(),
                1000 if free > 0 => "ponad 99,9".into(),
                n if n % 10 == 0 => (n / 10).to_string(),
                n => format!("{},{}", n / 10, n % 10),
            };
            fields.push(format!("zajętość {value}%"));
        }
        fields
    }
}

// Send quick responses with the list, but never wait for an offline share before showing it.
pub(super) fn load(
    mut rows: Vec<PanelEntry>,
    options: Options,
    canceled: &AtomicBool,
    mut send: impl FnMut(Vec<PanelEntry>, bool) -> bool,
) {
    if !options.needs_space() && !options.filesystem {
        send(rows, false);
        return;
    }
    let (tx, rx) = std::sync::mpsc::channel();
    for (index, row) in rows.iter().enumerate() {
        if canceled.load(Ordering::Relaxed) { return; }
        if row.kind != EntryKind::Drive { continue; }
        let Some(path) = row.path.clone() else { continue; };
        let tx = tx.clone();
        let _ = thread::Builder::new().spawn(move || {
            let info = Info::read(&path, options);
            let _ = tx.send((index, path, Box::new(info)));
        });
    }
    drop(tx);
    let deadline = Instant::now() + Duration::from_millis(150);
    while let Ok((index, _, info)) = rx.recv_timeout(deadline.saturating_duration_since(Instant::now())) {
        rows[index].drive_info = Some(info);
    }
    if !send(rows, false) { return; }
    for (_, path, info) in rx {
        if canceled.load(Ordering::Relaxed) { break; }
        if info.space.is_none() && info.filesystem.is_none() { continue; }
        let mut row = PanelEntry::drive(path);
        row.drive_info = Some(info);
        if !send(vec![row], true) { break; }
    }
}

impl AppState {
    pub(super) unsafe fn update_drive_details(&mut self, index: usize, updates: Vec<PanelEntry>) {
        let panel = &mut self.panels[index];
        let list = panel.list_hwnd;
        for update in updates {
            let Some(pos) = panel.entries.iter().position(|e| e.kind == EntryKind::Drive && e.path == update.path)
                else { continue; };
            panel.entries[pos].drive_info = update.drive_info;
            let Some(row) = panel.filter.row_index(pos, panel.entries.len()) else { continue; };
            let label = wide(&panel.entries[pos].visual_label(false, self.view_options, None));
            let top = SendMessageW(list, LB_GETTOPINDEX, 0, 0);
            let selected = SendMessageW(list, LB_GETCURSEL, 0, 0);
            SendMessageW(list, LB_DELETESTRING, row, 0);
            SendMessageW(list, LB_INSERTSTRING, row, label.as_ptr() as LPARAM);
            SendMessageW(list, LB_SETCURSEL, selected as usize, 0);
            SendMessageW(list, LB_SETTOPINDEX, top as usize, 0);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn both_labels_respect_independent_drive_options() {
        let mut drive = PanelEntry::drive(PathBuf::from("C:\\"));
        let mut view: ViewOptions = serde_json::from_str("{}").unwrap();
        assert_eq!(drive.accessible_label(false, view, None), "dysk C:\\");
        drive.drive_info = Some(Box::new(Info {
            space: Some(Space { total: 8 << 30, free: 3 << 30 }),
            filesystem: Some("NTFS".into()),
        }));
        let fields = ["rozmiar 8,0 GB", "zajęte 5,0 GB", "wolne 3,0 GB", "system plików NTFS", "zajętość 62,5%"];
        assert_eq!(drive.accessible_label(false, view, None), format!("dysk C:\\, {}", fields.join(", ")));
        assert_eq!(drive.visual_label(false, view, None), format!("[DYSK] C:\\ | {}", fields.join(" | ")));
        view.drives = Options { total: false, free: false, filesystem: false, used: false, percent: true };
        assert_eq!(drive.spoken_details(view), ["zajętość 62,5%"]);
        view.drives.percent = false;
        assert!(drive.visual_details(view).is_empty());
    }

    #[test]
    fn unavailable_capacity_and_extreme_values() {
        let mut drive = PanelEntry::drive(PathBuf::from("D:\\"));
        drive.drive_info = Some(Box::new(Info { space: None, filesystem: Some("exFAT".into()) }));
        assert_eq!(drive.drive_details(Options::default()), ["system plików exFAT"]);
        for (free, expected) in [(0, "100%"), (1, "ponad 99,9%"), (u64::MAX, "0%")] {
            drive.drive_info.as_mut().unwrap().space = Some(Space { total: u64::MAX, free });
            assert_eq!(drive.drive_details(Options::default()).last().unwrap(), &format!("zajętość {expected}"));
        }
    }

    #[test]
    fn windows_system_volume_has_space_and_filesystem() {
        let root = PathBuf::from(std::env::var_os("SystemDrive").unwrap()).join(r"\");
        let rows = read_drive_entries().into_iter().filter(|row| row.path.as_ref() == Some(&root)).collect();
        let mut result = None;
        load(rows, Options::default(), &AtomicBool::new(false), |entries, _| {
            let entry = entries.into_iter().next().unwrap();
            assert_eq!(entry.path.as_ref(), Some(&root));
            result = entry.drive_info;
            true
        });
        let info = result.unwrap();
        assert!(info.space.is_some());
        assert!(info.filesystem.is_some());
    }
}
