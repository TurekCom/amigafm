use std::collections::{HashMap, HashSet};
use std::ffi::{OsStr, OsString};
use std::io;
use std::os::windows::ffi::{OsStrExt, OsStringExt};
use std::path::{Component, Path, PathBuf, Prefix};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Mutex, PoisonError};
use std::time::{Duration, Instant};

use windows::Win32::Foundation::{
    E_ACCESSDENIED, ERROR_ALREADY_EXISTS, ERROR_CLOUD_FILE_PROVIDER_NOT_RUNNING, ERROR_FILE_EXISTS,
    ERROR_FILE_NOT_FOUND, ERROR_LOCK_VIOLATION, ERROR_PATH_NOT_FOUND, ERROR_SHARING_VIOLATION,
};
use windows::Win32::System::Com::{CoTaskMemFree, IBindCtx};
use windows::Win32::UI::Shell::{
    BHID_EnumItems, BHID_Transfer, COPYENGINE_E_ACCESS_DENIED_SRC,
    COPYENGINE_E_ACCESSDENIED_READONLY, COPYENGINE_E_INTERNET_ITEM_STORAGE_PROVIDER_ERROR,
    COPYENGINE_E_PATH_NOT_FOUND_SRC, COPYENGINE_E_SHARING_VIOLATION_SRC, FOLDERID_RecycleBinFolder,
    IEnumShellItems, IShellItem, ITransferSource, KF_FLAG_DEFAULT, SHCreateItemFromParsingName,
    SHGetKnownFolderItem, SHQUERYRBINFO, SHQueryRecycleBinW, SIGDN_FILESYSPATH,
    TSF_DELETE_RECYCLE_IF_POSSIBLE, TSF_FAIL_EXIST,
};
use windows::core::{HRESULT, PCWSTR};
use windows_sys::Win32::Storage::FileSystem::{GetDriveTypeW, GetVolumePathNameW};

use super::transfer_io::LocalPathState;
use super::{ComApartment, path_wide};

const DRIVE_REMOVABLE: u32 = 2;
const DRIVE_FIXED: u32 = 3;

fn recycle_error(error: windows::core::Error) -> io::Error {
    const SHARING_VIOLATION: HRESULT = HRESULT::from_win32(ERROR_SHARING_VIOLATION.0);
    const LOCK_VIOLATION: HRESULT = HRESULT::from_win32(ERROR_LOCK_VIOLATION.0);
    const FILE_NOT_FOUND: HRESULT = HRESULT::from_win32(ERROR_FILE_NOT_FOUND.0);
    const PATH_NOT_FOUND: HRESULT = HRESULT::from_win32(ERROR_PATH_NOT_FOUND.0);
    const CLOUD_PROVIDER_STOPPED: HRESULT =
        HRESULT::from_win32(ERROR_CLOUD_FILE_PROVIDER_NOT_RUNNING.0);

    let message = match error.code() {
        COPYENGINE_E_SHARING_VIOLATION_SRC | SHARING_VIOLATION | LOCK_VIOLATION => {
            return io::Error::new(
                io::ErrorKind::WouldBlock,
                "Plik lub folder jest używany przez inną aplikację.",
            );
        }
        COPYENGINE_E_ACCESS_DENIED_SRC | COPYENGINE_E_ACCESSDENIED_READONLY | E_ACCESSDENIED => {
            "Brak dostępu do pliku lub folderu."
        }
        COPYENGINE_E_PATH_NOT_FOUND_SRC | FILE_NOT_FOUND | PATH_NOT_FOUND => {
            "Plik lub folder jest niedostępny pod wskazaną ścieżką."
        }
        CLOUD_PROVIDER_STOPPED => "Usługa synchronizacji pliku jest niedostępna.",
        COPYENGINE_E_INTERNET_ITEM_STORAGE_PROVIDER_ERROR => {
            "Dostawca pliku zgłosił błąd podczas przenoszenia do Kosza."
        }
        _ => "Windows odrzucił operację przeniesienia do Kosza.",
    };
    io::Error::other(message)
}

fn local_parent(path: &Path) -> Option<&Path> {
    if !path.is_absolute()
        || matches!(path.components().next(), Some(Component::Prefix(prefix)) if matches!(prefix.kind(), Prefix::UNC(..) | Prefix::VerbatimUNC(..) | Prefix::DeviceNS(_)))
    {
        return None;
    }
    path.parent()
        .filter(|parent| !parent.as_os_str().is_empty())
}

pub(super) fn available(targets: &[PathBuf]) -> bool {
    volumes_available(targets, has_bin)
}

// Windows counts everything in the bin to answer, so menus and shortcuts reuse
// a recent answer. Deleting itself always asks again.
pub(super) fn available_recently<'a>(targets: impl IntoIterator<Item = &'a PathBuf>) -> bool {
    static KNOWN: Mutex<Vec<(Vec<u16>, Instant)>> = Mutex::new(Vec::new());
    volumes_available(targets, |root| {
        let mut known = KNOWN.lock().unwrap_or_else(PoisonError::into_inner);
        known.retain(|(_, asked)| asked.elapsed() < Duration::from_secs(60));
        if known.iter().any(|(volume, _)| volume == root) {
            return true;
        }
        let available = has_bin(root);
        if available {
            known.push((root.to_vec(), Instant::now()));
        }
        available
    })
}

// The volume path ends with a zero.
fn has_bin(root: &[u16]) -> bool {
    let mut info = SHQUERYRBINFO {
        cbSize: size_of::<SHQUERYRBINFO>() as u32,
        ..Default::default()
    };
    unsafe { SHQueryRecycleBinW(PCWSTR(root.as_ptr()), &mut info) }.is_ok()
}

fn volumes_available<'a>(
    targets: impl IntoIterator<Item = &'a PathBuf>,
    mut has_bin: impl FnMut(&[u16]) -> bool,
) -> bool {
    let mut parents = HashSet::new();
    let mut volumes = HashSet::new();
    let mut root = vec![0u16; 32_768];
    for path in targets {
        let Some(parent) = local_parent(path) else {
            return false;
        };
        if !parents.insert(parent) {
            continue;
        }
        let parent = path_wide(parent);
        if unsafe { GetVolumePathNameW(parent.as_ptr(), root.as_mut_ptr(), root.len() as u32) } == 0
        {
            return false;
        }
        let Some(end) = root
            .iter()
            .position(|&value| value == 0)
            .filter(|&index| index > 0)
        else {
            return false;
        };
        if !volumes.insert(OsString::from_wide(&root[..end])) {
            continue;
        }
        if !matches!(
            unsafe { GetDriveTypeW(root.as_ptr()) },
            DRIVE_FIXED | DRIVE_REMOVABLE
        ) {
            return false;
        }
        if !has_bin(&root[..=end]) {
            return false;
        }
    }
    !volumes.is_empty()
}

pub(super) struct RecycleBin {
    folder: IShellItem,
    _apartment: ComApartment,
}

impl RecycleBin {
    pub(super) fn open() -> io::Result<Self> {
        let apartment = unsafe { ComApartment::new()? };
        let folder =
            unsafe { SHGetKnownFolderItem(&FOLDERID_RecycleBinFolder, KF_FLAG_DEFAULT, None) }
                .map_err(recycle_error)?;
        Ok(Self {
            folder,
            _apartment: apartment,
        })
    }

    pub(super) fn recycle(&self, path: &Path) -> io::Result<()> {
        self.move_to_bin(path).map(drop)
    }

    pub(super) fn recycle_with_path(&self, path: &Path) -> io::Result<Option<PathBuf>> {
        self.move_to_bin(path).map(|item| shell_path(&item).ok())
    }

    // The preview stops asynchronously. Only retry a sharing violation, on the
    // progress worker, for the same object and parent. A permanent deletion is
    // never an alternative to RecycleItem.
    pub(super) fn recycle_selected(
        &self,
        path: &Path,
        origin: Option<&super::file_undo::Origin>,
        cancel: &AtomicBool,
    ) -> io::Result<Option<PathBuf>> {
        let deadline = std::time::Instant::now() + std::time::Duration::from_secs(2);
        let mut delay = 40;
        loop {
            if cancel.load(Ordering::Acquire) {
                return Err(io::ErrorKind::Interrupted.into());
            }
            let result = self.recycle_with_path(path);
            if !matches!(&result, Err(error) if error.kind() == io::ErrorKind::WouldBlock) {
                return result;
            }
            let remaining = deadline.saturating_duration_since(std::time::Instant::now());
            let Some(origin) = origin.filter(|_| !remaining.is_zero()) else {
                return result;
            };
            std::thread::sleep(std::time::Duration::from_millis(delay).min(remaining));
            delay = (delay * 2).min(160);
            if !origin.unchanged_for_recycle(path) {
                return Err(io::Error::other("Plik lub folder zmienił się podczas oczekiwania."));
            }
        }
    }

    fn move_to_bin(&self, path: &Path) -> io::Result<IShellItem> {
        let _released = super::panel_watch::release_below(path);
        let parent = local_parent(path)
            .ok_or_else(|| io::Error::other("Kosz Windows jest niedostępny dla tej ścieżki"))?;
        let parent = shell_item(parent)?;
        let item = shell_item(path)?;
        let transfer: ITransferSource =
            unsafe { parent.BindToHandler(None::<&IBindCtx>, &BHID_Transfer) }
                .map_err(recycle_error)?;
        // RecycleItem returns the new shell item in the bin. No delete operation is queued.
        unsafe {
            transfer.RecycleItem(&item, &self.folder, TSF_DELETE_RECYCLE_IF_POSSIBLE.0 as u32)
        }
        .map_err(recycle_error)
    }
}

pub(super) struct Recovery {
    items: HashMap<PathBuf, IShellItem>,
    transfer: ITransferSource,
    _bin: RecycleBin,
}

impl Recovery {
    pub(super) fn open(mut pending: HashSet<&Path>, cancel: &AtomicBool) -> io::Result<Self> {
        let bin = RecycleBin::open()?;
        let open_error = |_| io::Error::other("Nie udało się odczytać pozycji z Kosza Windows");
        let transfer = unsafe { bin.folder.BindToHandler(None::<&IBindCtx>, &BHID_Transfer) }
            .map_err(open_error)?;
        let entries: IEnumShellItems =
            unsafe { bin.folder.BindToHandler(None::<&IBindCtx>, &BHID_EnumItems) }
                .map_err(open_error)?;
        let mut items = HashMap::new();
        while !pending.is_empty() {
            if cancel.load(Ordering::Acquire) {
                return Err(io::ErrorKind::Interrupted.into());
            }
            let mut item = [None];
            let mut fetched = 0;
            unsafe { entries.Next(&mut item, Some(&mut fetched)) }.map_err(open_error)?;
            let Some(item) = item[0].take() else {
                return Err(io::Error::new(
                    io::ErrorKind::NotFound,
                    "Pozycji nie ma już w Koszu Windows",
                ));
            };
            if let Ok(path) = shell_path(&item)
                && pending.remove(path.as_path())
            {
                items.insert(path, item);
            }
        }
        Ok(Self {
            items,
            transfer,
            _bin: bin,
        })
    }

    pub(super) fn restore(
        &self,
        recycled: &Path,
        parent: &Path,
        name: &OsStr,
        expected_parent: &LocalPathState,
    ) -> io::Result<()> {
        let item = self.items.get(recycled).ok_or_else(|| {
            io::Error::new(
                io::ErrorKind::NotFound,
                "Pozycji nie ma już w Koszu Windows",
            )
        })?;
        let parent = dos_shell_path(parent);
        let target = shell_item(&parent)
            .map_err(|_| io::Error::other("Nie można otworzyć poprzedniego folderu w Windows"))?;
        if !LocalPathState::read(&shell_path(&target)?)?.same_object(expected_parent) {
            return Err(io::Error::other("Poprzedni folder został zastąpiony"));
        }
        let name_wide = name.encode_wide().chain([0]).collect::<Vec<_>>();
        unsafe {
            self.transfer.MoveItem(
                item,
                &target,
                PCWSTR(name_wide.as_ptr()),
                TSF_FAIL_EXIST.0 as u32,
            )
        }
        .map(drop)
        .map_err(|error| {
            if error.code() == HRESULT::from_win32(ERROR_ALREADY_EXISTS.0)
                || error.code() == HRESULT::from_win32(ERROR_FILE_EXISTS.0)
                || super::transfer_io::path_exists(&parent.join(name)).unwrap_or(false)
            {
                io::Error::new(
                    io::ErrorKind::AlreadyExists,
                    format!(
                        "Poprzednia nazwa „{}” jest już zajęta",
                        name.to_string_lossy()
                    ),
                )
            } else {
                io::Error::other("Windows nie pozwolił przywrócić pozycji z Kosza")
            }
        })
    }
}

fn shell_path(item: &IShellItem) -> io::Result<PathBuf> {
    let display = unsafe { item.GetDisplayName(SIGDN_FILESYSPATH) }
        .map_err(|_| io::Error::other("Windows nie podał ścieżki pozycji"))?;
    let path = PathBuf::from(unsafe { OsString::from_wide(display.as_wide()) });
    unsafe { CoTaskMemFree(Some(display.0.cast())) };
    Ok(path)
}

fn dos_shell_path(path: &Path) -> PathBuf {
    if matches!(path.components().next(), Some(Component::Prefix(prefix))
        if matches!(prefix.kind(), Prefix::VerbatimDisk(_)))
    {
        let wide = path.as_os_str().encode_wide().skip(4).collect::<Vec<_>>();
        PathBuf::from(OsString::from_wide(&wide))
    } else {
        path.to_path_buf()
    }
}

fn shell_item_name(path: &Path) -> Vec<u16> {
    let mut name = path_wide(path);
    // Shell parsing differs from filesystem I/O for mixed DOS separators.
    if matches!(path.components().next(), Some(Component::Prefix(prefix))
        if matches!(prefix.kind(), Prefix::Disk(_)))
    {
        for unit in &mut name {
            if *unit == u16::from(b'/') {
                *unit = u16::from(b'\\');
            }
        }
    }
    name
}

fn shell_item(path: &Path) -> io::Result<IShellItem> {
    let name = shell_item_name(path);
    unsafe { SHCreateItemFromParsingName(PCWSTR(name.as_ptr()), None::<&IBindCtx>) }
        .map_err(recycle_error)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn recycle_preview_only_stops_the_selected_local_file_or_its_folder() {
        use crate::{MediaPreviewController, PreviewSignature};
        let mut controller = MediaPreviewController::start(std::ptr::null_mut());
        let local = PathBuf::from(r"D:\Próba\Dźwięk\Plik.wav");
        controller.current_signature = Some(PreviewSignature::Local(local.clone()));
        controller.active = true;
        controller.enabled = true;
        let canceled = std::sync::Arc::new(AtomicBool::new(false));
        controller.current_cancel = Some(canceled.clone());
        controller.stop_for_recycle(&[r"D:\Próba\Dźw".into(), r"D:\Próba\Inny.wav".into()]);
        assert!(controller.active && controller.enabled && !canceled.load(Ordering::Acquire));
        assert!(controller.uses_recycle_target(&[r"d:/próba/DŹWIĘK".into()]));
        controller.stop_for_recycle(&[r"D:\Inny.wav".into(), local.clone()]);
        assert!(!controller.active && !controller.enabled && canceled.load(Ordering::Acquire));
        controller.current_signature = Some(PreviewSignature::Remote("serwer".into(), local.clone()));
        assert!(!controller.uses_recycle_target(std::slice::from_ref(&local)));
        controller.current_signature = Some(PreviewSignature::Archive("archiwum.zip".into(), local.clone()));
        assert!(!controller.uses_recycle_target(&[local]));
        controller.shutdown();
    }

    #[test]
    fn recycle_does_not_retry_replacements_or_denied_access() {
        use crate::{file_undo::Origin, ItemCounts};
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join("próba.wav");
        std::fs::write(&path, b"sample").unwrap();
        let before = Origin::capture(&path, ItemCounts::default()).unwrap();
        assert!(before.unchanged_for_recycle(&path));
        std::fs::rename(&path, folder.path().join("oryginał.wav")).unwrap();
        std::fs::write(&path, b"sample").unwrap();
        assert!(!before.unchanged_for_recycle(&path));
        assert_eq!(recycle_error(windows::core::Error::from_hresult(COPYENGINE_E_SHARING_VIOLATION_SRC)).kind(),
            io::ErrorKind::WouldBlock);
        assert_ne!(recycle_error(windows::core::Error::from_hresult(E_ACCESSDENIED)).kind(),
            io::ErrorKind::WouldBlock);
    }

    #[test]
    #[ignore = "Uses a temporary silent WAV, installed BASS and the Windows Recycle Bin"]
    fn recycle_paused_preview_and_previous_track_with_restore() {
        use crate::{file_undo::Origin, media_window::{PlaybackStatus, Transport},
            ItemCounts, MediaPreviewCommand, MediaPreviewController, MediaPreviewSource};
        use std::{fs, os::windows::fs::OpenOptionsExt, thread, time::{Duration, Instant}};
        let base = std::env::temp_dir();
        assert!(base.ends_with("test-tmp"), "Set TEMP to a private test-tmp directory");
        let folder = tempfile::Builder::new().prefix("af-recycle-").tempdir_in(&base).unwrap();
        let parent = folder.path();
        let parent_state = LocalPathState::read(parent).unwrap();
        let paths = ["A.wav", "B.wav", "C.wav"].map(|p| parent.join(p));
        // Ten seconds of 16-bit PCM zeros, mono, 8 kHz.
        let mut wav = b"RIFF".to_vec();
        wav.extend(160036u32.to_le_bytes());
        wav.extend(b"WAVEfmt ");
        wav.extend(16u32.to_le_bytes());
        wav.extend([1, 0, 1, 0]);
        wav.extend(8000u32.to_le_bytes());
        wav.extend(16000u32.to_le_bytes());
        wav.extend([2, 0, 16, 0]);
        wav.extend(b"data");
        wav.extend(160000u32.to_le_bytes());
        wav.resize(160044, 0);
        for path in &paths { fs::write(path, &wav).unwrap(); }
        let cancel = AtomicBool::new(false);
        let bin = RecycleBin::open().unwrap();
        let round_trip = |path: &Path| {
            let origin = Origin::capture(path, ItemCounts::default()).unwrap();
            let moved = bin.recycle_selected(path, Some(&origin), &cancel).unwrap().unwrap();
            assert!(!path.exists());
            let recovery = Recovery::open(HashSet::from([moved.as_path()]), &cancel).unwrap();
            recovery.restore(&moved, parent, path.file_name().unwrap(), &parent_state).unwrap();
            assert_eq!(fs::read(path).unwrap(), wav);
        };
        let mut preview = MediaPreviewController::start(std::ptr::null_mut());
        let start = |p: &mut MediaPreviewController, path: &Path, pause: bool| {
            let id = p.play(MediaPreviewSource::Local {
                path: path.to_owned(), name: "Próba ciszy".to_string(),
            });
            let wait = |status| {
                let start = Instant::now();
                while p.current_feedback.as_ref().unwrap().lock().unwrap().status != status {
                    assert!(start.elapsed() < Duration::from_secs(5));
                    thread::sleep(Duration::from_millis(10));
                }
            };
            wait(PlaybackStatus::Playing);
            if pause {
                p.sender.send(MediaPreviewCommand::Transport {
                    id, transport: Transport::PauseOrResume,
                }).unwrap();
                wait(PlaybackStatus::Paused);
            }
        };
        let locked = |path: &Path| fs::OpenOptions::new().access_mode(0x10000).share_mode(7)
            .open(path).err().and_then(|e| e.raw_os_error()) == Some(32);
        start(&mut preview, &paths[0], true);
        preview.follow_selection = false;
        println!("BASS paused, delete sharing denied: {}", locked(&paths[0]));
        preview.stop_for_recycle(&paths[1..]);
        assert!(preview.active);
        preview.stop_for_recycle(&paths[..2]);
        assert!(!preview.active);
        round_trip(&paths[0]);
        start(&mut preview, &paths[1], false);
        println!("BASS playing, delete sharing denied: {}", locked(&paths[1]));
        start(&mut preview, &paths[2], false);
        preview.stop_for_recycle(&paths[..2]);
        assert!(preview.active);
        round_trip(&paths[1]);
        preview.stop_for_recycle(&paths);
        round_trip(&paths[2]);
        preview.shutdown();
        let hold = fs::OpenOptions::new().read(true).share_mode(1).open(&paths[0]).unwrap();
        assert_eq!(bin.recycle_with_path(&paths[0]).unwrap_err().kind(), io::ErrorKind::WouldBlock);
        let worker = thread::spawn(move || {
            thread::sleep(Duration::from_millis(340));
            drop(hold);
        });
        round_trip(&paths[0]);
        worker.join().unwrap();
        for path in &paths { assert_eq!(fs::read(path).unwrap(), wav); }
        assert_eq!(bin.recycle_selected(&paths[0], None, &AtomicBool::new(true)).unwrap_err().kind(),
            io::ErrorKind::Interrupted);
        assert_eq!(fs::read(&paths[0]).unwrap(), wav);
    }

    #[test]
    fn shell_receives_native_separators_for_mixed_search_paths() {
        assert_eq!(
            shell_item_name(Path::new(r"C:/Moje dane/Wyniki\plik.txt")),
            path_wide(Path::new(r"C:\Moje dane\Wyniki\plik.txt")),
        );
        let verbatim = Path::new(r"\\?\C:\Dane\plik.txt");
        assert_eq!(shell_item_name(verbatim), path_wide(verbatim));
    }

    #[test]
    fn recycle_errors_report_the_reason_in_user_facing_language() {
        for (code, expected) in [
            (
                COPYENGINE_E_SHARING_VIOLATION_SRC,
                "Plik lub folder jest używany przez inną aplikację.",
            ),
            (
                HRESULT::from_win32(ERROR_SHARING_VIOLATION.0),
                "Plik lub folder jest używany przez inną aplikację.",
            ),
            (E_ACCESSDENIED, "Brak dostępu do pliku lub folderu."),
            (
                COPYENGINE_E_PATH_NOT_FOUND_SRC,
                "Plik lub folder jest niedostępny pod wskazaną ścieżką.",
            ),
            (
                HRESULT::from_win32(ERROR_CLOUD_FILE_PROVIDER_NOT_RUNNING.0),
                "Usługa synchronizacji pliku jest niedostępna.",
            ),
            (
                COPYENGINE_E_INTERNET_ITEM_STORAGE_PROVIDER_ERROR,
                "Dostawca pliku zgłosił błąd podczas przenoszenia do Kosza.",
            ),
            (
                windows::Win32::Foundation::E_FAIL,
                "Windows odrzucił operację przeniesienia do Kosza.",
            ),
        ] {
            assert_eq!(
                recycle_error(windows::core::Error::from_hresult(code)).to_string(),
                expected
            );
        }
    }

    #[test]
    fn recycle_bin_requires_a_local_path_with_a_parent() {
        for path in [
            r"C:\",
            r"C:plik.txt",
            "plik.txt",
            r"\\server\share\plik.txt",
            r"\\?\UNC\server\share\plik.txt",
        ] {
            assert!(local_parent(Path::new(path)).is_none(), "{path}");
        }
        assert_eq!(
            local_parent(Path::new(r"C:\Dokumenty\Plik.txt")),
            Some(Path::new(r"C:\Dokumenty"))
        );
        assert_eq!(
            local_parent(Path::new(r"\\?\C:\Dokumenty\Plik.txt")),
            Some(Path::new(r"\\?\C:\Dokumenty"))
        );
        assert!(!available(&[PathBuf::from(r"\\server\share\plik.txt")]));
    }
}
