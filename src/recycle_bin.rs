use std::collections::{HashMap, HashSet};
use std::ffi::{OsStr, OsString};
use std::io;
use std::os::windows::ffi::{OsStrExt, OsStringExt};
use std::path::{Component, Path, PathBuf, Prefix};
use std::sync::atomic::{AtomicBool, Ordering};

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
            "Plik lub folder jest używany przez inną aplikację."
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
    if targets.is_empty() {
        return false;
    }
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
        let mut info = SHQUERYRBINFO {
            cbSize: size_of::<SHQUERYRBINFO>() as u32,
            ..Default::default()
        };
        if unsafe { SHQueryRecycleBinW(PCWSTR(root.as_ptr()), &mut info) }.is_err() {
            return false;
        }
    }
    true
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

    fn move_to_bin(&self, path: &Path) -> io::Result<IShellItem> {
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
