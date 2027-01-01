use std::collections::BTreeMap;
use std::ffi::OsString;
use std::os::windows::ffi::{OsStrExt, OsStringExt};
use std::os::windows::fs::MetadataExt;
use std::os::windows::io::FromRawHandle;
use std::path::{Component, Path, PathBuf, Prefix};
use std::ptr::{null, null_mut};
use std::sync::OnceLock;
use std::sync::atomic::Ordering;

use serde::{Deserialize, Serialize};
use windows_sys::Win32::Foundation::{ERROR_SUCCESS, LocalFree};
use windows_sys::Win32::Globalization::{CSTR_EQUAL, CompareStringOrdinal};
use windows_sys::Win32::Security::Authorization::ConvertSidToStringSidW;
use windows_sys::Win32::Security::{GetTokenInformation, TOKEN_QUERY, TOKEN_USER, TokenUser};
use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_HIDDEN, GetLogicalDrives};
use windows_sys::Win32::System::Registry::{
    HKEY, HKEY_CLASSES_ROOT, HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE, KEY_READ, RRF_RT_REG_EXPAND_SZ,
    RRF_RT_REG_SZ, RegCloseKey, RegEnumKeyExW, RegGetValueW, RegOpenKeyExW,
};
use windows_sys::Win32::System::Threading::{GetCurrentProcess, OpenProcessToken};

use super::command_picker::{self, Entry, Mode, Target};
use super::{
    AppState, fs, io, panel_navigation, run_read_only_worker, transfer_destinations::Destination,
    wide,
};

const DRIVEFS_PREFERENCES: &str = r"Software\Google\DriveFS";
const SYNC_ROOTS: &str = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\SyncRootManager";
const EXPLORER_NAMESPACES: [&str; 2] = [
    r"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Desktop\NameSpace",
    r"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\MyComputer\NameSpace",
];

#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub(super) enum Provider {
    OneDrive,
    GoogleDrive,
    ICloudDrive,
    Dropbox,
}

impl Provider {
    pub(super) const ALL: [Self; 4] = [
        Self::OneDrive,
        Self::GoogleDrive,
        Self::ICloudDrive,
        Self::Dropbox,
    ];

    pub(super) const fn name(self) -> &'static str {
        match self {
            Self::OneDrive => "OneDrive",
            Self::GoogleDrive => "Google Drive",
            Self::ICloudDrive => "iCloud Drive",
            Self::Dropbox => "Dropbox",
        }
    }

    pub(super) fn description(self) -> &'static str {
        match self {
            Self::OneDrive => {
                "Otwórz folder OneDrive w aktywnym panelu lub wybierz jego lokalizację z listy"
            }
            Self::GoogleDrive => {
                "Otwórz folder Google Drive w aktywnym panelu lub wybierz jego lokalizację z listy"
            }
            Self::ICloudDrive => {
                "Otwórz folder iCloud Drive w aktywnym panelu lub wybierz jego lokalizację z listy"
            }
            Self::Dropbox => {
                "Otwórz folder Dropbox w aktywnym panelu lub wybierz jego lokalizację z listy"
            }
        }
    }

    pub(super) const fn copy_name(self) -> &'static str {
        match self {
            Self::OneDrive => "Kopiuj do OneDrive",
            Self::GoogleDrive => "Kopiuj do Google Drive",
            Self::ICloudDrive => "Kopiuj do iCloud Drive",
            Self::Dropbox => "Kopiuj do Dropbox",
        }
    }

    pub(super) const fn copy_description(self) -> &'static str {
        match self {
            Self::OneDrive => "Wybierz folder OneDrive i skopiuj wskazane pliki lub foldery",
            Self::GoogleDrive => "Wybierz folder Google Drive i skopiuj wskazane pliki lub foldery",
            Self::ICloudDrive => "Wybierz folder iCloud Drive i skopiuj wskazane pliki lub foldery",
            Self::Dropbox => "Wybierz folder Dropbox i skopiuj wskazane pliki lub foldery",
        }
    }

    pub(super) const fn move_name(self) -> &'static str {
        match self {
            Self::OneDrive => "Przenieś do OneDrive",
            Self::GoogleDrive => "Przenieś do Google Drive",
            Self::ICloudDrive => "Przenieś do iCloud Drive",
            Self::Dropbox => "Przenieś do Dropbox",
        }
    }

    pub(super) const fn windows_selection_required(self) -> &'static str {
        match self {
            Self::OneDrive => "Wskaż pozycje w OneDrive",
            Self::GoogleDrive => "Wskaż pozycje w Google Drive",
            Self::ICloudDrive => "Wskaż pozycje w iCloud Drive",
            Self::Dropbox => "Wskaż pozycje w Dropbox",
        }
    }

    fn identify(id: &str) -> Option<Self> {
        match id.to_ascii_lowercase().as_str() {
            "onedrive" => Some(Self::OneDrive),
            "googledrive" | "google drive" | "googledrivefs" | "google drive file stream" => {
                Some(Self::GoogleDrive)
            }
            "iclouddrive" | "icloud drive" => Some(Self::ICloudDrive),
            "dropbox" => Some(Self::Dropbox),
            _ => None,
        }
    }
}

pub(super) type AssignedFolders = BTreeMap<Provider, PathBuf>;

#[derive(Clone)]
struct Folder {
    path: PathBuf,
    caption: String,
    registered: bool,
}

pub(super) struct CopyFolder {
    pub(super) path: PathBuf,
    root: PathBuf,
    resolved_root: PathBuf,
}

impl CopyFolder {
    fn new(root: PathBuf) -> io::Result<Self> {
        let resolved_root = fs::canonicalize(&root)?;
        Ok(Self {
            path: root.clone(),
            root,
            resolved_root,
        })
    }

    pub(super) fn resolve(&self) -> io::Result<PathBuf> {
        if !same_path(&fs::canonicalize(&self.root)?, &self.resolved_root) {
            return Err(io::Error::other(
                "Lokalizacja folderu chmury zmieniła się. Wybierz cel ponownie.",
            ));
        }
        let resolved = fs::canonicalize(&self.path)?;
        if !resolved
            .ancestors()
            .any(|ancestor| same_path(ancestor, &self.resolved_root))
        {
            return Err(io::Error::other(
                "Ten folder prowadzi poza wybraną lokalizację chmury.",
            ));
        }
        if !fs::metadata(&resolved)?.is_dir() {
            return Err(io::Error::other("Wybrany cel nie jest folderem."));
        }
        Ok(resolved)
    }
}

#[derive(Default)]
pub(super) struct Snapshot(BTreeMap<Provider, Vec<Folder>>);

impl Snapshot {
    #[cfg(test)]
    pub(super) fn registered_fixture(provider: Provider, path: PathBuf) -> Self {
        let mut snapshot = Self::default();
        snapshot.add(provider, path, provider.name(), true, u32::MAX);
        snapshot
    }

    #[cfg(test)]
    pub(super) fn register_test_root(&mut self, provider: Provider, path: PathBuf) {
        self.add(provider, path, provider.name(), true, u32::MAX);
    }

    pub(super) fn discover(assigned: &AssignedFolders) -> Self {
        let drives = unsafe { GetLogicalDrives() };
        let mut snapshot = Self::default();
        for (&provider, path) in assigned {
            snapshot.add(provider, path.clone(), "Folder wskazany w Amidze", false, drives);
        }

        if let Some(sid) = current_user_sid() {
            for registration in registry_subkeys(HKEY_LOCAL_MACHINE, SYNC_ROOTS) {
                let Some((id, _)) = registration.split_once('!') else {
                    continue;
                };
                let Some(provider) = Provider::identify(id) else {
                    continue;
                };
                let key = format!(r"{SYNC_ROOTS}\{registration}");
                if let Some(path) =
                    registry_text(HKEY_LOCAL_MACHINE, &format!(r"{key}\UserSyncRoots"), sid)
                {
                    let name = registry_text(HKEY_LOCAL_MACHINE, &key, "DisplayNameResource");
                    let caption = registered_caption(
                        provider,
                        name.as_deref().and_then(std::ffi::OsStr::to_str),
                    );
                    snapshot.add(provider, path.into(), caption, true, drives);
                }
            }
        }

        // Drive for desktop can mount streaming volumes without registering a SyncRoot.
        if let Some(preferences) = registry_text(HKEY_CURRENT_USER, DRIVEFS_PREFERENCES, "PerAccountPreferences")
            && let Some(preferences) = preferences.to_str()
        {
            for path in google_mounts(preferences) {
                snapshot.add(Provider::GoogleDrive, path, "Google Drive", true, drives);
            }
        }

        // Legacy clients can publish a filesystem target in Explorer's namespace.
        for hive in [HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE] {
            for namespace in EXPLORER_NAMESPACES {
                for id in registry_subkeys(hive, namespace) {
                    let key = format!(r"{namespace}\{id}");
                    let class = format!(r"CLSID\{id}");
                    let provider = [
                        registry_text(hive, &key, ""),
                        registry_text(HKEY_CLASSES_ROOT, &class, ""),
                    ]
                    .iter()
                    .flatten()
                    .find_map(|name| Provider::identify(name.to_str()?));
                    let Some(provider) = provider else { continue };
                    let target = format!(r"{class}\Instance\InitPropertyBag");
                    if let Some(path) =
                        registry_text(HKEY_CLASSES_ROOT, &target, "TargetFolderPath")
                    {
                        snapshot.add(provider, path.into(), provider.name(), true, drives);
                    }
                }
            }
        }

        for folders in snapshot.0.values_mut() {
            folders.sort_by_cached_key(|folder| super::name_order::name_key(&folder.path.to_string_lossy()));
        }
        snapshot
    }

    fn add(&mut self, provider: Provider, path: PathBuf, caption: &str, registered: bool, drives: u32) {
        if !drive_index(&path).is_some_and(|letter| drives & (1 << letter) != 0) {
            return;
        }
        let folders = self.0.entry(provider).or_default();
        if let Some(folder) = folders.iter_mut().find(|folder| same_path(&path, &folder.path)) {
            folder.registered |= registered;
        } else {
            folders.push(Folder {
                path,
                caption: caption.into(),
                registered,
            });
        }
    }

    pub(super) fn recent_roots(&self) -> Vec<PathBuf> {
        self.0.iter().flat_map(|(provider, folders)| {
            folders.iter().filter_map(move |folder| {
                let mount = folder.path.parent().is_none();
                if mount && (!folder.registered || *provider != Provider::GoogleDrive) {
                    return None;
                }
                Some(folder.path.clone())
            })
        }).collect()
    }

    fn folders(&self, provider: Provider) -> &[Folder] {
        self.0.get(&provider).map_or(&[], Vec::as_slice)
    }

    pub(super) fn available(&self, provider: Provider) -> bool {
        !self.folders(provider).is_empty()
    }

    // Distinguish two accounts of one provider and normalize Win32 path forms.
    // Prefer a registered root over a user shortcut to a subdirectory.
    pub(super) fn transfer_root(&self, path: &Path) -> Option<&Path> {
        for registered in [true, false] {
            for ancestor in path.ancestors() {
                if let Some(folder) = self.0.values().flatten().find(|f|
                    f.registered == registered && same_path(&f.path, ancestor)
                ) {
                    return Some(&folder.path);
                }
            }
        }
        None
    }

    fn registered_provider(&self, path: &Path) -> Option<Provider> {
        for ancestor in path.ancestors() {
            let mut candidates = self.0.iter().filter(|(_, folders)| {
                folders.iter().any(|folder| folder.registered && same_path(&folder.path, ancestor))
            });
            if let Some((&provider, _)) = candidates.next() {
                return candidates.next().is_none().then_some(provider);
            }
        }
        // A runtime mount can differ from DriveFS's preferred letter. Use the
        // Explorer registration only for context commands, never transfer targets.
        let letter = char::from(b'A' + drive_index(path)?);
        let key = format!(r"Software\Classes\Applications\Explorer.exe\Drives\{letter}\DefaultIcon");
        let icon = registry_text(HKEY_CURRENT_USER, &key, "")?;
        google_drive_icon(icon.to_str()?).then_some(Provider::GoogleDrive)
    }
}

fn google_drive_icon(icon: &str) -> bool {
    let path = icon.split(',').next().unwrap_or_default().trim().trim_matches('"');
    let path = Path::new(path);
    path.is_absolute()
        && path.file_name().is_some_and(|name| name.eq_ignore_ascii_case("GoogleDriveFS.exe"))
        && path.components().any(|part| part.as_os_str().eq_ignore_ascii_case("Drive File Stream"))
}

fn google_mounts(preferences: &str) -> Vec<PathBuf> {
    let Ok(data) = serde_json::from_str::<serde_json::Value>(preferences) else {
        return Vec::new();
    };
    data.get("per_account_preferences")
        .and_then(serde_json::Value::as_array)
        .into_iter()
        .flatten()
        .filter_map(|account| account.get("value")?.get("mount_point_path")?.as_str())
        .filter_map(|mount| {
            let mount = mount.trim();
            let bytes = mount.as_bytes();
            if let [letter] | [letter, b':'] = bytes
                && letter.is_ascii_alphabetic()
            {
                return Some(PathBuf::from(format!("{}:\\", char::from(letter.to_ascii_uppercase()))));
            }
            let path = PathBuf::from(mount);
            (path.is_absolute() && drive_index(&path).is_some()).then_some(path)
        })
        .collect()
}

fn registered_caption(provider: Provider, name: Option<&str>) -> &str {
    name.map(str::trim)
        .filter(|name| {
            !name.is_empty()
                && name.len() <= 200
                && !name.starts_with(['@', '{'])
                && !name
                    .chars()
                    .any(|ch| ch.is_control() || matches!(ch, '\\' | '/'))
        })
        .unwrap_or_else(|| provider.name())
}

fn drive_index(path: &Path) -> Option<u8> {
    if path.is_absolute()
        && let Some(Component::Prefix(prefix)) = path.components().next()
        && let Prefix::Disk(letter) | Prefix::VerbatimDisk(letter) = prefix.kind()
    {
        return Some(letter.to_ascii_uppercase() - b'A');
    }
    None
}

pub(super) fn same_path(left: &Path, right: &Path) -> bool {
    // Components also collapse interchangeable separators and trailing backslashes.
    fn comparison_text(path: &Path) -> Vec<u16> {
        let path: PathBuf = path.components().collect();
        let skip = if matches!(path.components().next(), Some(Component::Prefix(prefix)) if matches!(prefix.kind(), Prefix::VerbatimDisk(_)))
        {
            4
        } else {
            0
        };
        path.as_os_str().encode_wide().skip(skip).collect()
    }
    let left = comparison_text(left);
    let right = comparison_text(right);
    unsafe {
        CompareStringOrdinal(
            left.as_ptr(),
            left.len() as i32,
            right.as_ptr(),
            right.len() as i32,
            1,
        ) == CSTR_EQUAL
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn transfer_roots_keep_accounts_separate_and_ignore_nested_shortcuts() {
        let mut roots = Snapshot::registered_fixture(Provider::ICloudDrive,r"D:\Apple".into());
        roots.add(Provider::ICloudDrive, r"D:\Apple\muzyka".into(),"skrót",false,u32::MAX);
        roots.add(Provider::OneDrive, r"D:\Praca".into(),"praca",true,u32::MAX);
        roots.add(Provider::OneDrive, r"D:\Dom".into(),"dom",true,u32::MAX);
        let root = |p:&str| roots.transfer_root(Path::new(p));
        assert_eq!(root(r"\\?\D:\APPLE\Muzyka\x"),root(r"D:\Apple\y"));
        assert_ne!(root(r"D:\Dom\a"),root(r"D:\Praca\a"));
        assert!(root(r"D:\Apple2\a").is_none());
    }

    #[test]
    fn cloud_roots_preserve_distinct_accounts_and_ignore_unmounted_and_duplicate_paths() {
        let mut snapshot = Snapshot::default();
        let provider = Provider::OneDrive;
        let drives = 1 << (b'D' - b'A');
        for path in [
            r"D:\OneDrive – Żółkiew",
            r"\\?\d:\onedrive – żółkiew\",
            r"D:\OneDrive – Firma",
            r"C:\OneDrive",
            r"\\nas\cloud",
            r"D:relative",
        ] {
            snapshot.add(provider, PathBuf::from(path), provider.name(), true, drives);
        }
        let folders = snapshot.folders(provider);
        assert_eq!(folders.len(), 2);
        assert_eq!(folders[0].path, Path::new(r"D:\OneDrive – Żółkiew"));
        assert_eq!(folders[1].path, Path::new(r"D:\OneDrive – Firma"));
        assert!(!snapshot.available(Provider::ICloudDrive));
    }

    #[test]
    fn cloud_explorer_drive_registration_is_provider_specific() {
        assert!(google_drive_icon(r"C:\Program Files\Google\Drive File Stream\134.0\GoogleDriveFS.exe"));
        assert!(!google_drive_icon(r"C:\Other\GoogleDriveFS.exe"));
        assert!(!google_drive_icon(r"C:\Google\Drive File Stream\old-GoogleDriveFS.exe"));
    }

    #[test]
    #[ignore = "requires active Google Drive mounts specified by the tester"]
    fn cloud_live_google_menus() {
        let snapshot = Snapshot::discover(&AssignedFolders::default());
        for drive in std::env::var("AMIGA_TEST_DRIVES").unwrap().split(';') {
            assert_eq!(snapshot.registered_provider(Path::new(drive)), Some(Provider::GoogleDrive));
        }
    }

    #[test]
    fn google_drive_mounts_read_letters_or_absolute_folders() {
        let preferences = r#"{"per_account_preferences":[
            {"key":"A","value":{"mount_point_path":"g"}},
            {"key":"B","value":{"mount_point_path":"H:"}},
            {"key":"C","value":{"mount_point_path":"D:\\Dysk Google"}},
            {"key":"D","value":{"mount_point_path":"D:relative"}},
            {"key":"E","value":{}}
        ]}"#;
        assert_eq!(google_mounts(preferences), [PathBuf::from(r"G:\"), PathBuf::from(r"H:\"), PathBuf::from(r"D:\Dysk Google")]);
        assert!(google_mounts("uszkodzone").is_empty());
    }

    #[test]
    fn windows_cloud_commands_follow_the_registered_root_of_a_file() {
        let mut snapshot = Snapshot::default();
        let drives = 1 << (b'D' - b'A');
        let root = PathBuf::from(r"D:\Dysk");
        let nested = root.join("Zespół");
        let file = nested.join("Raport.txt");
        snapshot.add(Provider::Dropbox, root.clone(), "Dropbox", false, drives);
        assert_eq!(snapshot.registered_provider(&file), None);
        snapshot.add(Provider::Dropbox, root.clone(), "Dropbox", true, drives);
        assert_eq!(snapshot.registered_provider(&file), Some(Provider::Dropbox));
        snapshot.add(Provider::OneDrive, nested.clone(), "OneDrive", true, drives);
        assert_eq!(snapshot.registered_provider(&file), Some(Provider::OneDrive));
        assert_eq!(snapshot.registered_provider(Path::new(r"D:\Dyskowa kopia\Raport.txt")), None);
        snapshot.add(Provider::GoogleDrive, nested, "Google Drive", true, drives);
        assert_eq!(snapshot.registered_provider(&file), None);
    }

    #[test]
    fn provider_names_do_not_match_photos_or_similarly_named_folders() {
        assert_eq!(
            Provider::identify("iCloudDrive"),
            Some(Provider::ICloudDrive)
        );
        assert_eq!(
            Provider::identify("GoogleDriveFS"),
            Some(Provider::GoogleDrive)
        );
        assert_eq!(Provider::identify("OneDrive"), Some(Provider::OneDrive));
        assert_eq!(Provider::identify("Dropbox"), Some(Provider::Dropbox));
        assert_eq!(Provider::identify("iCloudPhotos"), None);
        assert_eq!(Provider::identify("Backup of Google Drive"), None);
        let provider = Provider::OneDrive;
        assert_eq!(
            registered_caption(provider, Some(" OneDrive – Pracownia ")),
            "OneDrive – Pracownia"
        );
        for technical in [
            r"@C:\Provider\shell.dll,-10",
            "{0123-4567}",
            r"C:\Path",
            "a\nb",
        ] {
            assert_eq!(registered_caption(provider, Some(technical)), "OneDrive");
        }
    }

    #[test]
    fn a_cloud_destination_must_be_inside_the_selected_account() {
        let parent =
            std::env::temp_dir().join(format!("amiga-próba-celu-chmury-{}", std::process::id()));
        let root = parent.join("Konto");
        let inside = root.join("Raporty");
        let outside = parent.join("Konto inne");
        fs::create_dir_all(&inside).unwrap();
        fs::create_dir(&outside).unwrap();
        let mut destination = CopyFolder::new(root.clone()).unwrap();
        assert!(destination.resolve().is_ok());
        destination.path = inside.clone();
        assert!(destination.resolve().is_ok());
        destination.path = outside.clone();
        assert!(
            destination
                .resolve()
                .unwrap_err()
                .to_string()
                .contains("poza wybraną lokalizację")
        );
        for path in [inside, outside, root, parent] {
            fs::remove_dir(path).unwrap();
        }
    }

    #[test]
    fn cloud_destination_keeps_the_parent_row_and_restores_the_child_selection() {
        let root = Path::new(r"D:\Konto");
        let child = root.join("Raporty");
        let (rows, initial) =
            destination_rows(root, root, std::slice::from_ref(&child), Some(&child), false);
        assert_eq!(rows.len(), 2);
        assert!(initial == Target::Choice(0));
        assert_eq!(rows[1].label, "Raporty");

        let (rows, initial) = destination_rows(&child, root, &[], None, true);
        assert!(initial == Target::CloudUseFolder);
        assert_eq!(rows[0].label, r"Przenieś tutaj – D:\Konto\Raporty");
        assert!(rows[1].target == Target::CloudFolderUp);
    }
}

fn registry_subkeys(hive: HKEY, path: &str) -> Vec<String> {
    let mut handle = null_mut();
    if unsafe { RegOpenKeyExW(hive, wide(path).as_ptr(), 0, KEY_READ, &mut handle) }
        != ERROR_SUCCESS
    {
        return Vec::new();
    }
    let keys = (0..)
        .map_while(|index| {
            let mut buffer = [0; 256];
            let mut length = buffer.len() as u32;
            let result = unsafe {
                RegEnumKeyExW(
                    handle,
                    index,
                    buffer.as_mut_ptr(),
                    &mut length,
                    null(),
                    null_mut(),
                    null_mut(),
                    null_mut(),
                )
            };
            (result == ERROR_SUCCESS).then(|| String::from_utf16_lossy(&buffer[..length as usize]))
        })
        .collect();
    unsafe { RegCloseKey(handle) };
    keys
}

fn registry_text(hive: HKEY, path: &str, name: &str) -> Option<OsString> {
    let path = wide(path);
    let name = wide(name);
    let mut text = vec![0u16; 512];
    loop {
        let mut bytes = (text.len() * size_of::<u16>()) as u32;
        let result = unsafe {
            RegGetValueW(
                hive,
                path.as_ptr(),
                name.as_ptr(),
                RRF_RT_REG_SZ | RRF_RT_REG_EXPAND_SZ,
                null_mut(),
                text.as_mut_ptr().cast(),
                &mut bytes,
            )
        };
        if result == ERROR_SUCCESS {
            let end = text.iter().position(|&unit| unit == 0)?;
            return (end != 0).then(|| OsString::from_wide(&text[..end]));
        }
        let required = (bytes as usize).div_ceil(size_of::<u16>());
        if result != windows_sys::Win32::Foundation::ERROR_MORE_DATA
            || required <= text.len()
            || required > 32768
        {
            return None;
        }
        text.resize(required, 0);
    }
}

fn current_user_sid() -> Option<&'static str> {
    static SID: OnceLock<Option<String>> = OnceLock::new();
    SID.get_or_init(|| unsafe {
        let mut handle = null_mut();
        if OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, &mut handle) == 0 {
            return None;
        }
        let _owned = std::os::windows::io::OwnedHandle::from_raw_handle(handle);
        let mut bytes = 0;
        GetTokenInformation(handle, TokenUser, null_mut(), 0, &mut bytes);
        if (bytes as usize) < size_of::<TOKEN_USER>() {
            return None;
        }
        let mut storage = vec![0usize; (bytes as usize).div_ceil(size_of::<usize>())];
        if GetTokenInformation(
            handle,
            TokenUser,
            storage.as_mut_ptr().cast(),
            bytes,
            &mut bytes,
        ) == 0
        {
            return None;
        }
        let user = &*storage.as_ptr().cast::<TOKEN_USER>();
        let mut sid = null_mut();
        if ConvertSidToStringSidW(user.User.Sid, &mut sid) == 0 {
            return None;
        }
        let result = windows::core::PCWSTR(sid).to_string().ok();
        LocalFree(sid.cast());
        result
    })
    .as_deref()
}

impl AppState {
    pub(super) fn refresh_cloud_folders(&mut self) {
        self.cloud_folders = Snapshot::discover(&self.settings.assigned_cloud_folders);
    }

    pub(super) unsafe fn open_cloud_folder(&mut self, panel: usize, provider: Provider) {
        if let Some(folder) = self.choose_cloud_root(provider) {
            self.open_named_location(panel, super::PanelLocation::Filesystem(folder), provider.name().into());
        }
    }

    unsafe fn choose_cloud_root(&mut self, provider: Provider) -> Option<PathBuf> {
        let mut folders = self.cloud_folders.folders(provider).to_vec();
        let folders = match run_read_only_worker(
            self.hwnd,
            "Sprawdzanie folderów chmury",
            vec![provider.name().into()],
            &self.nvda,
            move |canceled| {
                folders.retain(|folder| !canceled.load(Ordering::Relaxed) && folder.path.is_dir());
                folders
            },
        ) {
            Ok(Some(folders)) => folders,
            Ok(None) => return None,
            Err(error) => {
                self.report_error(error);
                return None;
            }
        };
        let selected = match folders.as_slice() {
            [] => {
                self.notify(format!(
                    "Folder {} jest teraz niedostępny.",
                    provider.name()
                ));
                return None;
            }
            [folder] => Some(folder),
            _ => {
                let entries: Vec<_> = folders
                    .iter()
                    .enumerate()
                    .map(|(index, folder)| Entry {
                        target: Target::Choice(index),
                        label: format!("{} – {}", folder.caption, folder.path.display()),
                        search_name: None,
                    })
                    .collect();
                match command_picker::show_at(
                    self.hwnd,
                    Mode::CloudFolders(provider),
                    &entries,
                    Some(Target::Choice(0)),
                    &self.nvda,
                ) {
                    Ok(Some(Target::Choice(index))) => folders.get(index),
                    Ok(_) => None,
                    Err(error) => {
                        self.report_error(error);
                        None
                    }
                }
            }
        };
        selected.map(|folder| folder.path.clone())
    }

    pub(super) fn selection_cloud_provider(&self, panel: usize) -> Option<Provider> {
        let paths = self.shared_folder_targets(panel)?;
        let provider = self.cloud_folders.registered_provider(paths.first()?)?;
        paths.iter().all(|path| self.cloud_folders.registered_provider(path) == Some(provider))
            .then_some(provider)
    }

    pub(super) fn cloud_link_provider(&self, panel: usize) -> Option<Provider> {
        let paths = self.shared_folder_targets(panel)?;
        let [path] = paths.as_slice() else { return None };
        self.cloud_folders.registered_provider(path)
    }

    pub(super) unsafe fn transfer_to_cloud_folder(&mut self, panel: usize, provider: Provider, move_mode: bool) {
        let targets = match self.recursive_targets(panel) {
            Ok(targets) => targets,
            Err(error) => return self.notify(error),
        };
        if let Some(destination) = self.choose_cloud_destination(provider, move_mode) {
            self.transfer_targets(
                Some(panel),
                Destination::CloudFolder(destination),
                self.remote_location_for_panel(panel),
                targets,
                move_mode,
                false,
            );
        }
    }

    unsafe fn choose_cloud_destination(&mut self, provider: Provider, move_mode: bool) -> Option<CopyFolder> {
        let root = self.choose_cloud_root(provider)?;
        let show_hidden = self.view_options.show_hidden;
        let mut current = root.clone();
        let mut preferred = None;
        // Carry the physical root from the first visit through confirmation and the write.
        let mut resolved_root = None;
        loop {
            let folder = current.clone();
            let account = root.clone();
            let expected = resolved_root.clone();
            let listing = run_read_only_worker(
                self.hwnd,
                "Wczytywanie folderów chmury",
                vec![current.display().to_string()],
                &self.nvda,
                move |canceled| -> io::Result<(CopyFolder, Vec<PathBuf>)> {
                    let mut destination = match expected {
                        Some(resolved_root) => CopyFolder {
                            path: folder.clone(),
                            root: account,
                            resolved_root,
                        },
                        None => CopyFolder::new(account)?,
                    };
                    destination.path = folder;
                    let physical = destination.resolve()?;
                    let mut children = Vec::new();
                    for child in fs::read_dir(physical)? {
                        if canceled.load(Ordering::Relaxed) {
                            break;
                        }
                        let Ok(child) = child else { continue };
                        let folder = child
                            .file_type()
                            .is_ok_and(|kind| kind.is_dir() && !kind.is_symlink());
                        let visible = show_hidden
                            || child.metadata().is_ok_and(|info| {
                                info.file_attributes() & FILE_ATTRIBUTE_HIDDEN == 0
                            });
                        if folder && visible {
                            children.push(destination.path.join(child.file_name()));
                        }
                    }
                    children.sort_by_cached_key(|path| super::name_order::name_key(&super::display_name(path)));
                    Ok((destination, children))
                },
            );
            let (destination, children) = match listing {
                Ok(Some(Ok(listing))) => listing,
                Ok(None) => return None,
                Ok(Some(Err(error))) | Err(error) => {
                    self.report_error(format!("Nie można otworzyć folderu chmury. {error}"));
                    if current == root {
                        return None;
                    }
                    current.pop();
                    preferred = None;
                    continue;
                }
            };
            resolved_root.get_or_insert_with(|| destination.resolved_root.clone());
            let (rows, initial) =
                destination_rows(&current, &root, &children, preferred.as_deref(), move_mode);
            match command_picker::show_at(
                self.hwnd,
                Mode::CloudDestination { provider, move_mode },
                &rows,
                Some(initial),
                &self.nvda,
            ) {
                Ok(Some(Target::CloudUseFolder)) => return Some(destination),
                Ok(Some(Target::CloudFolderUp)) if current != root => {
                    preferred = Some(current.clone());
                    current.pop();
                }
                Ok(Some(Target::Choice(index))) if let Some(next) = children.get(index) => {
                    current = next.clone();
                    preferred = None;
                }
                Ok(_) => return None,
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
            }
        }
    }

    pub(super) unsafe fn configure_cloud_folders(&mut self) {
        let entries: Vec<_> = Provider::ALL
            .iter()
            .enumerate()
            .map(|(index, provider)| Entry {
                target: Target::Choice(index),
                label: self
                    .settings
                    .assigned_cloud_folders
                    .get(provider)
                    .map_or_else(
                        || format!("{} – wykrywanie automatyczne", provider.name()),
                        |path| format!("{} – wskazany folder {}", provider.name(), path.display()),
                    ),
                search_name: None,
            })
            .collect();
        let provider = match command_picker::show_at(
            self.hwnd,
            Mode::CloudFolderSettings,
            &entries,
            Some(Target::Choice(0)),
            &self.nvda,
        ) {
            Ok(Some(Target::Choice(index))) => Provider::ALL[index],
            Ok(_) => return,
            Err(error) => return self.report_error(error),
        };
        let initial = self
            .settings
            .assigned_cloud_folders
            .get(&provider)
            .map(|path| path.to_string_lossy().into_owned())
            .unwrap_or_default();
        let Some(value) = super::show_input_dialog_with_labels(
            self.hwnd,
            super::InputDialogLabels {
                title: provider.name(),
                field: "Ścieżka folderu",
                instructions: Some(
                    "Wpisz pełną ścieżkę folderu na dysku Windows. Puste pole usuwa przypisanie.",
                ),
                accept: "&Zapisz",
                cancel: "&Anuluj",
            },
            &initial,
            Some(&self.nvda),
        ) else {
            return;
        };
        let folders = &mut self.settings.assigned_cloud_folders;
        let previous = if value.trim().is_empty() {
            folders.remove(&provider)
        } else {
            let path = match panel_navigation::typed_path(&value, None) {
                Ok(path) if drive_index(&path).is_some() => path,
                _ => return self.notify("Podaj pełną ścieżkę folderu na dysku Windows."),
            };
            let target = path.clone();
            match run_read_only_worker(
                self.hwnd,
                "Sprawdzanie folderu",
                vec![provider.name().into()],
                &self.nvda,
                move |_| target.is_dir(),
            ) {
                Ok(Some(true)) => {}
                Ok(Some(false)) => return self.notify("Nie znaleziono folderu pod tą ścieżką."),
                Ok(None) => return,
                Err(error) => return self.report_error(error),
            }
            folders.insert(provider, path)
        };
        if let Err(error) = self.save_settings() {
            let folders = &mut self.settings.assigned_cloud_folders;
            if let Some(previous) = previous {
                folders.insert(provider, previous);
            } else {
                folders.remove(&provider);
            }
            return self.report_error(error);
        }
        self.refresh_cloud_folders();
        self.notify_non_interrupting(if value.trim().is_empty() {
            "Usunięto przypisanie folderu chmury."
        } else {
            "Zapisano folder chmury."
        });
    }
}

fn destination_rows(
    current: &Path,
    root: &Path,
    children: &[PathBuf],
    preferred: Option<&Path>,
    move_mode: bool,
) -> (Vec<Entry>, Target) {
    let mut rows = vec![Entry {
        target: Target::CloudUseFolder,
        label: format!("{} tutaj – {}", if move_mode { "Przenieś" } else { "Kopiuj" }, current.display()),
        search_name: None,
    }];
    if current != root {
        rows.push(Entry {
            target: Target::CloudFolderUp,
            label: "Wróć do folderu nadrzędnego".into(),
            search_name: None,
        });
    }
    let mut initial = Target::CloudUseFolder;
    for (index, path) in children.iter().enumerate() {
        let target = Target::Choice(index);
        if preferred == Some(path.as_path()) {
            initial = target;
        }
        rows.push(Entry {
            target,
            label: super::display_name(path),
            search_name: None,
        });
    }
    (rows, initial)
}
