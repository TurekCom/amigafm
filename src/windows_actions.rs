use windows::ApplicationModel::DataTransfer::{
    DataPackage, DataRequestedEventArgs, DataTransferManager,
};
use windows::Foundation::TypedEventHandler;
use windows::Storage::{IStorageItem, StorageFile};
use windows::Win32::Foundation::{
    HWND as WindowHandle, LPARAM as MenuParam, LRESULT as MenuResult, WPARAM as MenuCommand,
};
use windows::Win32::System::WinRT::{
    RO_INIT_MULTITHREADED, RO_INIT_SINGLETHREADED, RO_INIT_TYPE, RoInitialize, RoUninitialize,
};
use windows::Win32::UI::Shell::{
    IContextMenu, IContextMenu2, IContextMenu3, IDataTransferManagerInterop,
};
use windows::core::{HSTRING, Interface, PSTR, factory};
use windows_collections::IIterable;
use windows_sys::Win32::System::StationsAndDesktops::{
    GetThreadDesktop, GetUserObjectInformationW, UOI_IO,
};
use windows_sys::Win32::System::Threading::GetCurrentThreadId;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_DOWN;
use windows_sys::Win32::UI::Shell::{ILFindLastID, ILFree, SHOpenFolderAndSelectItems, SHParseDisplayName};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    GetMenuItemCount, GetMenuItemID, GetMenuState, GetMenuStringW, GetSubMenu, MF_BYPOSITION, MF_DISABLED,
    MF_GRAYED, MF_HILITE, MSGF_MENU, WM_DRAWITEM, WM_ENTERIDLE, WM_INITMENUPOPUP, WM_MEASUREITEM, WM_MENUCHAR,
};

use super::*;

const CF_UNICODETEXT_FORMAT: u32 = 13;
// Outside the ID range offered to IContextMenu::QueryContextMenu.
pub(super) const PROVIDER_MENU_ID: u32 = 0x8001;
pub(super) const SHELL_FIRST_COMMAND: u32 = 1;
pub(super) const SHELL_LAST_COMMAND: u32 = 0x7fff;

thread_local! {
    static TRACKING_SHELL_MENU: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

pub(super) fn tracking_shell_menu() -> bool {
    TRACKING_SHELL_MENU.get()
}

pub(super) struct ShellItemId(*mut ITEMIDLIST);

impl ShellItemId {
    pub(super) unsafe fn parse(path: &Path) -> io::Result<Self> {
        let mut id = null_mut();
        let hr = SHParseDisplayName(path_wide(path).as_ptr(), null_mut(), &mut id, 0, null_mut());
        if hr < 0 || id.is_null() {
            return Err(io::Error::other(format!("Windows nie rozpoznał ścieżki {}", path.display())));
        }
        Ok(Self(id))
    }

    pub(super) fn as_ptr(&self) -> *const ITEMIDLIST {
        self.0
    }
}

impl Drop for ShellItemId {
    fn drop(&mut self) {
        unsafe { ILFree(self.0) }
    }
}

const EXPLORER_SELECTION_REQUIRED: &str = "Wskaż pozycje dostępne dla Windows w jednym folderze";
const EXPLORER_DESKTOP_REQUIRED: &str = "Eksplorator plików jest dostępny na aktywnym pulpicie Windows";

fn explorer_selection_parent(paths: &[PathBuf]) -> Option<&Path> {
    let parent = paths.first()?.parent()?;
    paths.iter().all(|path| path.is_absolute() && path.parent() == Some(parent)).then_some(parent)
}

unsafe fn open_explorer_selection(paths: &[PathBuf]) -> io::Result<()> {
    let parent = explorer_selection_parent(paths).ok_or_else(|| io::Error::other(EXPLORER_SELECTION_REQUIRED))?;
    let _apartment = ComApartment::new()?;
    let hr = if let [path] = paths {
        let item = ShellItemId::parse(path)?;
        SHOpenFolderAndSelectItems(item.as_ptr(), 0, null(), 0)
    } else {
        let folder = ShellItemId::parse(parent)?;
        let ids = paths.iter().map(|path| ShellItemId::parse(path)).collect::<io::Result<Vec<_>>>()?;
        let items: Vec<*const ITEMIDLIST> = ids.iter().map(|item| ILFindLastID(item.as_ptr()).cast_const()).collect();
        if items.iter().any(|item| item.is_null()) {
            return Err(io::Error::other("Windows nie rozpoznał jednej z zaznaczonych pozycji"));
        }
        SHOpenFolderAndSelectItems(folder.as_ptr(), items.len() as u32, items.as_ptr(), 0)
    };
    windows::core::HRESULT(hr).ok().map_err(|error| io::Error::other(error.to_string()))
}

pub(super) fn system_dialog_desktop_available() -> bool {
    unsafe {
        let desktop = GetThreadDesktop(GetCurrentThreadId());
        let mut receives_input = 0i32;
        !desktop.is_null()
            && GetUserObjectInformationW(
                desktop,
                UOI_IO,
                (&mut receives_input as *mut i32).cast(),
                size_of::<i32>() as u32,
                null_mut(),
            ) != 0
            && receives_input != 0
    }
}

pub(super) struct RuntimeApartment;

impl RuntimeApartment {
    pub(super) fn initialize(kind: RO_INIT_TYPE) -> windows::core::Result<Self> {
        unsafe {
            RoInitialize(kind)?;
        }
        Ok(Self)
    }
}

impl Drop for RuntimeApartment {
    fn drop(&mut self) {
        unsafe {
            RoUninitialize();
        }
    }
}

pub(super) struct ShareSession {
    manager: DataTransferManager,
    token: i64,
    preparation: Receiver<Result<String, ()>>,
    _apartment: RuntimeApartment,
}

fn set_share_file(data: &DataPackage, path: &HSTRING) -> windows::core::Result<String> {
    let file = StorageFile::GetFileFromPathAsync(path)?.join()?;
    let name = file.Name()?;
    data.Properties()?.SetTitle(&name)?;
    let item: IStorageItem = file.cast()?;
    let items: IIterable<IStorageItem> = vec![Some(item)].into();
    data.SetStorageItemsReadOnly(&items)?;
    Ok(name.to_string_lossy())
}

fn announce_share_preparation(
    sender: &Sender<Result<String, ()>>,
    owner: usize,
    result: Result<String, ()>,
) {
    if sender.send(result).is_ok() {
        unsafe {
            PostMessageW(owner as HWND, WM_SHARE_PREPARED, 0, 0);
        }
    }
}

impl ShareSession {
    fn open(owner: HWND, path: &Path) -> windows::core::Result<Self> {
        let apartment = RuntimeApartment::initialize(RO_INIT_SINGLETHREADED)?;
        let interop = factory::<DataTransferManager, IDataTransferManagerInterop>()?;
        let hwnd = WindowHandle(owner);
        let manager: DataTransferManager = unsafe { interop.GetForWindow(hwnd)? };
        let path = HSTRING::from(path.as_os_str());
        let (sender, preparation) = mpsc::channel();
        let owner = owner as usize;
        let handler = TypedEventHandler::<DataTransferManager, DataRequestedEventArgs>::new(
            move |_, args| {
                let request = args.ok()?.Request()?;
                let deferral = request.GetDeferral()?;
                let worker_request = request.clone();
                let worker_deferral = deferral.clone();
                let worker_sender = sender.clone();
                let path = path.clone();
                let started = thread::Builder::new()
                    .name("amigafm-share-file".into())
                    .spawn(move || {
                        let apartment = RuntimeApartment::initialize(RO_INIT_MULTITHREADED);
                        let result = apartment
                            .as_ref()
                            .map_err(Clone::clone)
                            .and_then(|_| set_share_file(&worker_request.Data()?, &path));
                        if result.is_err() {
                            let _ = worker_request.FailWithDisplayText(&HSTRING::from(
                                "Nie można przygotować wskazanego pliku do udostępnienia",
                            ));
                        }
                        let _ = worker_deferral.Complete();
                        announce_share_preparation(&worker_sender, owner, result.map_err(|_| ()));
                    });
                if started.is_err() {
                    let _ = request.FailWithDisplayText(&HSTRING::from(
                        "Nie udało się przygotować udostępniania",
                    ));
                    let _ = deferral.Complete();
                    announce_share_preparation(&sender, owner, Err(()));
                }
                Ok(())
            },
        );
        let token = manager.DataRequested(&handler)?;
        let session = Self {
            manager,
            token,
            preparation,
            _apartment: apartment,
        };
        unsafe {
            interop.ShowShareUIForWindow(hwnd)?;
        }
        Ok(session)
    }
}

impl Drop for ShareSession {
    fn drop(&mut self) {
        let _ = self.manager.RemoveDataRequested(self.token);
    }
}

impl AppState {
    // Unsorted, for checks only.
    pub(super) fn windows_target_paths(&self, panel_index: usize) -> Option<Vec<&PathBuf>> {
        if matches!(
            self.panels[panel_index].location,
            PanelLocation::Remote(_) | PanelLocation::Archive(_)
        ) {
            return None;
        }
        let paths = self.target_paths(panel_index).ok()?.collect::<Vec<_>>();
        paths.iter().all(|path| path.is_absolute()).then_some(paths)
    }

    // Unsorted, for checks only.
    pub(super) fn shared_folder_targets(&self, panel_index: usize) -> Option<Vec<&PathBuf>> {
        self.windows_target_paths(panel_index).filter(|paths| {
            paths.iter().all(|path| path.parent() == paths[0].parent())
        })
    }

    pub(super) fn windows_path_targets(&self, panel_index: usize) -> Option<Vec<PathBuf>> {
        self.windows_target_paths(panel_index)?;
        self.current_targets(panel_index).ok()
    }

    pub(super) unsafe fn copy_path_text(&mut self, panel_index: usize) {
        let Some(paths) = self.windows_path_targets(panel_index) else {
            return;
        };
        self.copy_windows_paths(&paths);
    }

    pub(super) unsafe fn copy_windows_paths(&mut self, paths: &[PathBuf]) {
        match write_clipboard_text(self.hwnd, &path_lines(paths)) {
            Ok(()) => {
                self.clear_internal_clipboard();
                if paths.len() == 1 {
                    self.notify("Skopiowano ścieżkę");
                } else {
                    self.notify(format!("Skopiowano ścieżki. {}", pluralized_elements(paths.len())));
                }
            }
            Err(error) => self.report_error(format!("Nie udało się skopiować ścieżki. {error}")),
        }
    }

    pub(super) fn system_context_targets(&self, panel_index: usize) -> Option<Vec<PathBuf>> {
        self.shared_folder_targets(panel_index)?;
        self.current_targets(panel_index).ok()
    }

    pub(super) fn explorer_selection_targets(&self, panel_index: usize) -> Option<Vec<PathBuf>> {
        self.windows_path_targets(panel_index).filter(|paths| explorer_selection_parent(paths).is_some())
    }

    pub(super) fn explorer_selection_unavailable(&self, panel_index: usize) -> Option<&'static str> {
        if self.shared_folder_targets(panel_index).is_none_or(|paths| paths[0].parent().is_none()) {
            Some(EXPLORER_SELECTION_REQUIRED)
        } else if !system_dialog_desktop_available() {
            Some(EXPLORER_DESKTOP_REQUIRED)
        } else {
            None
        }
    }

    pub(super) unsafe fn show_selection_in_explorer(&mut self, panel_index: usize) {
        if !system_dialog_desktop_available() {
            return self.notify(EXPLORER_DESKTOP_REQUIRED);
        }
        let Some(paths) = self.explorer_selection_targets(panel_index) else {
            return self.notify(EXPLORER_SELECTION_REQUIRED);
        };
        if let Err(error) = open_explorer_selection(&paths) {
            self.report_error(format!("Nie udało się pokazać zaznaczenia w Eksploratorze. {error}"));
        }
    }

    pub(super) unsafe fn share_in_windows(&mut self, panel_index: usize) {
        let Some(path) = self.windows_file(panel_index) else {
            return;
        };
        if !self.windows_file_present(&path, file_apps::WINDOWS_FILE_REQUIRED) {
            return;
        }
        self.windows_share = None;
        match ShareSession::open(self.hwnd, &path) {
            Ok(session) => {
                self.windows_share = Some(session);
                self.set_status("Otwieram panel udostępniania Windows");
                self.process_share_preparation();
            }
            Err(_) => {
                self.report_error("Windows nie mógł otworzyć panelu udostępniania dla tego pliku")
            }
        }
    }

    pub(super) fn process_share_preparation(&mut self) {
        while let Some(result) = self
            .windows_share
            .as_ref()
            .and_then(|session| session.preparation.try_recv().ok())
        {
            match result {
                Ok(name) => self.set_status(format!("Udostępnij {name}")),
                Err(()) => self.notify_non_interrupting("Nie można przygotować wskazanego pliku do udostępnienia"),
            }
        }
    }
}

struct ShellSubmenus {
    advanced: Option<IContextMenu3>,
    base: Option<IContextMenu2>,
    initial_selection: std::cell::Cell<Option<HMENU>>,
}

pub(super) unsafe fn shell_command_is_rename(pointer: *mut c_void, offset: u32) -> bool {
    use windows::Win32::UI::Shell::{GCS_VERBA, GCS_VERBW};

    let Some(context) = IContextMenu::from_raw_borrowed(&pointer) else {
        return false;
    };
    let mut wide_verb = [0u16; 32];
    if context
        .GetCommandString(
            offset as usize,
            GCS_VERBW,
            None,
            PSTR(wide_verb.as_mut_ptr().cast()),
            wide_verb.len() as u32,
        )
        .is_ok()
    {
        let length = wide_verb.iter().position(|&item| item == 0).unwrap_or(wide_verb.len());
        return String::from_utf16_lossy(&wide_verb[..length]).eq_ignore_ascii_case("rename");
    }
    let mut ansi_verb = [0u8; 32];
    context
        .GetCommandString(
            offset as usize,
            GCS_VERBA,
            None,
            PSTR(ansi_verb.as_mut_ptr()),
            ansi_verb.len() as u32,
        )
        .is_ok()
        && ansi_verb[..6].eq_ignore_ascii_case(b"rename")
        && ansi_verb[6] == 0
}

pub(super) unsafe fn cloud_shell_submenu(menu: HMENU, provider: cloud_folders::Provider, context: *mut c_void) -> Option<HMENU> {
    use cloud_folders::Provider;
    let names: &[&str] = match provider {
        Provider::OneDrive => &["OneDrive", "Microsoft OneDrive"],
        Provider::GoogleDrive => &["Google Drive", "Dysk Google", "Google Drive for desktop", "Dysk Google na komputer", "Dysk na komputer"],
        Provider::ICloudDrive => &["iCloud", "iCloud Drive", "Share with iCloud Drive", "Udostępnij na iCloud Drive", "Udostępnij w iCloud Drive", "Udostępnij za pomocą iCloud Drive"],
        Provider::Dropbox => &["Dropbox"],
    };
    for position in 0..GetMenuItemCount(menu) {
        let state = GetMenuState(menu, position as u32, MF_BYPOSITION);
        if state == u32::MAX || state & (MF_DISABLED | MF_GRAYED) != 0 {
            continue;
        }
        let submenu = GetSubMenu(menu, position);
        if submenu.is_null() {
            continue;
        }
        let Some(label) = shell_menu_label(menu, position) else {
            continue;
        };
        let label = label.trim_end_matches(['.', '…']);
        if names.iter().any(|name| label.eq_ignore_ascii_case(name)) {
            if let Some(context) = IContextMenu::from_raw_borrowed(&context) {
                let menu = MenuCommand(submenu as usize);
                let position = MenuParam(position as isize);
                let prepared = context.cast::<IContextMenu3>().is_ok_and(|handler| {
                    handler.HandleMenuMsg2(WM_INITMENUPOPUP, menu, position, None).is_ok()
                });
                if !prepared && let Ok(handler) = context.cast::<IContextMenu2>() {
                    let _ = handler.HandleMenuMsg(WM_INITMENUPOPUP, menu, position);
                }
            }
            if GetMenuItemCount(submenu) > 0 {
                return Some(submenu);
            }
        }
    }
    None
}

unsafe fn shell_menu_label(menu: HMENU, position: i32) -> Option<String> {
    let mut buffer = [0u16; 256];
    let len = GetMenuStringW(menu, position as u32, buffer.as_mut_ptr(), buffer.len() as i32, MF_BYPOSITION);
    if len <= 0 || len as usize >= buffer.len() - 1 {
        return None;
    }
    let label = String::from_utf16_lossy(&buffer[..len as usize]).replace('&', "");
    Some(label.split('\t').next()?.trim().to_owned())
}

fn is_cloud_link_label(label: &str, provider: cloud_folders::Provider, inside_provider: bool) -> bool {
    use cloud_folders::Provider;
    let label = label.trim_end_matches(['.', '…']).to_lowercase();
    let branded: &[&str] = match provider {
        Provider::OneDrive => &[
            "share a onedrive link", "udostępnij link do onedrive", "udostępnij łącze do onedrive",
        ],
        Provider::GoogleDrive => &["share a google drive link"],
        Provider::ICloudDrive => &["share an icloud drive link", "udostępnij link do icloud drive", "udostępnij łącze do icloud drive"],
        Provider::Dropbox => &[
            "share a dropbox link", "udostępnij link do dropbox",
            "udostępnij łącze do dropbox",
        ],
    };
    branded.contains(&label.as_str())
        || cloud_copy_label(&label, provider, inside_provider)
        || (inside_provider && matches!(label.as_str(), "share link" | "share a link" | "udostępnij link" | "udostępnij łącze"))
}

fn is_cloud_share_label(label: &str, provider: cloud_folders::Provider, inside_provider: bool) -> bool {
    use cloud_folders::Provider;
    let label = label.trim_end_matches(['.', '…']).to_lowercase();
    if inside_provider && matches!(label.as_str(), "share" | "udostępnij") {
        return true;
    }
    let branded: &[&str] = match provider {
        Provider::OneDrive => &["share with onedrive", "udostępnij w onedrive", "udostępnij za pomocą onedrive"],
        Provider::GoogleDrive => &["share with google drive", "share using google drive",
            "udostępnij na dysku google", "udostępnij w google drive", "udostępnij za pomocą dysku google"],
        Provider::ICloudDrive => &["share with icloud drive", "share with icloud",
            "udostępnij na icloud drive", "udostępnij w icloud drive", "udostępnij za pomocą icloud drive"],
        Provider::Dropbox => &["share with dropbox", "share using dropbox",
            "udostępnij w dropbox", "udostępnij za pomocą dropbox"],
    };
    branded.contains(&label.as_str())
}

fn cloud_copy_label(label: &str, provider: cloud_folders::Provider, inside_provider: bool) -> bool {
    use cloud_folders::Provider;
    let branded: &[&str] = match provider {
        Provider::OneDrive => &[
            "copy onedrive link", "kopiuj link do onedrive", "skopiuj link do onedrive",
            "kopiuj łącze do onedrive", "skopiuj łącze do onedrive",
        ],
        Provider::GoogleDrive => &[
            "copy google drive link", "kopiuj link do dysku google", "skopiuj link do dysku google",
            "kopiuj łącze do dysku google", "skopiuj łącze do dysku google",
        ],
        Provider::ICloudDrive => &[
            "copy icloud drive link", "kopiuj link do icloud drive", "skopiuj link do icloud drive",
            "kopiuj łącze do icloud drive", "skopiuj łącze do icloud drive",
        ],
        Provider::Dropbox => &[
            "copy dropbox link", "copy a dropbox link", "kopiuj link do dropbox", "skopiuj link do dropbox",
            "kopiuj łącze do dropbox", "skopiuj łącze do dropbox", "kopiuj link do dropboxa",
            "skopiuj link do dropboxa", "kopiuj łącze do dropboxa", "skopiuj łącze do dropboxa",
        ],
    };
    branded.contains(&label)
        || (inside_provider && (matches!(label, "copy link" | "copy a link"
            | "kopiuj link" | "skopiuj link" | "kopiuj łącze" | "skopiuj łącze")
            || google_clipboard_label(label)))
}

pub(super) unsafe fn cloud_copy_command(menu: HMENU, provider: cloud_folders::Provider, context: *mut c_void) -> Option<u32> {
    let submenu = cloud_shell_submenu(menu, provider, context);
    let google_flat = provider == cloud_folders::Provider::GoogleDrive && google_flat_commands_available(menu);
    let mut ids = HashSet::new();
    for (menu, inside_provider) in submenu.into_iter().map(|menu| (menu, true))
        .chain(std::iter::once((menu, false)))
    {
        for position in 0..GetMenuItemCount(menu) {
            if let Some(id) = enabled_shell_command(menu, position)
                && let Some(label) = shell_menu_label(menu, position)
            {
                let label = label.trim_end_matches(['.', '…']).to_lowercase();
                if cloud_copy_label(&label, provider, inside_provider) || (google_flat && google_clipboard_label(&label)) {
                    ids.insert(id);
                }
            }
        }
    }
    (ids.len() == 1).then(|| ids.into_iter().next()).flatten()
}

unsafe fn enabled_shell_command(menu: HMENU, position: i32) -> Option<u32> {
    let id = GetMenuItemID(menu, position);
    let flags = GetMenuState(menu, position as u32, MF_BYPOSITION);
    ((SHELL_FIRST_COMMAND..=SHELL_LAST_COMMAND).contains(&id)
        && flags != u32::MAX && flags & (MF_DISABLED | MF_GRAYED | MF_SEPARATOR) == 0).then_some(id)
}

fn google_clipboard_label(label: &str) -> bool {
    matches!(label.trim_end_matches(['.', '…']).to_lowercase().as_str(),
        "kopiuj link do schowka" | "skopiuj link do schowka" | "copy link to clipboard")
}

unsafe fn google_flat_commands_available(menu: HMENU) -> bool {
    (0..GetMenuItemCount(menu)).any(|position| {
        shell_menu_label(menu, position).is_some_and(|label| {
            is_cloud_share_label(&label, cloud_folders::Provider::GoogleDrive, false)
        })
    })
}

pub(super) struct ProviderCommands {
    pub menu: HMENU,
    nested: Vec<u32>,
}

impl Drop for ProviderCommands {
    fn drop(&mut self) {
        use windows_sys::Win32::UI::WindowsAndMessaging::RemoveMenu;
        unsafe {
            // Nested menus belong to the original shell menu.
            for &position in self.nested.iter().rev() {
                RemoveMenu(self.menu, position, MF_BYPOSITION);
            }
            DestroyMenu(self.menu);
        }
    }
}

// Keep the command IDs from this exact QueryContextMenu call. Shell extensions
// may assign different IDs and states on the next opening or for another file.
pub(super) unsafe fn storage_commands(
    root: HMENU, provider: cloud_folders::Provider, submenu: Option<HMENU>,
) -> Option<ProviderCommands> {
    use windows_sys::Win32::UI::WindowsAndMessaging::MF_CHECKED;
    let menu = CreatePopupMenu();
    if menu.is_null() { return None; }
    let mut popup = ProviderCommands { menu, nested: Vec::new() };
    let mut ids = Vec::new();
    for position in 0..GetMenuItemCount(root) {
        let Some(id) = enabled_shell_command(root, position) else { continue; };
        let Some(label) = shell_menu_label(root, position) else { continue; };
        let plain = label.trim_end_matches(['.', '…']).to_lowercase();
        if !matches!(plain.as_str(),
            "zawsze zachowuj na tym urządzeniu" | "always keep on this device"
            | "zwolnij miejsce" | "free up space" | "free up disk space"
            | "udostępnij w trybie offline" | "udostępnij offline" | "make available offline"
            | "ustaw jako tylko online" | "make online-only" | "make online only" | "udostępnij tylko online"
            | "pobierz teraz" | "download now" | "usuń pobranie" | "remove download"
        ) || ids.contains(&id) { continue; }
        let checked = GetMenuState(root, position as u32, MF_BYPOSITION) & MF_CHECKED;
        if AppendMenuW(menu, MF_STRING | checked, id as usize, wide(&label).as_ptr()) != 0 {
            ids.push(id);
        }
    }
    let dropbox = provider == cloud_folders::Provider::Dropbox && (0..GetMenuItemCount(root)).any(|i| {
        shell_menu_label(root, i).is_some_and(|label| is_cloud_link_label(&label, provider, false)
            || matches!(label.to_lowercase().as_str(), "wyświetl w witrynie dropbox.com" | "view on dropbox.com"))
    });
    if ids.is_empty() && !dropbox { return None; }
    if let Some(sub) = submenu {
        let caption = format!("Więcej poleceń {}", provider.name());
        if AppendMenuW(menu, MF_POPUP | MF_STRING, sub as usize, wide(&caption).as_ptr()) == 0 {
            return None;
        }
        popup.nested.push(ids.len() as u32);
    } else {
        for position in 0..GetMenuItemCount(root) {
            let Some(id) = enabled_shell_command(root, position) else { continue; };
            let Some(label) = shell_menu_label(root, position) else { continue; };
            let extra = dropbox && matches!(label.to_lowercase().as_str(),
                "udostępnij…" | "udostępnij..." | "share…" | "share..."
                | "szczegóły pliku" | "file details" | "historia wersji" | "version history"
                | "wyświetl w witrynie dropbox.com" | "view on dropbox.com"
                | "zarządzaj dostępem do folderu" | "manage folder access");
            if !ids.contains(&id) && (extra || is_cloud_link_label(&label, provider, false)
                || is_cloud_share_label(&label, provider, false))
                && AppendMenuW(menu, MF_STRING, id as usize, wide(&label).as_ptr()) != 0 {
                ids.push(id);
            }
        }
    }
    (GetMenuItemCount(menu) > 0).then_some(popup)
}

fn google_offline_label(label: &str) -> bool {
    let plain = label.trim_end_matches(['.', '…']).to_lowercase();
    matches!(plain.split_whitespace().collect::<Vec<_>>().join(" ").as_str(),
        "dostęp w trybie offline" | "offline access")
}

pub(super) unsafe fn google_provider_commands(shell_menu: HMENU) -> Option<ProviderCommands> {
    use cloud_folders::Provider::GoogleDrive;
    // Multi-selection can have only the offline submenu, without sharing.
    let has_offline = (0..GetMenuItemCount(shell_menu)).any(|i| {
        !GetSubMenu(shell_menu, i).is_null() && shell_menu_label(shell_menu, i)
            .is_some_and(|label| google_offline_label(&label))
    });
    if !has_offline && !google_flat_commands_available(shell_menu) {
        return None;
    }
    let menu = CreatePopupMenu();
    if menu.is_null() {
        return None;
    }
    let mut popup = ProviderCommands { menu, nested: Vec::new() };
    let positions = 0..GetMenuItemCount(shell_menu);
    // Present the native offline choices first, regardless of Explorer order.
    let mut positions = positions.collect::<Vec<_>>();
    positions.sort_by_key(|&i| GetSubMenu(shell_menu, i).is_null());
    for position in positions {
        let Some(label) = shell_menu_label(shell_menu, position) else { continue; };
        let state = GetMenuState(shell_menu, position as u32, MF_BYPOSITION);
        if state == u32::MAX || state & (MF_DISABLED | MF_GRAYED) != 0 {
            continue;
        }
        let plain = label.trim_end_matches(['.', '…']).to_lowercase();
        let plain = plain.split_whitespace().collect::<Vec<_>>().join(" ");
        let submenu = GetSubMenu(shell_menu, position);
        if !submenu.is_null() && google_offline_label(&label) {
            let choices = (0..GetMenuItemCount(submenu)).filter_map(|index| {
                let id = enabled_shell_command(submenu, index)?;
                let text = shell_menu_label(submenu, index)?;
                if text.is_empty() { return None; }
                let checked = GetMenuState(submenu, index as u32, MF_BYPOSITION) & MF_CHECKED;
                Some((id, text, checked))
            }).collect::<Vec<_>>();
            if !choices.is_empty() {
                for (id, text, checked) in choices {
                    AppendMenuW(menu, MF_STRING | checked, id as usize, wide(&text).as_ptr());
                }
                continue;
            }
            let at = GetMenuItemCount(menu);
            if at >= 0 && AppendMenuW(menu, MF_POPUP | MF_STRING, submenu as usize, wide(&label).as_ptr()) != 0 {
                popup.nested.push(at as u32);
            }
        } else if submenu.is_null()
            && (google_clipboard_label(&label) || is_cloud_share_label(&label, GoogleDrive, false)
                || is_cloud_link_label(&label, GoogleDrive, false)
                || matches!(plain.as_str(), "otwórz na dysku google" | "open in google drive" | "open in drive"
                    | "zarządzaj wersjami na dysku google" | "manage versions in google drive"
                    | "otwórz w dokumentach google" | "otwórz w arkuszach google" | "otwórz w prezentacjach google"
                    | "open in google docs" | "open in google sheets" | "open in google slides"
                    | "zapytaj gemini" | "ask gemini"
                    | "dodaj skrót do dysku google" | "add shortcut to google drive" | "add shortcut to drive"))
        {
            let id = GetMenuItemID(shell_menu, position);
            if (SHELL_FIRST_COMMAND..=SHELL_LAST_COMMAND).contains(&id) {
                AppendMenuW(menu, MF_STRING, id as usize, wide(&label).as_ptr());
            }
        }
    }
    (GetMenuItemCount(menu) > 0).then_some(popup)
}

pub(super) unsafe fn cloud_link_popup(
    shell_menu: HMENU,
    provider: cloud_folders::Provider,
    context: *mut c_void,
) -> Option<HMENU> {
    let provider_menu = cloud_shell_submenu(shell_menu, provider, context);
    let google_flat = provider == cloud_folders::Provider::GoogleDrive && google_flat_commands_available(shell_menu);
    let popup = CreatePopupMenu();
    if popup.is_null() {
        return None;
    }
    let mut added = HashSet::new();
    let mut commands = Vec::new();
    for (menu, inside_provider) in provider_menu.into_iter().map(|menu| (menu, true))
        .chain(std::iter::once((shell_menu, false)))
    {
        for position in 0..GetMenuItemCount(menu) {
            let Some(id) = enabled_shell_command(menu, position) else { continue; };
            if let Some(label) = shell_menu_label(menu, position) {
                let share = is_cloud_share_label(&label, provider, inside_provider);
                if (share || is_cloud_link_label(&label, provider, inside_provider)
                    || (google_flat && google_clipboard_label(&label))) && added.insert(id) {
                    commands.push((share, id, label));
                }
            }
        }
    }
    commands.sort_by_key(|(share, _, label)| {
        if google_flat && google_clipboard_label(label) { 0 } else if *share { 1 } else { 2 }
    });
    if commands.is_empty() {
        DestroyMenu(popup);
        return None;
    }
    let mut share_added = false;
    for (share, id, label) in commands {
        if !share || !share_added {
            let label = if share { "Udostępnij" } else { &label };
            if AppendMenuW(popup, MF_STRING, id as usize, wide(label).as_ptr()) != 0 && share {
                share_added = true;
            }
        }
    }

    AppendMenuW(popup, MF_SEPARATOR, 0, null());
    AppendMenuW(popup, MF_STRING, PROVIDER_MENU_ID as usize, wide(provider.name()).as_ptr());
    Some(popup)
}

pub(super) unsafe fn track_shell_menu(
    owner: HWND,
    point: (i32, i32),
    menu: HMENU,
    pointer: *mut c_void,
    select_first: bool,
) -> u32 {
    let context = IContextMenu::from_raw_borrowed(&pointer);
    let support = ShellSubmenus {
        advanced: context.and_then(|context| context.cast().ok()),
        base: context.and_then(|context| context.cast().ok()),
        initial_selection: std::cell::Cell::new(select_first.then_some(menu)),
    };
    let subclass_id = 31;
    let attached = (select_first || support.advanced.is_some() || support.base.is_some())
        && SetWindowSubclass(
            owner,
            Some(shell_submenu_proc),
            subclass_id,
            (&support as *const ShellSubmenus) as usize,
        ) != 0;
    // Shell extensions own these command states and IDs. The main window updates only its own menus.
    let previous = TRACKING_SHELL_MENU.replace(true);
    let command = TrackPopupMenuEx(
        menu,
        TPM_RETURNCMD | TPM_TOPALIGN | TPM_LEFTALIGN | TPM_RIGHTBUTTON,
        point.0,
        point.1,
        owner,
        null(),
    ) as u32;
    TRACKING_SHELL_MENU.set(previous);
    if attached {
        RemoveWindowSubclass(owner, Some(shell_submenu_proc), subclass_id);
    }
    command
}

unsafe extern "system" fn shell_submenu_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
    _: usize,
    data: usize,
) -> LRESULT {
    let support = &*(data as *const ShellSubmenus);
    if msg == WM_ENTERIDLE && wparam == MSGF_MENU as WPARAM && lparam != 0
        && let Some(menu) = support.initial_selection.take()
    {
        let highlighted = (0..GetMenuItemCount(menu)).any(|position| {
            let state = GetMenuState(menu, position as u32, MF_BYPOSITION);
            state != u32::MAX && state & MF_HILITE != 0
        });
        if !highlighted {
            // Let the menu perform ordinary keyboard selection and fire its accessibility focus event.
            PostMessageW(lparam as HWND, WM_KEYDOWN, VK_DOWN as WPARAM, 1);
        }
    }
    if msg == WM_INITMENUPOPUP
        || msg == WM_MENUCHAR
        || (matches!(msg, WM_DRAWITEM | WM_MEASUREITEM) && wparam == 0)
    {
        let mut result = MenuResult(0);
        if support.advanced.as_ref().is_some_and(|context| {
            context
                .HandleMenuMsg2(
                    msg,
                    MenuCommand(wparam),
                    MenuParam(lparam),
                    Some(&mut result),
                )
                .is_ok()
        }) {
            return result.0;
        }
        if msg != WM_MENUCHAR
            && support.base.as_ref().is_some_and(|context| {
                context
                    .HandleMenuMsg(msg, MenuCommand(wparam), MenuParam(lparam))
                    .is_ok()
            })
        {
            return 0;
        }
    }
    DefSubclassProc(hwnd, msg, wparam, lparam)
}

fn path_lines(paths: &[PathBuf]) -> Vec<u16> {
    let mut buffer = Vec::new();
    for (index, path) in paths.iter().enumerate() {
        if index != 0 {
            buffer.extend([u16::from(b'\r'), u16::from(b'\n')]);
        }
        buffer.extend(path.as_os_str().encode_wide());
    }
    buffer.push(0);
    buffer
}

unsafe fn write_clipboard_text(owner: HWND, buffer: &[u16]) -> io::Result<()> {
    let memory = GlobalAlloc(GMEM_MOVEABLE, std::mem::size_of_val(buffer));
    if memory.is_null() {
        return Err(io::Error::last_os_error());
    }
    let dest = GlobalLock(memory).cast::<u16>();
    if dest.is_null() {
        let error = io::Error::last_os_error();
        GlobalFree(memory);
        return Err(error);
    }
    std::ptr::copy_nonoverlapping(buffer.as_ptr(), dest, buffer.len());
    GlobalUnlock(memory);
    if OpenClipboard(owner) == 0 {
        let error = io::Error::last_os_error();
        GlobalFree(memory);
        return Err(error);
    }
    let success =
        EmptyClipboard() != 0 && !SetClipboardData(CF_UNICODETEXT_FORMAT, memory).is_null();
    let result = if success {
        Ok(())
    } else {
        Err(io::Error::last_os_error())
    };
    CloseClipboard();
    if !success {
        GlobalFree(memory);
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    #[ignore = "requires an interactive Windows desktop"]
    fn cloud_keyboard_popup_focus_and_escape() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{GetFocus, SetFocus, VK_ESCAPE};
        use windows_sys::Win32::UI::WindowsAndMessaging::{EndMenu, WM_TIMER};
        use std::cell::Cell;
        thread_local! {
            static ACTIVE: Cell<HMENU> = const { Cell::new(null_mut()) };
            static STEPS: Cell<u32> = const { Cell::new(0) };
        }
        unsafe extern "system" fn probe(hwnd: HWND, msg: u32, w: WPARAM, l: LPARAM) -> LRESULT {
            if msg == WM_TIMER {
                EndMenu();
                return 0;
            }
            if msg == WM_ENTERIDLE && w == MSGF_MENU as WPARAM && l != 0 {
                let step = STEPS.get();
                if step < 2 && GetMenuState(ACTIVE.get(), step, MF_BYPOSITION) & MF_HILITE != 0 {
                    STEPS.set(step + 1);
                    let key = if step == 0 { VK_DOWN } else { VK_ESCAPE };
                    PostMessageW(l as HWND, WM_KEYDOWN, key as WPARAM, 1);
                }
            }
            DefWindowProcW(hwnd, msg, w, l)
        }
        unsafe {
            let class = "AmigaCloudMenuTest";
            register_class(class, Some(probe)).unwrap();
            let owner = CreateWindowExW(0, wide(class).as_ptr(), wide("Test menu chmury").as_ptr(),
                WS_OVERLAPPEDWINDOW | WS_VISIBLE, 0, 0, 360, 160, null_mut(), null_mut(),
                GetModuleHandleW(null()), null());
            assert!(!owner.is_null());
            SetFocus(owner);
            let root = CreatePopupMenu();
            AppendMenuW(root, MF_STRING, 11, wide("Otwórz").as_ptr());
            AppendMenuW(root, MF_STRING, 12, wide("Zawsze zachowuj na tym urządzeniu").as_ptr());
            AppendMenuW(root, MF_STRING, 13, wide("Zwolnij miejsce").as_ptr());
            for _ in 0..2 {
                let popup = storage_commands(root, cloud_folders::Provider::ICloudDrive, None).unwrap();
                ACTIVE.set(popup.menu);
                STEPS.set(0);
                assert_ne!(SetTimer(owner, 1, 3000, None), 0);
                let result = track_shell_menu(owner, (32, 60), popup.menu, null_mut(), true);
                KillTimer(owner, 1);
                assert_eq!(result, 0);
                assert_eq!(STEPS.get(), 2);
                assert_eq!(GetFocus(), owner);
            }
            DestroyMenu(root);
            DestroyWindow(owner);
        }
    }

    #[test]
    fn cloud_dropbox_storage_and_sharing_require_provider_context() {
        use cloud_folders::Provider;
        unsafe {
            let root = CreatePopupMenu();
            for (id, label) in [(12, "Udostępnij…"), (13, "Historia wersji"), (14, "Udostępnij"),
                (15, "Kopiuj łącze do Dropbox"), (16, "Ustaw jako tylko online"), (17, "Udostępnij offline")] {
                AppendMenuW(root, MF_STRING, id, wide(label).as_ptr());
            }
            let menu = storage_commands(root, Provider::Dropbox, None).unwrap();
            let ids = (0..GetMenuItemCount(menu.menu)).map(|i| GetMenuItemID(menu.menu, i)).collect::<Vec<_>>();
            assert_eq!(ids, [16, 17, 12, 13, 15]);
            DestroyMenu(root);
        }
    }

    #[test]
    fn cloud_storage_commands_follow_explorer_selection_and_keep_native_ids() {
        use windows_sys::Win32::UI::WindowsAndMessaging::MF_CHECKED;
        unsafe {
            let root = CreatePopupMenu();
            let more = CreatePopupMenu();
            for (id, label, flags) in [
                (12, "Otwórz", 0), (13, "Usuń", 0), (14, "Download now", MF_GRAYED),
                (15, "Zawsze &zachowuj na tym urządzeniu", MF_CHECKED),
                (16, "Zwolnij miejsce", 0), (17, "Zwolnij miejsce w koszu", 0),
            ] {
                assert_ne!(AppendMenuW(root, MF_STRING | flags, id, wide(label).as_ptr()), 0);
            }
            assert_ne!(AppendMenuW(more, MF_STRING, 20, wide("Udostępnij").as_ptr()), 0);
            for provider in cloud_folders::Provider::ALL {
                let popup = storage_commands(root, provider, Some(more)).unwrap();
                assert_eq!(GetMenuItemCount(popup.menu), 3);
                assert_eq!(enabled_shell_command(popup.menu, 0), Some(15));
                assert_eq!(shell_menu_label(popup.menu, 0).unwrap(), "Zawsze zachowuj na tym urządzeniu");
                assert_ne!(GetMenuState(popup.menu, 0, MF_BYPOSITION) & MF_CHECKED, 0);
                assert_eq!(enabled_shell_command(popup.menu, 1), Some(16));
                assert_eq!(GetSubMenu(popup.menu, 2), more);
            }
            assert_eq!(GetMenuItemID(more, 0), 20);
            assert!(storage_commands(more, cloud_folders::Provider::ICloudDrive, None).is_none());
            DestroyMenu(more);
            DestroyMenu(root);
        }
    }

    #[test]
    fn cloud_shell_submenu_selects_only_populated_provider_menus() {
        use cloud_folders::Provider;
        unsafe {
            let root = CreatePopupMenu();
            let google = CreatePopupMenu();
            let one_drive = CreatePopupMenu();
            let other = CreatePopupMenu();
            let disabled = CreatePopupMenu();
            assert_ne!(AppendMenuW(google, MF_STRING, 20, wide("Skopiuj link").as_ptr()), 0);
            assert_ne!(AppendMenuW(other, MF_STRING, 21, wide("Pokaż folder").as_ptr()), 0);
            assert_ne!(AppendMenuW(disabled, MF_STRING, 22, wide("Skopiuj link").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_POPUP | MF_STRING, google as usize, wide("Dysk &Google…").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_POPUP | MF_STRING, one_drive as usize, wide("Microsoft OneDrive").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_POPUP | MF_STRING, other as usize, wide("Kopiuj do Dropbox").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_POPUP | MF_STRING | MF_GRAYED, disabled as usize, wide("iCloud Drive").as_ptr()), 0);

            assert_eq!(cloud_shell_submenu(root, Provider::GoogleDrive, null_mut()), Some(google));
            assert_eq!(cloud_shell_submenu(root, Provider::OneDrive, null_mut()), None);
            assert_eq!(cloud_shell_submenu(root, Provider::Dropbox, null_mut()), None);
            assert_eq!(cloud_shell_submenu(root, Provider::ICloudDrive, null_mut()), None);
            assert_eq!(GetMenuItemCount(google), 1);
            DestroyMenu(root);
        }
    }

    #[test]
    fn cloud_link_popup_keeps_native_ids_and_rejects_ambiguous_or_disabled_verbs() {
        use cloud_folders::Provider;
        unsafe {
            let root = CreatePopupMenu();
            let apple = CreatePopupMenu();
            assert_ne!(AppendMenuW(apple, MF_STRING, 20, wide("&Udostępnij łącze\tU").as_ptr()), 0);
            assert_ne!(AppendMenuW(apple, MF_STRING | MF_GRAYED, 21, wide("Skopiuj link").as_ptr()), 0);
            assert_ne!(AppendMenuW(apple, MF_STRING, 22, wide("Kopiuj ścieżkę").as_ptr()), 0);
            assert_ne!(AppendMenuW(apple, MF_STRING, 32, wide("Zarządzaj udostępnianiem").as_ptr()), 0);
            assert_ne!(AppendMenuW(apple, MF_STRING, 33, wide("&Udostępnij…").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_POPUP | MF_STRING, apple as usize, wide("Udostępnij na iCloud Drive").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_STRING, 23, wide("Skopiuj link").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_STRING, 24, wide("Copy Dropbox link").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_STRING, 25, wide("Utwórz skrót").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_STRING, 26, wide("Udostępnij").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_STRING, 27, wide("Share with Dropbox").as_ptr()), 0);

            let apple_popup = cloud_link_popup(root, Provider::ICloudDrive, null_mut()).unwrap();
            assert_eq!(GetMenuItemCount(apple_popup), 4);
            assert_eq!(GetMenuItemID(apple_popup, 0), 33);
            assert_eq!(shell_menu_label(apple_popup, 0).as_deref(), Some("Udostępnij"));
            assert_eq!(GetMenuItemID(apple_popup, 1), 20);
            assert_eq!(shell_menu_label(apple_popup, 1).as_deref(), Some("Udostępnij łącze"));
            assert_eq!(GetMenuItemID(apple_popup, 3), PROVIDER_MENU_ID);
            DestroyMenu(apple_popup);

            let dropbox_popup = cloud_link_popup(root, Provider::Dropbox, null_mut()).unwrap();
            assert_eq!(GetMenuItemCount(dropbox_popup), 4);
            assert_eq!(GetMenuItemID(dropbox_popup, 0), 27);
            assert_eq!(GetMenuItemID(dropbox_popup, 1), 24);
            DestroyMenu(dropbox_popup);
            assert!(cloud_link_popup(root, Provider::OneDrive, null_mut()).is_none());
            assert!(cloud_link_popup(root, Provider::GoogleDrive, null_mut()).is_none());
            assert_eq!(cloud_copy_command(root, Provider::ICloudDrive, null_mut()), None);
            assert_ne!(AppendMenuW(apple, MF_STRING, 28, wide("&Kopiuj łącze").as_ptr()), 0);
            assert_eq!(cloud_copy_command(root, Provider::ICloudDrive, null_mut()), Some(28));
            assert_eq!(cloud_copy_command(root, Provider::OneDrive, null_mut()), None);
            assert_ne!(AppendMenuW(root, MF_STRING, 30, wide("Kopiuj łącze do OneDrive").as_ptr()), 0);
            assert_eq!(cloud_copy_command(root, Provider::OneDrive, null_mut()), Some(30));
            DestroyMenu(root);
        }
    }

    #[test]
    fn only_a_unique_enabled_dropbox_copy_command_runs_directly() {
        use cloud_folders::Provider;
        unsafe {
            let menu = CreatePopupMenu();
            assert_ne!(AppendMenuW(menu, MF_STRING, 20, wide("Udostępnij…").as_ptr()), 0);
            assert_ne!(AppendMenuW(menu, MF_STRING, 21, wide("Kopiuj łącze do Dropbox").as_ptr()), 0);
            assert_ne!(AppendMenuW(menu, MF_STRING | MF_GRAYED, 22, wide("Skopiuj łącze do Dropbox").as_ptr()), 0);
            assert_ne!(AppendMenuW(menu, MF_STRING, 23, wide("Kopiuj ścieżkę").as_ptr()), 0);
            assert_eq!(cloud_copy_command(menu, Provider::Dropbox, null_mut()), Some(21));
            assert_ne!(AppendMenuW(menu, MF_STRING, 24, wide("Copy Dropbox link").as_ptr()), 0);
            assert_eq!(cloud_copy_command(menu, Provider::Dropbox, null_mut()), None);
            DestroyMenu(menu);
        }
    }

    #[test]
    fn cloud_google_multiple_files_offer_only_native_offline_choices() {
        unsafe {
            let root = CreatePopupMenu();
            let offline = CreatePopupMenu();
            AppendMenuW(offline, MF_STRING, 31, wide("Element dostępny w trybie offline").as_ptr());
            AppendMenuW(offline, MF_STRING | MF_CHECKED, 32, wide("Tylko online").as_ptr());
            AppendMenuW(root, MF_POPUP, offline as usize, wide("Dostęp w trybie offline").as_ptr());
            AppendMenuW(root, MF_STRING, 33, wide("&Udostępnij").as_ptr());
            let popup = google_provider_commands(root).unwrap();
            assert_eq!(GetMenuItemCount(popup.menu), 2);
            assert_eq!(GetMenuItemID(popup.menu, 0), 31);
            assert_eq!(GetMenuItemID(popup.menu, 1), 32);
            assert_ne!(GetMenuState(popup.menu, 1, MF_BYPOSITION) & MF_CHECKED, 0);
            DestroyMenu(root);
        }
    }

    #[test]
    fn google_flat_commands_keep_clipboard_link_and_offline_submenu() {
        use cloud_folders::Provider;
        unsafe {
            let root = CreatePopupMenu();
            let offline = CreatePopupMenu();
            assert_ne!(AppendMenuW(offline, MF_STRING, 24, wide("Dostępny offline").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_STRING, 20, wide("Kopiuj link do schowka").as_ptr()), 0);
            assert!(cloud_link_popup(root, Provider::GoogleDrive, null_mut()).is_none());
            assert_eq!(cloud_copy_command(root, Provider::GoogleDrive, null_mut()), None);
            assert_ne!(AppendMenuW(root, MF_STRING, 21, wide("Udostępnij na Dysku Google").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_STRING, 22, wide("Otwórz na Dysku Google").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_STRING, 23, wide("Właściwości").as_ptr()), 0);
            assert_ne!(AppendMenuW(root, MF_POPUP | MF_STRING, offline as usize, wide("Dostęp w trybie offline").as_ptr()), 0);
            let links = cloud_link_popup(root, Provider::GoogleDrive, null_mut()).unwrap();
            assert_eq!(GetMenuItemID(links, 0), 20);
            assert_eq!(GetMenuItemID(links, 1), 21);
            DestroyMenu(links);
            let provider = google_provider_commands(root).unwrap();
            assert_eq!(GetMenuItemCount(provider.menu), 4);
            assert_eq!(GetMenuItemID(provider.menu, 0), 24);
            assert_eq!(GetMenuItemID(provider.menu, 1), 20);
            assert_eq!(GetMenuItemID(provider.menu, 2), 21);
            drop(provider);
            assert_eq!(GetMenuItemID(offline, 0), 24);
            assert_eq!(cloud_copy_command(root, Provider::GoogleDrive, null_mut()), Some(20));
            assert_eq!(cloud_copy_command(root, Provider::Dropbox, null_mut()), None);
            assert_ne!(AppendMenuW(root, MF_STRING | MF_GRAYED, 25, wide("Copy link to clipboard").as_ptr()), 0);
            assert_eq!(cloud_copy_command(root, Provider::GoogleDrive, null_mut()), Some(20));
            assert_ne!(AppendMenuW(root, MF_STRING, 26, wide("Copy Google Drive link").as_ptr()), 0);
            assert_eq!(cloud_copy_command(root, Provider::GoogleDrive, null_mut()), None);
            DestroyMenu(root);
        }
    }

    #[test]
    fn explorer_selections_require_one_common_windows_parent() {
        let paths = [PathBuf::from(r"D:\Próba, Eksplorator\Żółć.txt"), PathBuf::from(r"D:\Próba, Eksplorator\Folder")];
        assert_eq!(explorer_selection_parent(&paths), Some(Path::new(r"D:\Próba, Eksplorator")));
        assert!(explorer_selection_parent(&[]).is_none());
        assert!(explorer_selection_parent(&[PathBuf::from(r"D:\")]).is_none());
        assert!(explorer_selection_parent(&[paths[0].clone(), PathBuf::from(r"D:\Inny folder\Żółć.txt")]).is_none());
        assert!(explorer_selection_parent(&[PathBuf::from(r"a\plik.txt")]).is_none());
    }

    #[test]
    fn windows_share_prepares_the_selected_unicode_file_as_a_storage_item() {
        let _apartment = RuntimeApartment::initialize(RO_INIT_MULTITHREADED).unwrap();
        let folder = unique_temp_file_path("AmigaFmTests", "windows-share").unwrap();
        fs::create_dir(&folder).unwrap();
        let filename = "Zażółć gęślą jaźń.txt";
        let file = folder.join(filename);
        fs::write(&file, b"share test").unwrap();

        let data = DataPackage::new().unwrap();
        assert_eq!(
            set_share_file(&data, &HSTRING::from(file.as_os_str())).unwrap(),
            filename
        );
        let view = data.GetView().unwrap();
        let title = view.Properties().unwrap().Title().unwrap();
        let items = view.GetStorageItemsAsync().unwrap().join().unwrap();
        assert_eq!(title.to_string_lossy(), filename);
        assert_eq!(items.Size().unwrap(), 1);
        let item = items.GetAt(0).unwrap();
        assert_eq!(
            item.Path().unwrap().to_string_lossy(),
            file.as_os_str().to_string_lossy()
        );

        fs::remove_file(&file).unwrap();
        assert!(
            set_share_file(
                &DataPackage::new().unwrap(),
                &HSTRING::from(file.as_os_str())
            )
            .is_err()
        );
        fs::remove_dir(&folder).unwrap();
    }

    #[test]
    fn copied_path_lines_keep_unicode_unc_and_spaces() {
        let paths = [
            PathBuf::from(r"D:\Zażółć gęślą\notatka.md"),
            PathBuf::from(r"\\server\share\Załącznik.txt"),
        ];
        let text = path_lines(&paths);
        assert_eq!(text.last(), Some(&0));
        assert_eq!(
            String::from_utf16(&text[..text.len() - 1]).unwrap(),
            format!("{}\r\n{}", paths[0].display(), paths[1].display())
        );
    }
}
