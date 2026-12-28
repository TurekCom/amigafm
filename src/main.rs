#![cfg_attr(target_os = "windows", windows_subsystem = "windows")]
#![allow(unsafe_op_in_unsafe_fn)]

mod zero_key;
mod admin_launch;
mod application_update;
mod media_update;
mod downloads;
mod stream_player;
mod audio_clip;
mod audio_conversion;
mod audio_summary;
mod archive_edit;
mod archive_incoming;
mod archive_listing;
mod archive_move;
mod cloud_folders;
mod changed_files;
mod clipboard_files;
mod command_context;
mod command_picker;
mod document_conversion;
mod deferred_files;
mod document_preview;
mod document_window;
mod elevated_transfer;
mod error_text;
mod exe_details;
mod favorites;
mod file_apps;
mod file_creation;
mod file_details;
mod detail_order;
mod file_results;
mod failed_items;
mod file_undo;
mod legacy_word_preview;
mod media_window;
mod markdown_export;
mod name_jump;
mod numbered_choices;
mod nvda;
#[cfg(test)]
mod operation_tests;
#[cfg(test)]
mod dialog_tests;
mod panel_commands;
mod panel_filter;
mod panel_watch;
mod quick_filters;
mod panel_navigation;
mod partition_browser;
mod ext4_overlay;
mod partition_write;
#[cfg(test)]
mod partition_vhd_tests;
mod partition_reader;
mod partitions;
mod range_selection;
mod panel_sort;
mod pdf_export;
mod pdf_import;
mod pdf_links;
mod pdf_outline;
mod pdf_structure;
mod pdf_text_layout;
mod pdf_ocr;
mod preview_player;
mod progress_io;
mod ntfs_streams;
mod preferences;
mod recent_files;
mod remote_connections;
mod remote_edit;
mod indexed_recent;
mod free_space;
mod ftp_lookup;
mod image_conversion;
mod search_pattern;
mod recycle_bin;
mod settings_io;
mod sftp_sudo_transfer;
mod shortcut_bindings;
mod smb_login;
mod temp_cleanup;
mod transfer_destinations;
mod transfer_io;
mod transfer_merge;
mod transfer_preparation;
mod windows_actions;
mod worker_process;
mod wide_search;
use clipboard_files::{AppClipboardState, ClipboardEntry, ClipboardOperation, RemoteClipboardStaging};
use panel_sort::{EntryDate, PanelSort, SortBy};

use std::collections::{HashMap, HashSet, VecDeque};
use std::ffi::{OsStr, c_void};
use std::fs;
use std::io;
use std::io::{BufRead, BufReader, Read, Write};
use std::net::{Ipv4Addr, SocketAddr, TcpStream, ToSocketAddrs};
use std::os::windows::ffi::OsStrExt;
use std::os::windows::fs::MetadataExt;
use std::os::windows::io::AsRawHandle;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{Command, Output, Stdio};
use std::ptr::{null, null_mut};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{self, Receiver, Sender};
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

use libloading::Library;
use mdns_sd::{ServiceDaemon, ServiceEvent};
use name_jump::NameJump;
use netdev::get_interfaces;
use netdev::interface::state::OperState;
use nfs3_client::nfs3_types::mount::exports;
use nfs3_client::nfs3_types::nfs3::{self, Nfs3Option, filename3};
use nfs3_client::nfs3_types::rpc::{auth_unix, opaque_auth};
use nfs3_client::nfs3_types::xdr_codec::Opaque;
use nfs3_client::tokio::{TokioConnector, TokioIo};
use nfs3_client::{MountClient, Nfs3ConnectionBuilder, PortmapperClient};
use nvda::NvdaController;
use panel_commands::{Modifiers, PanelCommand};
use regex::Regex;
use remotefs::fs::{FileType as RemoteFileType, Metadata as RemoteMetadata, UnixPex};
use remotefs::{File as RemoteFile, RemoteFs};
use remotefs_ftp::FtpFs;
use remotefs_ssh::{NoCheckServerKey, RusshSession, SftpFs, SshKeyStorage, SshOpts};
use remotefs_webdav::WebDAVFs;
use reqwest::blocking::{Client as HttpClient, Response as HttpResponse};
use reqwest::header::{ACCEPT_ENCODING, CACHE_CONTROL, CONTENT_LENGTH, CONTENT_TYPE, USER_AGENT};
use reqwest::{Method, StatusCode};
use serde::{Deserialize, Serialize};
use tokio::net::TcpStream as TokioTcpStream;
use url::Url;
use windows_sys::Win32::Foundation::{
    CloseHandle, FILETIME, GetLastError, GlobalFree, HWND, LPARAM, LRESULT, LocalFree, RECT,
    SYSTEMTIME, WPARAM,
};
use windows_sys::Win32::Graphics::Gdi::{
    CLEARTYPE_QUALITY, CLIP_DEFAULT_PRECIS, COLOR_WINDOWFRAME, CreateFontW, CreateSolidBrush,
    DEFAULT_CHARSET, DEFAULT_PITCH, DeleteObject, FF_MODERN, FW_BOLD, GetStockObject, HBRUSH, HDC,
    HFONT, InvalidateRect, OUT_DEFAULT_PRECIS, SetBkColor, SetBkMode, SetTextColor, TRANSPARENT,
    UpdateWindow,
};
use windows_sys::Win32::NetworkManagement::NetManagement::{
    MAX_PREFERRED_LENGTH, NetApiBufferFree, NetServerEnum, SERVER_INFO_101, SV_TYPE_SERVER,
    SV_TYPE_SERVER_NT, SV_TYPE_SERVER_UNIX, SV_TYPE_WORKSTATION,
};
use windows_sys::Win32::Security::Cryptography::{
    CRYPT_INTEGER_BLOB, CRYPTPROTECT_UI_FORBIDDEN, CryptProtectData, CryptUnprotectData,
};
use windows_sys::Win32::Storage::FileSystem::{
    FILE_ATTRIBUTE_DIRECTORY, FileTimeToLocalFileTime, GetFileAttributesW, INVALID_FILE_ATTRIBUTES,
};
use windows_sys::Win32::System::Com::{
    CLSCTX_INPROC_SERVER, COINIT_APARTMENTTHREADED, COINIT_DISABLE_OLE1DDE, CoCreateInstance,
    CoInitializeEx, CoUninitialize, STGM_READ,
};
use windows_sys::Win32::System::DataExchange::{
    CloseClipboard, EmptyClipboard, GetClipboardSequenceNumber, OpenClipboard, SetClipboardData,
};
use windows_sys::Win32::System::LibraryLoader::GetModuleHandleW;
use windows_sys::Win32::System::Memory::{GMEM_MOVEABLE, GlobalAlloc, GlobalLock, GlobalUnlock};
use windows_sys::Win32::System::Threading::{GetExitCodeProcess, INFINITE, WaitForSingleObject};
use windows_sys::Win32::System::Time::FileTimeToSystemTime;
use windows_sys::Win32::UI::Controls::Dialogs::{
    GetOpenFileNameW, OFN_EXPLORER, OFN_FILEMUSTEXIST, OFN_HIDEREADONLY, OFN_NOCHANGEDIR,
    OFN_PATHMUSTEXIST, OPENFILENAMEW,
};
use windows_sys::Win32::UI::Controls::{
    EM_SETSEL, ICC_STANDARD_CLASSES, INITCOMMONCONTROLSEX, InitCommonControlsEx,
};
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
    EnableWindow, GetFocus, GetKeyState, SetFocus, VK_APPS, VK_CONTROL, VK_F10, VK_LMENU, VK_MENU,
    VK_RMENU, VK_SHIFT,
};
use windows_sys::Win32::UI::Shell::Common::ITEMIDLIST;
use windows_sys::Win32::UI::Shell::{
    CMF_CANRENAME, CMF_EXPLORE, CMF_NORMAL, CMINVOKECOMMANDINFO, DefSubclassProc,
    RemoveWindowSubclass, SEE_MASK_NOCLOSEPROCESS, SHBindToParent, SHELLEXECUTEINFOW,
    SHOP_FILEPATH, SHObjectProperties, SLGP_UNCPRIORITY,
    SetCurrentProcessExplicitAppUserModelID, SetWindowSubclass, ShellExecuteExW,
    ShellLink,
};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, BS_DEFPUSHBUTTON, BS_PUSHBUTTON, CB_ADDSTRING, CB_GETCURSEL, CB_GETDROPPEDSTATE,
    CB_SETCURSEL, CBN_DROPDOWN, CBN_SELCHANGE, CBS_DROPDOWNLIST, CS_HREDRAW, CS_VREDRAW, CW_USEDEFAULT,
    CreateMenu, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu, DestroyWindow,
    DispatchMessageW, DrawMenuBar, ES_AUTOHSCROLL, GA_ROOTOWNER, GWLP_USERDATA, GetAncestor, GetClassNameW,
    GetClientRect, GetDlgCtrlID, GetForegroundWindow, GetMenu, GetMessageW, GetWindowLongPtrW, GetWindowRect,
    GetWindowTextLengthW, GetWindowTextW, HMENU, IDC_ARROW, IDI_APPLICATION, IsDialogMessageW, IsWindowVisible,
    KillTimer, LB_ADDSTRING, LB_GETCURSEL, LB_RESETCONTENT, LB_SETCURSEL, LB_SETTOPINDEX,
    LBN_DBLCLK, LBN_SELCHANGE, LBN_SETFOCUS, LBS_NOTIFY, LoadCursorW, LoadIconW, MB_ICONERROR,
    MB_OK, MF_CHECKED, MF_POPUP, MF_SEPARATOR, MF_STRING, MF_UNCHECKED, MSG, MessageBoxW,
    MoveWindow, PostMessageW, PostQuitMessage, RegisterClassExW, SW_HIDE, SW_MAXIMIZE, SW_SHOW,
    SendMessageW, SetMenu, SetTimer, SetWindowLongPtrW, SetWindowTextW, ShowWindow, TPM_LEFTALIGN,
    TPM_RETURNCMD, TPM_RIGHTBUTTON, TPM_TOPALIGN, TrackPopupMenu, TrackPopupMenuEx,
    TranslateMessage, WM_APP, WM_CHAR, WM_CLOSE, WM_COMMAND, WM_CREATE, WM_CTLCOLOREDIT,
    WM_CTLCOLORLISTBOX, WM_CTLCOLORSTATIC, WM_DESTROY, WM_GETDLGCODE, WM_KEYDOWN, WM_NCCREATE,
    WM_NCDESTROY, WM_SETFOCUS, WM_SIZE, WNDCLASSEXW, WS_BORDER, WS_CAPTION, WS_CHILD,
    WS_CLIPCHILDREN, WS_CLIPSIBLINGS, WS_EX_CLIENTEDGE, WS_EX_CONTROLPARENT, WS_EX_DLGMODALFRAME,
    WS_OVERLAPPEDWINDOW, WS_SYSMENU, WS_TABSTOP, WS_VISIBLE, WS_VSCROLL,
};
use windows_sys::core::GUID;

const IDC_LEFT_LABEL: i32 = 1001;
const IDC_RIGHT_LABEL: i32 = 1002;
const IDC_LEFT_LIST: i32 = 1101;
const IDC_RIGHT_LIST: i32 = 1102;
const IDC_STATUS: i32 = 1201;
const IDC_FILTER_LEFT: i32 = 1210;
const IDC_FILTER_RIGHT: i32 = IDC_FILTER_LEFT + 1;

const IDM_RENAME: u16 = 2001;
const IDM_COPY: u16 = 2002;
const IDM_MOVE: u16 = 2003;
const IDM_NEW_FOLDER: u16 = 2004;
const IDM_DELETE: u16 = 2005;
const IDM_REFRESH: u16 = 2006;
const IDM_QUIT: u16 = 2007;
const IDM_ADMIN_APP: u16 = 2193;
const IDM_ADMIN_PROGRAM: u16 = 2194;
const IDM_MARK_ALL: u16 = 2008;
const IDM_OPTIONS: u16 = 2009;
const IDM_ABOUT: u16 = 2010;
const IDM_PROPERTIES: u16 = 2011;
const IDM_PERMISSIONS: u16 = 2012;
const IDM_VIEW_SIZE: u16 = 2013;
const IDM_VIEW_TYPE: u16 = 2014;
const IDM_VIEW_CREATED: u16 = 2015;
const IDM_VIEW_MODIFIED: u16 = 2016;
const IDM_SYSTEM_CONTEXT: u16 = 2017;
const IDM_SEARCH: u16 = 2018;
const IDM_UNMARK_ALL: u16 = 2019;
const IDM_INVERT_MARKS: u16 = 2020;
const IDM_MARK_EXTENSION: u16 = 2021;
const IDM_MARK_NAME: u16 = 2022;
const IDM_ADD_TO_FAVORITES: u16 = 2023;
const IDM_ADD_NETWORK_CONNECTION: u16 = 2024;
const IDM_DISCOVER_NETWORK_SERVERS: u16 = 2025;
const IDM_EDIT_NETWORK_CONNECTION: u16 = 2026;
const IDM_REMOVE_NETWORK_CONNECTION: u16 = 2027;
const IDM_EXTRACT_HERE: u16 = 2028;
const IDM_EXTRACT_TO_FOLDER: u16 = 2029;
const IDM_EXTRACT_TO_OTHER_PANEL: u16 = 2030;
const IDM_CREATE_ARCHIVE: u16 = 2031;
const IDM_JOIN_SPLIT_ARCHIVE: u16 = 2032;
const JOIN_SPLIT_ARCHIVE_LABEL: &str = "Połącz podzielone archiwum";
const JOIN_SPLIT_ARCHIVE_DESCRIPTION: &str =
    "Zaznacz części spacją i podaj wolną nazwę. Escape anuluje łączenie.";
const IDM_CHECKSUM_CREATE: u16 = 2033;
const IDM_CHECKSUM_VERIFY: u16 = 2034;
const CHECKSUM_CREATE_LABEL: &str = "Utwórz sumę kontrolną SHA-256";
const CHECKSUM_VERIFY_LABEL: &str = "Sprawdź sumę kontrolną SHA-256";
const IDM_MEDIA_PREVIEW: u16 = 2035;
const IDM_TERMINAL: u16 = 2036;
const IDM_FOLDERS_FIRST: u16 = 2037;
const IDM_KEYBOARD_HELP: u16 = 2038;
const IDM_SHORTCUT_LIST: u16 = 2039;
const IDM_SORT_FIRST: u16 = 2040;
const IDM_COMMAND_PALETTE: u16 = 2050;
const IDM_PANEL_FILTER: u16 = 2051;
const IDM_FAVORITES: u16 = 2052;
const IDM_TOGGLE_FAVORITE: u16 = 2053;
const IDM_ADD_CURRENT_FOLDER: u16 = 2054;
const IDM_FAVORITE_OPEN_DIRECTLY: u16 = 2055;
const IDM_GO_TO_PATH: u16 = 2056;
const IDM_LEFT_DRIVES: u16 = 2057;
const IDM_RIGHT_DRIVES: u16 = 2058;
const IDM_HISTORY_BACK: u16 = 2059;
const IDM_HISTORY_FORWARD: u16 = 2060;
const IDM_FILE_PREVIEW: u16 = 2061;
const IDM_EDIT_FILE: u16 = 2062;
const IDM_NEW_TEXT_FILE: u16 = 2063;
const IDM_FILE_APPS: u16 = 2064;
const IDM_QUICK_FILE_APP: u16 = 2065;
const IDM_WINDOWS_OPEN_WITH: u16 = 2066;
const IDM_CHECK_UPDATE: u16 = 2067;
const IDM_MEDIA_UPDATE: u16 = 2197;
const IDM_DOWNLOAD_LINK: u16 = 2198;
const IDM_DOWNLOAD_MEDIA: u16 = 2199;
const IDM_COPY_PATH: u16 = 2068;
const IDM_WINDOWS_SHARE: u16 = 2069;
const IDM_PASTE_TO_FOLDER: u16 = 2070;
const IDM_COPY_TO_FOLDER: u16 = 2071;
const IDM_MOVE_TO_FOLDER: u16 = 2072;
const IDM_DELETE_PERMANENTLY: u16 = 2073;
const IDM_FILE_DETAILS: u16 = 2074;
const IDM_RECENT_FILES: u16 = 2075;
const IDM_CHANGED_FILES: u16 = 2076;
const IDM_SAVED_SEARCHES: u16 = 2078;
const IDM_SAVE_SEARCH: u16 = 2195;
const IDM_SEARCH_DETAILS: u16 = 2196;
const IDM_PREVIOUS_SAME_EXTENSION: u16 = 2080;
const IDM_NEXT_SAME_EXTENSION: u16 = 2081;
const IDM_BACKGROUND_AUDIO_FIRST: u16 = 2082;
const IDM_CONVERT_DOCUMENT: u16 = 2089;
const IDM_QUICK_FILTERS: u16 = 2090;
const IDM_CLEAR_PANEL_FILTER: u16 = 2091;
const IDM_READ_CONTAINING_FOLDER: u16 = 2092;
const IDM_OPEN_SELECTED: u16 = 2094;
const IDM_WEBDAV_COPIES: u16 = 2095;
const IDM_GO_TO_DOCUMENTS: u16 = 2096;
const IDM_GO_TO_DOWNLOADS: u16 = 2097;
const IDM_FILE_DATES: u16 = 2098;
const IDM_SORT_EXTENSION: u16 = 2099;
const IDM_SORT_TOGGLE_FIRST: u16 = 2101;
const IDM_UNDO_FILE_OPERATION: u16 = 2107;
const IDM_GO_TO_ONEDRIVE: u16 = 2108;
const IDM_GO_TO_GOOGLE_DRIVE: u16 = 2109;
const IDM_GO_TO_ICLOUD_DRIVE: u16 = 2110;
const IDM_CONFIGURE_CLOUD_FOLDERS: u16 = 2111;
const IDM_GO_TO_DROPBOX: u16 = 2112;
const IDM_COPY_TO_ICLOUD: u16 = 2113;
const IDM_COPY_TO_GOOGLE: u16 = 2114;
const IDM_COPY_TO_DROPBOX: u16 = 2115;
const IDM_COPY_TO_ONEDRIVE: u16 = 2116;
const IDM_MOVE_TO_CLOUD_FIRST: u16 = 2117;
const IDM_CLOUD_WINDOWS_FIRST: u16 = 2121;
const IDM_GO_TO_PROFILE: u16 = 2125;
const IDM_DEFER_FILES: u16 = 2126;
const IDM_DEFERRED_FILES: u16 = 2127;
const IDM_REVEAL_IN_EXPLORER: u16 = 2128;
const IDM_CLOUD_LINKS: u16 = 2129;
const IDM_EXTEND_SELECTION_UP: u16 = 2130;
const IDM_EXTEND_SELECTION_DOWN: u16 = 2131;
const IDM_EXTEND_TO_FIRST: u16 = 2132;
const IDM_EXTEND_TO_LAST: u16 = 2133;
const IDM_PREVIOUS_MARKED: u16 = 2134;
const IDM_NEXT_MARKED: u16 = 2135;
const IDM_EXPORT_SETTINGS: u16 = 2191;
const IDM_IMPORT_SETTINGS: u16 = 2192;

const ID_DIALOG_EDIT: i32 = 3001;
const ID_DIALOG_OK: i32 = 3002;
const ID_DIALOG_CANCEL: i32 = 3003;
const ID_DIALOG_INFO: i32 = 3004;
const ID_DIALOG_YES: i32 = 3005;
const ID_DIALOG_NO: i32 = 3006;
const ID_DIALOG_REPLACE: i32 = 3007;
const ID_DIALOG_SKIP: i32 = 3008;
const ID_DIALOG_KEEP_BOTH: i32 = 3085;
const ID_DIALOG_CONFLICT_ALL: i32 = 3698;
const ID_DIALOG_MERGE: i32 = 3699;
const ID_DIALOG_SEARCH_LOCAL: i32 = 3009;
const ID_DIALOG_SEARCH_RECURSIVE: i32 = 3010;
const ID_DIALOG_SEARCH_SCOPE: i32 = 3086;
const ID_DIALOG_SEARCH_HISTORY: i32 = 3087;
const ID_DIALOG_SAVED_SEARCHES: i32 = 3088;
const ID_NET_PROTOCOL: i32 = 3011;
const ID_NET_HOST: i32 = 3017;
const ID_NET_USERNAME: i32 = 3018;
const ID_NET_PASSWORD: i32 = 3019;
const ID_NET_SSH_KEY: i32 = 3020;
const ID_NET_DIRECTORY: i32 = 3021;
const ID_NET_DISPLAY_NAME: i32 = 3022;
const ID_NET_ANONYMOUS: i32 = 3023;
const ID_NET_DISCOVERY_LIST: i32 = 3024;
const ID_NET_DISCOVERY_ADD: i32 = 3025;
const ID_NET_SSH_KEY_BROWSE: i32 = 3026;
const ID_ARCHIVE_TYPE: i32 = 3030;
const ID_ARCHIVE_NAME: i32 = 3031;
const ID_ARCHIVE_LEVEL: i32 = 3032;
const ID_ARCHIVE_ENCRYPTED: i32 = 3033;
const ID_ARCHIVE_ENCRYPTION: i32 = 3034;
const ID_ARCHIVE_PASSWORD: i32 = 3035;
const ID_ARCHIVE_VOLUME: i32 = 3036;
const ID_PERM_MODE: i32 = 3040;
const ID_PERM_OWNER: i32 = 3041;
const ID_PERM_RECURSIVE: i32 = 3042;
const ID_PERM_OWNER_READ: i32 = 3043;
const ID_PERM_OWNER_WRITE: i32 = 3044;
const ID_PERM_OWNER_EXECUTE: i32 = 3045;
const ID_PERM_GROUP_READ: i32 = 3046;
const ID_PERM_GROUP_WRITE: i32 = 3047;
const ID_PERM_GROUP_EXECUTE: i32 = 3048;
const ID_PERM_OTHER_READ: i32 = 3049;
const ID_PERM_OTHER_WRITE: i32 = 3050;
const ID_PERM_OTHER_EXECUTE: i32 = 3051;

const WM_PANEL_ACTION: u32 = WM_APP + 1;
const WM_PANEL_NAME_JUMP: u32 = WM_APP + 2;
const WM_PANEL_LOAD_EVENT: u32 = WM_APP + 3;
const WM_PROGRESS_EVENT: u32 = WM_APP + 4;
const WM_PROGRESS_NAVIGATE: u32 = WM_APP + 5;
const WM_DIALOG_NAVIGATE: u32 = WM_APP + 6;
const WM_MEDIA_PREVIEW_EVENT: u32 = WM_APP + 8;
const WM_FINISH_PANEL_FILTER: u32 = WM_APP + 9;
const WM_UPDATE_EVENT: u32 = WM_APP + 10;
const WM_SHARE_PREPARED: u32 = WM_APP + 11;
const WM_OPEN_WITH_FINISHED: u32 = WM_APP + 12;
const WM_UPDATE_PANEL_FILTER: u32 = WM_APP + 13;
const WM_REMOTE_EDIT_EVENT: u32 = WM_APP + 14;
const PROGRESS_SHOW_TIMER: usize = 1;
const PROGRESS_OPEN_DELAY_MS: u32 = 700;
// An outcome is heard before a slow listing arrives and must not be repeated then.
const RESULT_SPEECH_LIMIT: Duration = Duration::from_secs(3);
const RESULT_SPEECH_PER_CHAR: Duration = Duration::from_millis(60);
const WM_CUT_MSG: u32 = 0x0300;
const WM_COPY_MSG: u32 = 0x0301;
const WM_PASTE_MSG: u32 = 0x0302;

const MAIN_CLASS: &str = "AmigaFmNativeMain";
const APP_DISPLAY_NAME: &str = match option_env!("AMIGAFM_BUILD_LABEL") {
    Some(name) => name,
    None => "Amiga FM",
};
const INPUT_DIALOG_CLASS: &str = "AmigaFmNativeInputDialog";
const SEARCH_DIALOG_CLASS: &str = "AmigaFmNativeSearchDialog";
const OPERATION_PROMPT_DIALOG_CLASS: &str = "AmigaFmNativeOperationPrompt";
const PROGRESS_DIALOG_CLASS: &str = "AmigaFmNativeProgressDialog";
const NETWORK_DIALOG_CLASS: &str = "AmigaFmNativeNetworkDialog";
const ADD_NETWORK_CONNECTION_LABEL: &str = "Dodaj połączenie sieciowe";
const EDIT_NETWORK_CONNECTION_LABEL: &str = "Edytuj połączenie sieciowe";
const DISCOVERY_DIALOG_CLASS: &str = "AmigaFmNativeDiscoveryDialog";
const ARCHIVE_CREATE_DIALOG_CLASS: &str = "AmigaFmNativeArchiveCreateDialog";
const SFTP_PERMISSIONS_DIALOG_CLASS: &str = "AmigaFmNativeSftpPermissionsDialog";

const BLACK: u32 = rgb(0, 0, 0);
const YELLOW: u32 = rgb(255, 220, 0);
const PANEL_LOAD_CHUNK_SIZE: usize = 500;
const DISCOVERY_CONCURRENCY: usize = 24;
const DISCOVERY_CACHE_TTL: Duration = Duration::from_secs(300);
const DISCOVERY_MAX_HOSTS_PER_INTERFACE: usize = 254;
const DISCOVERY_CONNECT_TIMEOUT: Duration = Duration::from_millis(850);
const DISCOVERY_IO_TIMEOUT: Duration = Duration::from_millis(900);
const FTP_IO_TIMEOUT: Duration = Duration::from_secs(30);
// The SSH library closes a session that receives no data for this long.
const SSH_IDLE_LIMIT: Duration = Duration::from_secs(12);
// Commands such as cp or rm print nothing until they finish.
const SSH_COMMAND_LIMIT: Duration = Duration::from_secs(10 * 60);
const MDNS_DISCOVERY_TIMEOUT: Duration = Duration::from_secs(3);
const SMB_SHARE_ENUM_TIMEOUT: Duration = Duration::from_secs(2);
const DISCOVERY_MIN_RESULTS_BEFORE_FALLBACK: usize = 2;
const BS_AUTOCHECKBOX: u32 = 0x00000003;
const ES_PASSWORD: u32 = 0x00000020;
const SINGLE_LINE_DIALOG_EDIT_STYLE: u32 =
    WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_BORDER | ES_AUTOHSCROLL as u32;
const BM_GETCHECK: u32 = 0x00F0;
const BM_SETCHECK: u32 = 0x00F1;
const BST_CHECKED: usize = 1;
const WS_GROUP_STYLE: u32 = 0x00020000;
const CREATE_NO_WINDOW_FLAG: u32 = 0x08000000;

const fn rgb(r: u8, g: u8, b: u8) -> u32 {
    (r as u32) | ((g as u32) << 8) | ((b as u32) << 16)
}

#[derive(Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
struct ViewOptions {
    show_size: bool,
    show_type: bool,
    show_created: bool,
    show_modified: bool,
    show_hidden: bool,
    auto_refresh_local: bool,
    omit_application_folders_from_recent: bool,
    announce_panel_switches: bool,
    speak_mark_changes: bool,
    braille_mark_changes: bool,
    announce_history_views: bool,
    announce_extra_actions: bool,
    announce_collection_folder: bool,
    announce_collection_details: bool,
    announce_folder_item_count: bool,
    count_folder_text: bool,
    reading: detail_order::Reading,
    confirm_numbered_choice_with_enter: bool,
    confirm_recycle: bool,
    confirm_permanent_delete: bool,
    audio_autoplay: bool,
    text_resume: bool,
    audio_resume: bool,
    audio_announcements: bool,
    open_pdf_text_in_preview: bool,
    open_new_text_file: bool,
    sort: PanelSort,
}

impl Default for ViewOptions {
    fn default() -> Self {
        Self {
            show_size: false,
            show_type: false,
            show_created: false,
            show_modified: false,
            show_hidden: false,
            auto_refresh_local: true,
            omit_application_folders_from_recent: true,
            announce_panel_switches: true,
            speak_mark_changes: true,
            braille_mark_changes: false,
            announce_history_views: true,
            announce_extra_actions: false,
            announce_collection_folder: false,
            announce_collection_details: false,
            announce_folder_item_count: false,
            count_folder_text: true,
            reading: detail_order::Reading::default(),
            confirm_numbered_choice_with_enter: false,
            confirm_recycle: true,
            confirm_permanent_delete: true,
            audio_autoplay: false,
            text_resume: false,
            audio_resume: false,
            audio_announcements: false,
            open_pdf_text_in_preview: false,
            open_new_text_file: true,
            sort: PanelSort::default(),
        }
    }
}

#[derive(Clone, Debug, PartialEq, Eq)]
enum PanelLocation {
    Media(Arc<downloads::Results>),
    Filesystem(PathBuf),
    PartitionList(partition_browser::List),
    Partition(partition_browser::Location),
    Remote(RemoteLocation),
    Archive(ArchiveLocation),
    Drives,
    NetworkResources,
    FavoriteDirectories,
    FavoriteFiles,
}

impl PanelLocation {
    fn can_sort(&self) -> bool {
        !matches!(self, Self::Drives | Self::NetworkResources | Self::PartitionList(_) | Self::Media(_))
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum EntryKind {
    Loading,
    SearchLoading,
    SearchEmpty,
    EmptyFolder,
    GoToDrives,
    Partitions,
    PartitionTarget,
    NetworkResource,
    FavoritesRoot,
    Parent,
    Directory,
    File,
    Drive,
    NetworkPlaceholder,
}

#[derive(Clone)]
struct PanelEntry {
    name: String,
    path: Option<PathBuf>,
    link_target: Option<PathBuf>,
    // Boxed: only saved connections have one, and every file row pays for its size.
    network_resource: Option<Box<NetworkResource>>,
    partition_row: Option<Arc<partition_browser::Row>>,
    partition_target: Option<Arc<partition_browser::Target>>,
    kind: EntryKind,
    size_bytes: Option<u64>,
    type_label: Option<String>,
    created_label: Option<EntryDate>,
    modified_label: Option<EntryDate>,
}

use wide_search::SearchState;

#[derive(Clone, Debug, PartialEq, Eq)]
struct ArchiveLocation {
    archive_path: PathBuf,
    inside_path: PathBuf,
}

impl ArchiveLocation {
    fn root(archive_path: PathBuf) -> Self {
        Self {
            archive_path,
            inside_path: PathBuf::new(),
        }
    }
}

#[derive(Clone, Debug, PartialEq, Eq)]
struct RemoteLocation {
    resource: NetworkResource,
    original_resource: NetworkResource,
    path: PathBuf,
    sftp_privilege_mode: SftpPrivilegeMode,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
enum SftpPrivilegeMode {
    #[default]
    Normal,
    Root,
    Sudo,
}

impl RemoteLocation {
    fn uses_sftp_sudo(&self) -> bool {
        self.resource.protocol == NetworkProtocol::Sftp
            && self.sftp_privilege_mode == SftpPrivilegeMode::Sudo
    }

    fn uses_sftp_root(&self) -> bool {
        self.resource.protocol == NetworkProtocol::Sftp
            && self.sftp_privilege_mode == SftpPrivilegeMode::Root
    }

    fn downgraded_sftp_location(&self, path: PathBuf) -> RemoteLocation {
        RemoteLocation {
            resource: self.original_resource.clone(),
            original_resource: self.original_resource.clone(),
            path,
            sftp_privilege_mode: SftpPrivilegeMode::Normal,
        }
    }
}

#[derive(Clone, Default)]
struct AppSettings {
    view_options: ViewOptions,
    favorites: favorites::Favorites,
    file_applications: file_apps::Rules,
    file_application_groups: file_apps::ExtensionGroups,
    keyboard_shortcuts: shortcut_bindings::Bindings,
    check_updates_on_start: bool,
    disable_media_updates: bool,
    progress_speech: progress_io::ProgressSpeech,
    recent_transfer_destinations: Vec<transfer_destinations::SavedTransferUse>,
    recent_files: recent_files::RecentFiles,
    deferred_files: deferred_files::DeferredFiles,
    excluded_recent_folders: indexed_recent::ExcludedFolders,
    audio_positions: Vec<media_window::SavedPosition>,
    quick_filters: quick_filters::Slots,
    search_library: wide_search::SearchLibrary,
    assigned_cloud_folders: cloud_folders::AssignedFolders,
    network_resources: Vec<NetworkResource>,
    discovery_cache: DiscoveryCache,
    left_panel_location: Option<PanelLocation>,
    right_panel_location: Option<PanelLocation>,
}

#[derive(Default, Serialize, Deserialize)]
#[serde(default)]
struct PersistedAppSettings {
    view_options: ViewOptions,
    favorite_directories: Vec<PathBuf>,
    favorite_files: Vec<PathBuf>,
    favorite_options: favorites::FavoriteOptions,
    file_applications: file_apps::Rules,
    file_application_groups: file_apps::ExtensionGroups,
    keyboard_shortcuts: shortcut_bindings::Bindings,
    keyboard_shortcuts_version: u32,
    check_updates_on_start: bool,
    disable_media_updates: bool,
    progress_speech: progress_io::ProgressSpeech,
    recent_transfer_folders: Vec<PathBuf>,
    #[serde(skip_serializing_if = "Option::is_none")]
    recent_transfer_destinations: Option<Vec<transfer_destinations::SavedTransferUse>>,
    #[serde(skip_serializing_if = "recent_files::RecentFiles::is_empty")]
    recent_files: recent_files::RecentFiles,
    #[serde(skip_serializing_if = "deferred_files::DeferredFiles::is_empty")]
    deferred_files: deferred_files::DeferredFiles,
    #[serde(skip_serializing_if = "indexed_recent::ExcludedFolders::is_empty")]
    excluded_recent_folders: indexed_recent::ExcludedFolders,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    audio_positions: Vec<media_window::SavedPosition>,
    quick_filters: quick_filters::Slots,
    #[serde(skip_serializing_if = "wide_search::SearchLibrary::is_empty")]
    search_library: wide_search::SearchLibrary,
    #[serde(skip_serializing_if = "cloud_folders::AssignedFolders::is_empty")]
    assigned_cloud_folders: cloud_folders::AssignedFolders,
    network_resources: Vec<PersistedNetworkResource>,
    #[serde(skip_serializing)]
    webdav_paths_decoded: bool,
    discovery_cache: Vec<PersistedDiscoveryCacheEntry>,
    left_panel_location: Option<PersistedPanelLocation>,
    right_panel_location: Option<PersistedPanelLocation>,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "snake_case")]
enum PersistedPanelLocation {
    Drives,
    NetworkResources,
    FavoriteDirectories,
    FavoriteFiles,
    Filesystem {
        path: PathBuf,
    },
    Remote {
        resource: PersistedNetworkResource,
        path: PathBuf,
    },
    Archive {
        archive_path: PathBuf,
        inside_path: PathBuf,
    },
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
enum NetworkProtocol {
    Sftp,
    Ftp,
    Ftps,
    Nfs,
    WebDav,
    Http,
    Https,
    Smb,
}

impl Default for NetworkProtocol {
    fn default() -> Self {
        Self::Smb
    }
}

impl NetworkProtocol {
    const ALL: [Self; 8] = [
        Self::Sftp,
        Self::Ftp,
        Self::Ftps,
        Self::Nfs,
        Self::WebDav,
        Self::Http,
        Self::Https,
        Self::Smb,
    ];

    const fn label(self) -> &'static str {
        match self {
            Self::Sftp => "SFTP",
            Self::Ftp => "FTP",
            Self::Ftps => "FTPS",
            Self::Nfs => "NFS",
            Self::WebDav => "WebDAV",
            Self::Http => "HTTP",
            Self::Https => "HTTPS",
            Self::Smb => "SMB",
        }
    }

    const fn inferred_type_label(self) -> &'static str {
        match self {
            Self::Sftp => "zasób SFTP",
            Self::Ftp => "zasób FTP",
            Self::Ftps => "zasób FTPS",
            Self::Nfs => "zasób NFS",
            Self::WebDav => "zasób WebDAV",
            Self::Http => "zasób HTTP tylko do odczytu",
            Self::Https => "zasób HTTPS tylko do odczytu",
            Self::Smb => "zasób SMB",
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
struct NetworkResource {
    profile_id: String,
    protocol: NetworkProtocol,
    host: String,
    username: String,
    password: String,
    root_password: String,
    sudo_password: String,
    ssh_key: String,
    default_directory: String,
    display_name: String,
    anonymous: bool,
}

struct FixedSshKeyStorage {
    path: PathBuf,
}

impl SshKeyStorage for FixedSshKeyStorage {
    fn resolve(&self, _host: &str, _username: &str) -> Option<PathBuf> {
        Some(self.path.clone())
    }
}

enum RemoteClient {
    Ftp(FtpFs),
    Sftp(SftpFs<RusshSession<NoCheckServerKey>>),
    WebDav(WebDAVFs, HttpSession),
    Http(HttpSession),
    Nfs(NfsSession),
}

type NfsConnection = nfs3_client::Nfs3Connection<TokioIo<TokioTcpStream>>;

struct NfsSession {
    runtime: Arc<tokio::runtime::Runtime>,
    connection: Option<NfsConnection>,
    resource: NetworkResource,
}

impl NfsSession {
    fn new(resource: NetworkResource) -> io::Result<Self> {
        let runtime = Arc::new(
            tokio::runtime::Builder::new_current_thread()
                .enable_all()
                .build()
                .map_err(|error| io::Error::other(error.to_string()))?,
        );
        let mut session = Self {
            runtime,
            connection: None,
            resource,
        };
        session.connect()?;
        Ok(session)
    }

    fn connect(&mut self) -> io::Result<()> {
        if self.connection.is_some() {
            return Ok(());
        }
        let (host, portmapper_port) = parse_host_and_port(&self.resource.host, 111);
        if host.is_empty() {
            return Err(io::Error::other("brak hosta połączenia"));
        }
        let resolved_host = resolve_nfs_host(&host)?;
        let requested_mount_path = normalize_nfs_mount_path(&self.resource.default_directory);
        let exports = list_nfs_exports(&resolved_host, portmapper_port).unwrap_or_default();
        let mount_path = if !self.resource.default_directory.trim().is_empty() {
            exports
                .iter()
                .find(|export| export.eq_ignore_ascii_case(&requested_mount_path))
                .cloned()
                .unwrap_or(requested_mount_path)
        } else if exports.iter().any(|export| export == "/") {
            "/".to_string()
        } else if exports.len() == 1 {
            exports[0].clone()
        } else if !exports.is_empty() {
            return Err(io::Error::other(format!(
                "podaj eksport NFS, dostępne eksporty: {}",
                format_nfs_exports(&exports)
            )));
        } else {
            requested_mount_path
        };
        let credential = nfs_auth_credential();
        let connection = self
            .runtime
            .block_on(async {
                Nfs3ConnectionBuilder::new(TokioConnector, resolved_host, mount_path)
                    .portmapper_port(portmapper_port)
                    .credential(credential)
                    .mount()
                    .await
            })
            .map_err(nfs_error_to_io)?;
        self.connection = Some(connection);
        Ok(())
    }

    fn disconnect(&mut self) {
        if let Some(connection) = self.connection.take() {
            let _ = self
                .runtime
                .block_on(connection.unmount())
                .map_err(nfs_error_to_io);
        }
    }

    fn list_dir(&mut self, path: &Path) -> io::Result<Vec<RemoteFile>> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime.block_on(nfs_list_dir(connection, path))
    }

    fn stat(&mut self, path: &Path) -> io::Result<RemoteFile> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime.block_on(nfs_stat(connection, path))
    }

    fn exists(&mut self, path: &Path) -> io::Result<bool> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime.block_on(nfs_exists(connection, path))
    }

    fn create_dir(&mut self, path: &Path) -> io::Result<()> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime.block_on(nfs_create_dir(connection, path))
    }

    fn rename(&mut self, src: &Path, dest: &Path) -> io::Result<()> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime.block_on(nfs_rename(connection, src, dest))
    }

    fn remove_file(&mut self, path: &Path) -> io::Result<()> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime.block_on(nfs_remove_file(connection, path))
    }

    fn remove_dir(&mut self, path: &Path) -> io::Result<()> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime.block_on(nfs_remove_dir(connection, path))
    }

    fn download_to(&mut self, src: &Path, mut dest: Box<dyn Write + Send>) -> io::Result<u64> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime
            .block_on(nfs_download_file(connection, src, &mut dest, None))
    }

    fn create_file(
        &mut self,
        path: &Path,
        metadata: &RemoteMetadata,
        mut reader: Box<dyn Read + Send>,
    ) -> io::Result<u64> {
        self.connect()?;
        let connection = self
            .connection
            .as_mut()
            .ok_or_else(|| io::Error::other("brak połączenia NFS"))?;
        self.runtime.block_on(nfs_upload_file(
            connection,
            path,
            metadata.size,
            &mut reader,
            None,
        ))
    }
}

struct HttpSession {
    resource: NetworkResource,
    client: HttpClient,
    base_url: Url,
}

impl HttpSession {
    fn new(resource: NetworkResource) -> io::Result<Self> {
        let client = HttpClient::builder()
            .timeout(Duration::from_secs(45))
            .build()
            .map_err(reqwest_error_to_io)?;
        let base_url = normalize_http_base_url(&resource)?;
        Ok(Self {
            resource,
            client,
            base_url,
        })
    }

    fn connect(&mut self) -> io::Result<()> {
        Ok(())
    }

    fn disconnect(&mut self) {}

    fn request_builder(&self, method: Method, url: Url) -> reqwest::blocking::RequestBuilder {
        let mut request = self
            .client
            .request(method, url)
            .header(USER_AGENT, "AmigaFM/0.1");
        if !self.resource.anonymous
            && (!self.resource.username.trim().is_empty() || !self.resource.password.is_empty())
        {
            request = request.basic_auth(
                self.resource.username.trim().to_string(),
                Some(self.resource.password.clone()),
            );
        }
        request
    }

    fn request(&self, method: Method, url: Url) -> io::Result<HttpResponse> {
        let response = self
            .request_builder(method, url)
            .send()
            .map_err(reqwest_error_to_io)?;
        ensure_http_success(response)
    }

    fn put(&self, path: &Path, size: u64, reader: Box<dyn Read + Send>) -> io::Result<u64> {
        let url = self.url_for_path(path, false)?;
        let response = self
            .request_builder(Method::PUT, url.clone())
            .body(reqwest::blocking::Body::sized(reader, size))
            .send()
            .map_err(reqwest_error_to_io)?;
        confirm_webdav_change(
            response,
            "Serwer WebDAV nie potwierdził zapisu pliku roboczego",
        )?;
        let saved = self.webdav_payload_size(url, size).map_err(|error| {
            io::Error::new(
                error.kind(),
                format!("Nie można potwierdzić rozmiaru kopii na serwerze WebDAV: {error}"),
            )
        })?;
        if saved != size {
            return Err(io::Error::new(
                io::ErrorKind::InvalidData,
                format!("Serwer WebDAV zapisał {saved} z {size} bajtów. Kopia jest niepełna."),
            ));
        }
        Ok(saved)
    }

    fn webdav_payload_size(&self, url: Url, expected: u64) -> io::Result<u64> {
        let request = |method| {
            self.request_builder(method, url.clone())
                .header(ACCEPT_ENCODING, "identity")
                .header(CACHE_CONTROL, "no-cache")
                .timeout(Duration::from_secs(30))
                .send()
                .map_err(reqwest_error_to_io)
        };
        let head = request(Method::HEAD)?;
        if !matches!(
            head.status(),
            StatusCode::METHOD_NOT_ALLOWED | StatusCode::NOT_IMPLEMENTED
        ) {
            let head = ensure_http_success(head)?;
            if head.status() == StatusCode::OK
                && let Some(size) = content_length_header(&head)
            {
                return Ok(size);
            }
        }

        let response = ensure_http_success(request(Method::GET)?)?;
        if response.status() != StatusCode::OK {
            return Err(io::Error::other(format!(
                "Odczyt pliku roboczego zwrócił HTTP {}",
                response.status().as_u16()
            )));
        }
        if let Some(size) = content_length_header(&response) {
            return Ok(size);
        }
        io::copy(&mut response.take(expected.saturating_add(1)), &mut io::sink())
    }

    fn move_without_overwrite(&self, source: &Path, destination: &Path) -> io::Result<()> {
        self.move_without_overwrite_if_match(source, destination, None)
    }

    fn webdav_error(&self, error: remotefs::RemoteError, path: &Path, directory: bool) -> io::Error {
        if error.kind != remotefs::RemoteErrorType::CouldNotOpenFile {
            return remote_error_to_io(error);
        }
        // The library reports 401 and 403 alike, so ask the server again for the reason.
        let status = self.url_for_path(path, directory).ok().and_then(|url| {
            let method = Method::from_bytes(b"PROPFIND").expect("valid WebDAV method");
            self.request_builder(method, url)
                .header("Depth", "0")
                .timeout(Duration::from_secs(15))
                .send()
                .ok()
                .map(|response| response.status())
        });
        let login = !self.resource.anonymous && !self.resource.username.trim().is_empty();
        io::Error::new(io::ErrorKind::PermissionDenied, match status {
            Some(StatusCode::UNAUTHORIZED) if login => {
                "Serwer nie przyjął nazwy użytkownika lub hasła. Sprawdź dane połączenia."
            }
            Some(StatusCode::UNAUTHORIZED) => {
                "Serwer wymaga zalogowania. Podaj nazwę użytkownika i hasło w danych połączenia."
            }
            Some(StatusCode::FORBIDDEN) => "Serwer odmówił dostępu do tego pliku lub folderu.",
            _ => "Serwer odmówił dostępu. Sprawdź dane połączenia i uprawnienia na serwerze.",
        })
    }

    fn webdav_file_tag(&self, path: &Path) -> io::Result<Option<String>> {
        let response = self.request_builder(Method::HEAD, self.url_for_path(path, false)?)
            .header(ACCEPT_ENCODING, "identity")
            .header(CACHE_CONTROL, "no-cache")
            .timeout(Duration::from_secs(8))
            .send()
            .map_err(reqwest_error_to_io)?;
        if response.status() == StatusCode::OK {
            Ok(remote_edit::response_tag(&response))
        } else {
            Ok(None)
        }
    }

    fn move_without_overwrite_if_match(
        &self,
        source: &Path,
        destination: &Path,
        source_tag: Option<&str>,
    ) -> io::Result<()> {
        let source = self.url_for_path(source, false)?;
        let destination = self.url_for_path(destination, false)?;
        let method = Method::from_bytes(b"MOVE").expect("valid WebDAV method");
        let mut request = self.request_builder(method, source)
            .header("Destination", destination.as_str())
            .header("Overwrite", "F");
        if let Some(tag) = source_tag {
            request = request.header(reqwest::header::IF_MATCH, tag);
        }
        let response = request.send().map_err(reqwest_error_to_io)?;
        match response.status() {
            StatusCode::PRECONDITION_FAILED if source_tag.is_some() => Err(io::Error::new(
                io::ErrorKind::AlreadyExists,
                "Plik na serwerze zmienił się albo nazwa docelowa jest zajęta.",
            )),
            StatusCode::PRECONDITION_FAILED => Err(io::Error::new(
                io::ErrorKind::AlreadyExists,
                "W międzyczasie powstała pozycja docelowa. Ponów operację, aby rozstrzygnąć konflikt.",
            )),
            StatusCode::MULTI_STATUS => Err(io::Error::other("Serwer WebDAV zgłosił częściowy wynik przenoszenia")),
            _ => confirm_webdav_change(
                response,
                "Serwer WebDAV nie potwierdził przeniesienia pliku roboczego",
            ),
        }
    }

    fn remove_webdav_item(&self, path: &Path, directory: bool) -> io::Result<()> {
        let url = self.url_for_path(path, directory)?;
        let response = self.request_builder(Method::DELETE, url)
            .send()
            .map_err(reqwest_error_to_io)?;
        let status = response.status();
        let reason = match status {
            StatusCode::OK | StatusCode::NO_CONTENT => return Ok(()),
            StatusCode::NOT_FOUND => return Err(io::Error::from(io::ErrorKind::NotFound)),
            StatusCode::UNAUTHORIZED | StatusCode::FORBIDDEN => {
                return Err(io::Error::new(io::ErrorKind::PermissionDenied, "Serwer WebDAV odmówił usunięcia"));
            }
            StatusCode::ACCEPTED => "Serwer WebDAV przyjął żądanie i jeszcze nie potwierdził usunięcia",
            StatusCode::MULTI_STATUS => "Serwer WebDAV zgłosił częściowy wynik usuwania",
            _ => "Serwer WebDAV nie potwierdził usunięcia",
        };
        Err(io::Error::other(format!("{reason}. Kod HTTP {}.", status.as_u16())))
    }

    fn url_for_path(&self, path: &Path, directory: bool) -> io::Result<Url> {
        http_url_for_path(&self.base_url, self.resource.protocol, path, directory)
    }

    fn list_dir(&mut self, path: &Path) -> io::Result<Vec<RemoteFile>> {
        let url = self.url_for_path(path, true)?;
        let response = self.request(Method::GET, url.clone())?;
        let content_type = response
            .headers()
            .get(CONTENT_TYPE)
            .and_then(|value| value.to_str().ok())
            .unwrap_or_default()
            .to_lowercase();
        // Check the type first. The body can be a whole recording.
        if !content_type.is_empty()
            && !content_type.contains("text/html")
            && !content_type.contains("application/xhtml")
        {
            return Err(io::Error::other(
                "serwer HTTP nie zwrócił listingu HTML katalogu",
            ));
        }
        let body = response.text().map_err(reqwest_error_to_io)?;
        let entries = parse_http_directory_listing(&body, &url, &self.base_url)?;
        if entries.is_empty() {
            return Err(io::Error::other(
                "nie znaleziono linków w listingu katalogu HTTP",
            ));
        }
        Ok(entries)
    }

    fn stat(&mut self, path: &Path) -> io::Result<RemoteFile> {
        if path == Path::new("/") || path.as_os_str().is_empty() {
            return Ok(RemoteFile {
                path: PathBuf::from("/"),
                metadata: RemoteMetadata::default().file_type(RemoteFileType::Directory),
            });
        }

        let url = self.url_for_path(path, false)?;
        let response = match self.request(Method::HEAD, url.clone()) {
            Ok(response) => response,
            Err(error) if error.kind() == io::ErrorKind::Unsupported => {
                self.request(Method::GET, url.clone())?
            }
            Err(error) => return Err(error),
        };
        let size = content_length_header(&response).unwrap_or(0);
        Ok(RemoteFile {
            path: path.to_path_buf(),
            metadata: RemoteMetadata::default()
                .file_type(RemoteFileType::File)
                .size(size),
        })
    }

    fn exists(&mut self, path: &Path) -> io::Result<bool> {
        match self.stat(path) {
            Ok(_) => Ok(true),
            Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(false),
            Err(error) => Err(error),
        }
    }

    fn create_dir(&mut self, _path: &Path) -> io::Result<()> {
        Err(http_read_only_error())
    }

    fn rename(&mut self, _src: &Path, _dest: &Path) -> io::Result<()> {
        Err(http_read_only_error())
    }

    fn remove_file(&mut self, _path: &Path) -> io::Result<()> {
        Err(http_read_only_error())
    }

    fn remove_dir(&mut self, _path: &Path) -> io::Result<()> {
        Err(http_read_only_error())
    }

    fn download_to(&mut self, src: &Path, mut dest: Box<dyn Write + Send>) -> io::Result<u64> {
        let url = self.url_for_path(src, false)?;
        let mut response = self.request(Method::GET, url)?;
        io::copy(&mut response, &mut dest)
    }

    fn create_file(
        &mut self,
        _path: &Path,
        _metadata: &RemoteMetadata,
        _reader: Box<dyn Read + Send>,
    ) -> io::Result<u64> {
        Err(http_read_only_error())
    }
}

#[derive(Clone, Debug, Default, Serialize, Deserialize)]
#[serde(default)]
struct PersistedNetworkResource {
    profile_id: String,
    protocol: NetworkProtocol,
    host: String,
    username: String,
    encrypted_password: String,
    encrypted_root_password: String,
    encrypted_sudo_password: String,
    encrypted_ssh_key: String,
    password: String,
    root_password: String,
    sudo_password: String,
    ssh_key: String,
    default_directory: String,
    display_name: String,
    anonymous: bool,
}

impl NetworkResource {
    fn ensure_profile_id(&mut self) {
        if self.profile_id.is_empty() && let Ok(id) = windows::core::GUID::new() {
            self.profile_id = format!("{id:?}");
        }
    }

    fn normalized_host(&self) -> String {
        self.host.trim().to_string()
    }

    fn effective_display_name(&self) -> String {
        let display_name = self.display_name.trim();
        if !display_name.is_empty() {
            display_name.to_string()
        } else {
            self.normalized_host()
        }
    }

    fn stable_key(&self) -> String {
        format!(
            "{}:{}:{}",
            self.protocol.label(),
            self.normalized_host().to_lowercase(),
            self.default_directory.trim().to_lowercase()
        )
    }

    fn summary_line(&self) -> String {
        let display_name = self.display_name.trim();
        let auth =
            if self.anonymous || (self.username.trim().is_empty() && self.password.is_empty()) {
                "bez danych logowania".to_string()
            } else if self.username.trim().is_empty() {
                "z hasłem".to_string()
            } else {
                format!("użytkownik {}", self.username.trim())
            };
        let directory = if self.default_directory.trim().is_empty() {
            "katalog domyślny nieustawiony".to_string()
        } else {
            format!("katalog {}", self.default_directory.trim())
        };
        if !display_name.is_empty() && !display_name.eq_ignore_ascii_case(&self.normalized_host()) {
            format!(
                "{}, {} {}, {}, {}",
                display_name,
                self.protocol.label(),
                self.normalized_host(),
                auth,
                directory
            )
        } else {
            format!(
                "{} {}, {}, {}",
                self.protocol.label(),
                self.normalized_host(),
                auth,
                directory
            )
        }
    }

    fn launch_target(&self) -> String {
        let host = self.normalized_host();
        let directory = self.default_directory.trim().trim_matches('/');
        match self.protocol {
            NetworkProtocol::Smb => {
                if directory.is_empty() {
                    format!("\\\\{host}")
                } else {
                    format!("\\\\{host}\\{}", directory.replace('/', "\\"))
                }
            }
            NetworkProtocol::Nfs => {
                if directory.is_empty() {
                    format!("nfs://{host}")
                } else {
                    format!("nfs://{host}/{directory}")
                }
            }
            NetworkProtocol::Sftp => build_network_uri("sftp", &host, directory, self),
            NetworkProtocol::Ftp => build_network_uri("ftp", &host, directory, self),
            NetworkProtocol::Ftps => build_network_uri("ftps", &host, directory, self),
            NetworkProtocol::Http => build_http_network_uri("http", &host, directory),
            NetworkProtocol::Https => build_http_network_uri("https", &host, directory),
            NetworkProtocol::WebDav => {
                let scheme = if host.starts_with("https://") {
                    "https"
                } else {
                    "http"
                };
                let clean_host = host
                    .trim_start_matches("http://")
                    .trim_start_matches("https://")
                    .to_string();
                build_network_uri(scheme, &clean_host, directory, self)
            }
        }
    }

    fn remote_root(&self) -> PathBuf {
        normalize_remote_directory(&self.default_directory)
    }

    fn as_remote_location(&self) -> Option<RemoteLocation> {
        if matches!(
            self.protocol,
            NetworkProtocol::Sftp
                | NetworkProtocol::Ftp
                | NetworkProtocol::Ftps
                | NetworkProtocol::Nfs
                | NetworkProtocol::WebDav
                | NetworkProtocol::Http
                | NetworkProtocol::Https
        ) {
            Some(RemoteLocation {
                resource: self.clone(),
                original_resource: self.clone(),
                path: if self.protocol == NetworkProtocol::Nfs {
                    PathBuf::from("/")
                } else {
                    self.remote_root()
                },
                sftp_privilege_mode: SftpPrivilegeMode::Normal,
            })
        } else {
            None
        }
    }

    fn smb_filesystem_path(&self) -> Option<PathBuf> {
        if self.protocol != NetworkProtocol::Smb {
            return None;
        }
        let host = self.normalized_host();
        if host.is_empty() {
            return None;
        }
        let directory = self.default_directory.trim().trim_matches('/');
        if directory.is_empty() {
            None
        } else {
            Some(PathBuf::from(format!(
                "\\\\{}\\{}",
                host,
                directory.replace('/', "\\")
            )))
        }
    }
}

impl PersistedNetworkResource {
    fn from_runtime(resource: &NetworkResource) -> io::Result<Self> {
        Ok(Self {
            profile_id: resource.profile_id.clone(),
            protocol: resource.protocol,
            host: resource.host.clone(),
            username: resource.username.clone(),
            encrypted_password: protect_secret(&resource.password)?,
            encrypted_root_password: protect_secret(&resource.root_password)?,
            encrypted_sudo_password: protect_secret(&resource.sudo_password)?,
            encrypted_ssh_key: protect_secret(&resource.ssh_key)?,
            password: String::new(),
            root_password: String::new(),
            sudo_password: String::new(),
            ssh_key: String::new(),
            default_directory: if resource.protocol == NetworkProtocol::WebDav {
                encode_uri_path(&resource.default_directory)
            } else {
                resource.default_directory.clone()
            },
            display_name: resource.display_name.clone(),
            anonymous: resource.anonymous,
        })
    }

    fn into_runtime(self) -> NetworkResource {
        NetworkResource {
            profile_id: self.profile_id,
            protocol: self.protocol,
            host: self.host,
            username: self.username,
            password: unprotect_secret(&self.encrypted_password).unwrap_or(self.password),
            root_password: unprotect_secret(&self.encrypted_root_password)
                .unwrap_or(self.root_password),
            sudo_password: unprotect_secret(&self.encrypted_sudo_password)
                .unwrap_or(self.sudo_password),
            ssh_key: unprotect_secret(&self.encrypted_ssh_key).unwrap_or(self.ssh_key),
            default_directory: self.default_directory,
            display_name: self.display_name,
            anonymous: self.anonymous,
        }
    }
}

impl PersistedPanelLocation {
    fn from_runtime(location: &PanelLocation) -> io::Result<Self> {
        match location {
            PanelLocation::Media(list) => Self::from_runtime(&list.origin),
            PanelLocation::Drives | PanelLocation::Partition(_) | PanelLocation::PartitionList(_) => Ok(Self::Drives),
            PanelLocation::NetworkResources => Ok(Self::NetworkResources),
            PanelLocation::FavoriteDirectories => Ok(Self::FavoriteDirectories),
            PanelLocation::FavoriteFiles => Ok(Self::FavoriteFiles),
            PanelLocation::Filesystem(path) => Ok(Self::Filesystem { path: path.clone() }),
            PanelLocation::Archive(archive) => Ok(Self::Archive {
                archive_path: archive.archive_path.clone(),
                inside_path: archive.inside_path.clone(),
            }),
            PanelLocation::Remote(remote) => Ok(Self::Remote {
                resource: PersistedNetworkResource::from_runtime(&remote.resource)?,
                path: if remote.resource.protocol == NetworkProtocol::WebDav {
                    encoded_webdav_path(&remote.path)
                } else {
                    remote.path.clone()
                },
            }),
        }
    }

    fn into_runtime(self, webdav_paths_decoded: bool) -> PanelLocation {
        match self {
            Self::Drives => PanelLocation::Drives,
            Self::NetworkResources => PanelLocation::NetworkResources,
            Self::FavoriteDirectories => PanelLocation::FavoriteDirectories,
            Self::FavoriteFiles => PanelLocation::FavoriteFiles,
            Self::Filesystem { path } => PanelLocation::Filesystem(path),
            Self::Archive {
                archive_path,
                inside_path,
            } => PanelLocation::Archive(ArchiveLocation {
                archive_path,
                inside_path,
            }),
            Self::Remote { resource, mut path } => {
                let mut resource = resource.into_runtime();
                if resource.protocol == NetworkProtocol::WebDav && !webdav_paths_decoded {
                    path = legacy_webdav_path(&resource, &path);
                    decode_webdav_default_directory(&mut resource);
                }
                PanelLocation::Remote(RemoteLocation {
                    resource: resource.clone(),
                    original_resource: resource,
                    path,
                    sftp_privilege_mode: SftpPrivilegeMode::Normal,
                })
            }
        }
    }
}

impl RemoteClient {
    fn connect(&mut self) -> io::Result<()> {
        match self {
            Self::Ftp(client) => {
                client.connect().map_err(remote_error_to_io)?;
                let stream = client
                    .stream()
                    .ok_or_else(|| io::Error::other("brak połączenia FTP"))?;
                set_ftp_socket_timeout(stream.get_ref())
            }
            Self::Sftp(client) => client.connect().map(|_| ()).map_err(remote_error_to_io),
            Self::WebDav(client, _) => client.connect().map(|_| ()).map_err(remote_error_to_io),
            Self::Http(client) => client.connect(),
            Self::Nfs(client) => client.connect(),
        }
    }

    fn disconnect(&mut self) {
        let _ = match self {
            Self::Ftp(client) => client.disconnect(),
            Self::Sftp(client) => client.disconnect(),
            Self::WebDav(client, _) => client.disconnect(),
            Self::Http(client) => {
                client.disconnect();
                Ok(())
            }
            Self::Nfs(client) => {
                client.disconnect();
                Ok(())
            }
        };
    }

    fn list_dir(&mut self, path: &Path) -> io::Result<Vec<RemoteFile>> {
        match self {
            Self::Ftp(client) => client.list_dir(path).map_err(remote_error_to_io),
            Self::Sftp(client) => client.list_dir(path).map_err(remote_error_to_io),
            Self::WebDav(client, transfer) => {
                let entries = client.list_dir(&encoded_webdav_path(path))
                    .map_err(|error| transfer.webdav_error(error, path, true))?;
                entries.into_iter().map(|mut file| {
                    file.path = webdav_listed_path(&transfer.base_url, &file.path)?;
                    Ok(file)
                }).collect()
            }
            Self::Http(client) => client.list_dir(path),
            Self::Nfs(client) => client.list_dir(path),
        }
    }

    fn stat(&mut self, path: &Path) -> io::Result<RemoteFile> {
        match self {
            Self::Ftp(client) => client.stat(path).map_err(remote_error_to_io),
            Self::Sftp(client) => client.stat(path).map_err(remote_error_to_io),
            Self::WebDav(client, transfer) => {
                let mut file = client.stat(&encoded_webdav_path(path))
                    .map_err(|error| transfer.webdav_error(error, path, false))?;
                file.path = path.to_path_buf();
                Ok(file)
            }
            Self::Http(client) => client.stat(path),
            Self::Nfs(client) => client.stat(path),
        }
    }

    fn stat_for_tree(&mut self, path: &Path) -> io::Result<RemoteFile> {
        if matches!(self, Self::Sftp(_))
            && let (Some(parent), Some(name)) = (remote_parent_path(path), path.file_name())
        {
            // SFTP STAT follows links. The parent listing describes the link itself.
            return self.list_dir(&parent)?
                .into_iter()
                .find(|entry| entry.path().file_name() == Some(name))
                .ok_or_else(|| io::Error::from(io::ErrorKind::NotFound));
        }
        match self.stat(path) {
            Err(error) if is_not_found_error(&error) && let Self::Ftp(client) = self =>
                ftp_lookup::hidden_entry(client, path)?.ok_or(error),
            result => result,
        }
    }

    fn stat_for_copy(&mut self, path: &Path) -> io::Result<RemoteFile> {
        // One STAT is enough for a file, also behind a link. Folders and errors need
        // the parent listing, which tells a folder from a link to it.
        if matches!(self, Self::Sftp(_)) && let Ok(file) = self.stat(path) && file.is_file() {
            return Ok(file);
        }
        self.stat_for_tree(path)
    }

    fn exists(&mut self, path: &Path) -> io::Result<bool> {
        match self {
            Self::Ftp(client) => Ok(client.exists(path).map_err(remote_error_to_io)?
                || ftp_lookup::hidden_entry(client, path)?.is_some()),
            Self::Sftp(client) => client.exists(path).map_err(remote_error_to_io),
            Self::WebDav(client, _) => client.exists(&encoded_webdav_path(path)).map_err(remote_error_to_io),
            Self::Http(client) => client.exists(path),
            Self::Nfs(client) => client.exists(path),
        }
    }

    fn create_dir(&mut self, path: &Path) -> io::Result<()> {
        match self {
            Self::Ftp(client) => client
                .create_dir(path, UnixPex::from(0o755))
                .map_err(remote_error_to_io),
            Self::Sftp(client) => client
                .create_dir(path, UnixPex::from(0o755))
                .map_err(remote_error_to_io),
            Self::WebDav(client, _) => client
                .create_dir(&encoded_webdav_path(path), UnixPex::from(0o755))
                .map_err(remote_error_to_io),
            Self::Http(client) => client.create_dir(path),
            Self::Nfs(client) => client.create_dir(path),
        }
    }

    fn rename(&mut self, src: &Path, dest: &Path) -> io::Result<()> {
        match self {
            Self::Ftp(client) => client.mov(src, dest).map_err(remote_error_to_io),
            Self::Sftp(client) => client.mov(src, dest).map_err(remote_error_to_io),
            Self::WebDav(_, transfer) => transfer.move_without_overwrite(src, dest),
            Self::Http(client) => client.rename(src, dest),
            Self::Nfs(client) => client.rename(src, dest),
        }
    }

    fn remove_file(&mut self, path: &Path) -> io::Result<()> {
        match self {
            Self::Ftp(client) => client.remove_file(path).map_err(remote_error_to_io),
            Self::Sftp(client) => client.remove_file(path).map_err(remote_error_to_io),
            Self::WebDav(_, transfer) => transfer.remove_webdav_item(path, false),
            Self::Http(client) => client.remove_file(path),
            Self::Nfs(client) => client.remove_file(path),
        }
    }

    fn remove_dir(&mut self, path: &Path) -> io::Result<()> {
        match self {
            Self::Ftp(client) => client.remove_dir(path).map_err(remote_error_to_io),
            Self::Sftp(client) => client.remove_dir(path).map_err(remote_error_to_io),
            Self::WebDav(_, transfer) => transfer.remove_webdav_item(path, true),
            Self::Http(client) => client.remove_dir(path),
            Self::Nfs(client) => client.remove_dir(path),
        }
    }

    fn download_to(&mut self, src: &Path, dest: Box<dyn Write + Send>) -> io::Result<u64> {
        match self {
            Self::Ftp(client) => client.open_file(src, dest).map_err(remote_error_to_io),
            Self::Sftp(client) => {
                let expected = client
                    .stat(src)
                    .map_err(remote_error_to_io)?
                    .metadata()
                    .size;
                let mut stream = client.open(src).map_err(remote_error_to_io)?;
                let result = progress_io::copy_sized(&mut stream, dest, expected);
                let closed = client.on_read(stream).map_err(remote_error_to_io);
                result.and_then(|bytes| closed.map(|_| bytes))
            }
            Self::WebDav(_, transfer) => transfer.download_to(src, dest),
            Self::Http(client) => client.download_to(src, dest),
            Self::Nfs(client) => client.download_to(src, dest),
        }
    }

    fn create_file(
        &mut self,
        path: &Path,
        metadata: &RemoteMetadata,
        reader: Box<dyn Read + Send>,
    ) -> io::Result<u64> {
        match self {
            Self::Ftp(client) => {
                let connection = client
                    .stream()
                    .ok_or_else(|| io::Error::new(io::ErrorKind::NotConnected, "Brak połączenia FTP."))?;
                let sent = send_ftp_payload(connection, path, reader, metadata.size)?;
                // FTP stat downloads the listing of the whole folder. Use it only when
                // the server does not support SIZE or reports a different size.
                if connection.size(remote_shell_path(path)).is_ok_and(|size| size as u64 == sent) {
                    return Ok(sent);
                }
                let saved = client.stat(path).map_err(remote_error_to_io)?.metadata().size;
                if saved != sent {
                    return Err(io::Error::new(
                        io::ErrorKind::InvalidData,
                        format!("Serwer FTP zapisał {saved} z {sent} bajtów. Kopia jest niepełna."),
                    ));
                }
                Ok(sent)
            }
            Self::Sftp(client) => {
                let mut stream = client.create(path, metadata).map_err(remote_error_to_io)?;
                let result = progress_io::copy_to_sftp(reader, &mut stream, metadata.size);
                let closed = client.on_written(stream).map_err(remote_error_to_io);
                result.and_then(|bytes| closed.map(|_| bytes))
            }
            Self::WebDav(_, transfer) => transfer.put(path, metadata.size, reader),
            Self::Http(client) => client.create_file(path, metadata, reader),
            Self::Nfs(client) => client.create_file(path, metadata, reader),
        }
    }

    fn exec(&mut self, cmd: &str) -> io::Result<(u32, String)> {
        match self {
            Self::Sftp(client) => {
                let (code, output) = client.exec(cmd).map_err(remote_error_to_io)?;
                // The library reports a lost session as exit code 1. The command may still
                // be running, so callers must not take this for a refusal and run it again.
                if code != 0 && !client.is_connected() {
                    return Err(io::Error::new(
                        io::ErrorKind::ConnectionAborted,
                        "Połączenie z serwerem zostało przerwane. Nie wiadomo, czy serwer dokończył operację.",
                    ));
                }
                Ok((code, output))
            }
            _ => Err(io::Error::other(
                "wykonywanie poleceń jest dostępne tylko dla SFTP",
            )),
        }
    }
}

#[derive(Clone, Debug, Serialize, Deserialize)]
struct DiscoveredServer {
    host: String,
    resolved_name: Option<String>,
    protocol: NetworkProtocol,
    default_directory: String,
    detail: Option<String>,
}

#[derive(Clone)]
struct DiscoveryCachedHost {
    scanned_at_epoch_secs: u64,
    services: Vec<DiscoveredServer>,
}

#[derive(Clone, Default)]
struct DiscoveryCache {
    hosts: HashMap<String, DiscoveryCachedHost>,
}

#[derive(Clone, Serialize, Deserialize)]
struct PersistedDiscoveryCacheEntry {
    host: String,
    scanned_at_epoch_secs: u64,
    services: Vec<DiscoveredServer>,
}

#[derive(Clone)]
struct DiscoveryScanResult {
    servers: Vec<DiscoveredServer>,
    probed_hosts: Vec<(String, Vec<DiscoveredServer>)>,
    cache_hits: usize,
    processed_hosts: usize,
    total_hosts: usize,
    elapsed: Duration,
}

#[derive(Clone, Copy)]
struct MdnsBrowseSpec {
    service_type: &'static str,
    protocol: NetworkProtocol,
    detail: &'static str,
}

impl DiscoveryCache {
    fn lookup_fresh(&self, host: &str) -> Option<&DiscoveryCachedHost> {
        let key = host.trim().to_ascii_lowercase();
        let cached = self.hosts.get(&key)?;
        let age = current_unix_timestamp().saturating_sub(cached.scanned_at_epoch_secs);
        if age <= DISCOVERY_CACHE_TTL.as_secs() {
            Some(cached)
        } else {
            None
        }
    }

    fn update_from_scan(&mut self, scan: &DiscoveryScanResult) {
        let now = current_unix_timestamp();
        for (host, services) in &scan.probed_hosts {
            self.hosts.insert(
                host.trim().to_ascii_lowercase(),
                DiscoveryCachedHost {
                    scanned_at_epoch_secs: now,
                    services: services.clone(),
                },
            );
        }
    }

    fn from_persisted(entries: Vec<PersistedDiscoveryCacheEntry>) -> Self {
        let mut hosts = HashMap::new();
        let now = current_unix_timestamp();
        for entry in entries {
            if now.saturating_sub(entry.scanned_at_epoch_secs) > DISCOVERY_CACHE_TTL.as_secs() {
                continue;
            }
            hosts.insert(
                entry.host.trim().to_ascii_lowercase(),
                DiscoveryCachedHost {
                    scanned_at_epoch_secs: entry.scanned_at_epoch_secs,
                    services: entry.services,
                },
            );
        }
        Self { hosts }
    }

    fn to_persisted(&self) -> Vec<PersistedDiscoveryCacheEntry> {
        let now = current_unix_timestamp();
        let mut entries = self
            .hosts
            .iter()
            .filter_map(|(host, cached)| {
                if now.saturating_sub(cached.scanned_at_epoch_secs) > DISCOVERY_CACHE_TTL.as_secs()
                {
                    None
                } else {
                    Some(PersistedDiscoveryCacheEntry {
                        host: host.clone(),
                        scanned_at_epoch_secs: cached.scanned_at_epoch_secs,
                        services: cached.services.clone(),
                    })
                }
            })
            .collect::<Vec<_>>();
        entries.sort_by(|left, right| left.host.cmp(&right.host));
        entries
    }
}

impl DiscoveredServer {
    fn display_line(&self) -> String {
        let mut details = vec![self.protocol.label().to_string()];
        if let Some(name) = &self.resolved_name {
            if !name.trim().is_empty() && !name.eq_ignore_ascii_case(&self.host) {
                details.insert(0, format!("nazwa {}", name.trim()));
            }
        }
        if self.protocol == NetworkProtocol::Nfs && !self.default_directory.trim().is_empty() {
            details.push(format!("eksport {}", self.default_directory.trim()));
        }
        if let Some(detail) = &self.detail {
            if !detail.trim().is_empty() {
                details.push(detail.trim().to_string());
            }
        }
        format!("{} ({})", self.host, details.join(", "))
    }

    fn to_resource_template(&self) -> NetworkResource {
        let base_name = self
            .resolved_name
            .as_ref()
            .map(|name| name.trim())
            .filter(|name| !name.is_empty())
            .unwrap_or(&self.host);
        let display_name =
            if self.protocol == NetworkProtocol::Nfs && !self.default_directory.trim().is_empty() {
                format!("{} {}", base_name, self.default_directory.trim())
            } else {
                base_name.to_string()
            };
        NetworkResource {
            protocol: self.protocol,
            host: self.host.clone(),
            default_directory: self.default_directory.clone(),
            display_name,
            ..NetworkResource::default()
        }
    }
}

impl PanelEntry {
    fn plain(name: impl Into<String>, kind: EntryKind) -> Self {
        Self {
            name: name.into(),
            path: None,
            link_target: None,
            network_resource: None,
            partition_row: None,
            partition_target: None,
            kind,
            size_bytes: None,
            type_label: None,
            created_label: None,
            modified_label: None,
        }
    }

    fn loading() -> Self {
        Self::plain("Ładowanie katalogu...", EntryKind::Loading)
    }

    fn search_loading() -> Self {
        Self::plain("Trwa wyszukiwanie", EntryKind::SearchLoading)
    }

    fn search_empty() -> Self {
        Self::plain("Brak wyników", EntryKind::SearchEmpty)
    }

    fn empty_folder() -> Self {
        Self::plain("Pusty folder", EntryKind::EmptyFolder)
    }

    fn go_to_drives() -> Self {
        Self::plain("Przejdź do listy lokalizacji", EntryKind::GoToDrives)
    }

    fn favorites_root() -> Self {
        Self {
            type_label: Some("ulubione pliki".to_string()),
            ..Self::plain("Ulubione pliki i foldery", EntryKind::FavoritesRoot)
        }
    }

    fn parent(path: PathBuf) -> Self {
        Self { path: Some(path), ..Self::plain("..", EntryKind::Parent) }
    }

    fn drive(path: PathBuf) -> Self {
        let name = path.display().to_string();
        Self {
            path: Some(path),
            type_label: Some("dysk".to_string()),
            ..Self::plain(name, EntryKind::Drive)
        }
    }

    fn network_placeholder() -> Self {
        Self {
            type_label: Some("zasób sieciowy".to_string()),
            ..Self::plain("Zasoby sieciowe", EntryKind::NetworkPlaceholder)
        }
    }

    fn from_remote_file(file: RemoteFile) -> Self {
        let metadata = file.metadata().clone();
        let link_target = metadata
            .symlink
            .as_ref()
            .filter(|_| metadata.is_symlink())
            .map(|target| resolve_remote_symlink_path(file.path(), target));
        let kind = if file.is_dir() {
            EntryKind::Directory
        } else {
            EntryKind::File
        };
        let name = file.name();
        Self {
            name: name.clone(),
            path: Some(file.path().to_path_buf()),
            link_target,
            network_resource: None,
            partition_row: None,
            partition_target: None,
            kind,
            size_bytes: (kind == EntryKind::File).then_some(metadata.size),
            type_label: if metadata.is_symlink() {
                Some("link symboliczny".to_string())
            } else {
                match kind {
                    EntryKind::Directory => Some("katalog".to_string()),
                    EntryKind::File => Some(infer_file_type(&name)),
                    _ => None,
                }
            },
            created_label: metadata.created.map(EntryDate::Timestamp),
            modified_label: metadata.modified.map(EntryDate::Timestamp),
        }
    }

    fn from_path(path: PathBuf) -> io::Result<Self> {
        let metadata = fs::symlink_metadata(&path)?;
        Ok(Self::with_metadata(path, metadata))
    }

    fn with_metadata(path: PathBuf, metadata: fs::Metadata) -> Self {
        let file_type = metadata.file_type();
        let link_target = if file_type.is_symlink() {
            fs::read_link(&path)
                .ok()
                .map(|target| resolve_local_symlink_path(&path, &target))
        } else {
            None
        };
        let shortcut = is_windows_shortcut_path(&path);
        let followed_metadata = if file_type.is_symlink() {
            fs::metadata(&path).ok()
        } else {
            None
        };
        let kind = if file_type.is_dir()
            || followed_metadata
                .as_ref()
                .map(|metadata| metadata.is_dir())
                .unwrap_or(false)
        {
            EntryKind::Directory
        } else {
            EntryKind::File
        };
        let name = path
            .file_name()
            .map(|item| item.to_string_lossy().to_string())
            .unwrap_or_else(|| path.display().to_string());
        Self {
            name: name.clone(),
            path: Some(path),
            link_target,
            network_resource: None,
            partition_row: None,
            partition_target: None,
            kind,
            size_bytes: (kind == EntryKind::File).then_some(metadata.len()),
            type_label: if shortcut {
                Some("skrót".to_string())
            } else if file_type.is_symlink() {
                if matches!(kind, EntryKind::Directory) {
                    Some("link do katalogu".to_string())
                } else {
                    Some("link symboliczny".to_string())
                }
            } else {
                match kind {
                    EntryKind::Directory => Some("katalog".to_string()),
                    EntryKind::File => Some(infer_file_type(&name)),
                    EntryKind::Drive => Some("dysk".to_string()),
                    EntryKind::NetworkPlaceholder => Some("zasób sieciowy".to_string()),
                    _ => None,
                }
            },
            created_label: metadata.created().ok().map(EntryDate::Timestamp),
            modified_label: metadata.modified().ok().map(EntryDate::Timestamp),
        }
    }

    fn network_resource(resource: NetworkResource) -> Self {
        let name = resource.effective_display_name();
        Self {
            type_label: Some(resource.protocol.inferred_type_label().to_string()),
            network_resource: Some(Box::new(resource)),
            ..Self::plain(name, EntryKind::NetworkResource)
        }
    }

    fn is_markable(&self) -> bool {
        matches!(self.kind, EntryKind::Directory | EntryKind::File) && self.partition_row.as_ref().is_none_or(|r| r.markable())
    }

    fn mark_key(&self) -> Option<&PathBuf> {
        self.partition_row.as_ref().map(|r| &r.mark).or(self.path.as_ref())
    }

    fn is_operable(&self) -> bool {
        self.is_markable()
    }

    fn dates_announcement(&self) -> String {
        let modified = self.modified_label.as_ref().map(|date| format!("Modyfikacja {date}"));
        let created = self.created_label.as_ref().map(|date| format!("Utworzenie {date}"));
        match (modified, created) {
            (Some(modified), Some(created)) => format!("{modified}. {created}"),
            (Some(date), None) | (None, Some(date)) => date,
            (None, None) => "Brak dostępnych dat".to_owned(),
        }
    }

    fn spoken_details(&self, view_options: ViewOptions) -> Vec<String> {
        view_options.detail_parts(detail_order::Scope::Row, |field| self.metadata_detail(field, false))
    }

    fn visual_details(&self, view_options: ViewOptions) -> Vec<String> {
        view_options.detail_parts(detail_order::Scope::Row, |field| self.metadata_detail(field, true))
    }

    fn accessible_label(&self, marked: bool, view_options: ViewOptions, result_folder: Option<&Path>) -> String {
        let mut base = match self.kind {
            EntryKind::Loading => "ładowanie katalogu".to_string(),
            EntryKind::SearchLoading => "trwa wyszukiwanie".to_string(),
            EntryKind::SearchEmpty => "brak wyników".to_string(),
            EntryKind::EmptyFolder => self.name.clone(),
            EntryKind::GoToDrives | EntryKind::FavoritesRoot | EntryKind::Partitions | EntryKind::PartitionTarget => self.name.clone(),
            EntryKind::NetworkResource => self
                .network_resource
                .as_deref()
                .map(NetworkResource::summary_line)
                .unwrap_or_else(|| self.name.clone()),
            EntryKind::Parent => "katalog nadrzędny".to_string(),
            EntryKind::Directory => format!("{} katalog", self.name),
            EntryKind::File
                if self.link_target.is_some() || is_windows_shortcut_name(&self.name) =>
            {
                format!("{} skrót", self.name)
            }
            EntryKind::File => self.name.clone(),
            EntryKind::Drive => format!("dysk {}", self.name),
            EntryKind::NetworkPlaceholder => "zasoby sieciowe".to_string(),
        };
        append_search_folder(&mut base, ", ", result_folder);
        let details = self.spoken_details(view_options);
        if !details.is_empty() {
            base.push_str(", ");
            base.push_str(&details.join(", "));
        }

        if marked && self.is_markable() {
            format!("zaznaczone {base}")
        } else {
            base
        }
    }

    fn visual_label(&self, marked: bool, view_options: ViewOptions, result_folder: Option<&Path>) -> String {
        let prefix = if marked { "zaznaczone " } else { "" };
        let mut label = match self.kind {
            EntryKind::Loading => "[...] Ładowanie katalogu...".to_string(),
            EntryKind::SearchLoading => "[SZUK] Trwa wyszukiwanie".to_string(),
            EntryKind::SearchEmpty => "[BRAK] Brak wyników".to_string(),
            EntryKind::EmptyFolder => self.name.clone(),
            EntryKind::GoToDrives | EntryKind::FavoritesRoot | EntryKind::Partitions | EntryKind::PartitionTarget => self.name.clone(),
            EntryKind::NetworkResource => format!(
                "[NET] {}",
                self.network_resource
                    .as_deref()
                    .map(NetworkResource::summary_line)
                    .unwrap_or_else(|| self.name.clone())
            ),
            EntryKind::Parent => "[..] Katalog nadrzędny".to_string(),
            EntryKind::Directory => format!("{prefix}{}\\", self.name),
            EntryKind::File
                if self.link_target.is_some() || is_windows_shortcut_name(&self.name) =>
            {
                format!("{prefix}{} ->", self.name)
            }
            EntryKind::File => format!("{prefix}{}", self.name),
            EntryKind::Drive => format!("[DYSK] {}", self.name),
            EntryKind::NetworkPlaceholder => "[NET] Zasoby sieciowe".to_string(),
        };
        append_search_folder(&mut label, " | ", result_folder);
        let details = self.visual_details(view_options);
        if !details.is_empty() {
            label.push_str(" | ");
            label.push_str(&details.join(" | "));
        }
        label
    }
}

fn append_search_folder(label: &mut String, separator: &str, result_folder: Option<&Path>) {
    if let Some(folder) = result_folder {
        label.push_str(separator);
        if folder.as_os_str().is_empty() {
            label.push_str("katalog główny wyszukiwania");
        } else {
            label.push_str("folder ");
            label.push_str(&folder.to_string_lossy());
        }
    }
}

struct PanelModel {
    title: &'static str,
    location: PanelLocation,
    last_filesystem_path: PathBuf,
    entries: Vec<PanelEntry>,
    selected: usize,
    marked: HashSet<PathBuf>,
    range_selection: Option<range_selection::RangeSelection>,
    name_jump: NameJump,
    filter: panel_filter::PanelFilter,
    history: panel_navigation::PanelHistory,
    label_hwnd: HWND,
    list_hwnd: HWND,
    filter_label_hwnd: HWND,
    filter_hwnd: HWND,
    loading: bool,
    remote_listing: Option<RemoteListing>,
    archive_listing: archive_listing::PanelListing,
    partition_status: Option<partition_browser::Status>,
    load_generation: u64,
    load_cancel: Arc<panel_watch::LoadToken>,
    pending_select: Option<PathBuf>,
    pending_key: Option<(EntryKind, String)>,
    pending_location_name: Option<String>,
    search_state: Option<SearchState>,
    search_in_progress: bool,
    fallback_to_drives_on_load_error: bool,
}

struct RemoteListing {
    location: RemoteLocation,
    stale: bool,
}

impl PanelModel {
    fn new(
        title: &'static str,
        start_location: PanelLocation,
        last_filesystem_path: PathBuf,
        fallback_to_drives_on_load_error: bool,
    ) -> io::Result<Self> {
        let mut panel = Self {
            title,
            location: start_location,
            last_filesystem_path,
            entries: Vec::new(),
            selected: 0,
            marked: HashSet::new(),
            range_selection: None,
            name_jump: NameJump::default(),
            filter: panel_filter::PanelFilter::default(),
            history: panel_navigation::PanelHistory::default(),
            label_hwnd: null_mut(),
            list_hwnd: null_mut(),
            filter_label_hwnd: null_mut(),
            filter_hwnd: null_mut(),
            loading: false,
            remote_listing: None,
            archive_listing: archive_listing::PanelListing::default(),
            partition_status: None,
            load_generation: 0,
            load_cancel: Arc::new(panel_watch::LoadToken::new(PanelSort::default())),
            pending_select: None,
            pending_key: None,
            pending_location_name: None,
            search_state: None,
            search_in_progress: false,
            fallback_to_drives_on_load_error,
        };
        panel.entries = Self::loading_entries(&panel.location);
        Ok(panel)
    }

    fn current_remote_listing(&self) -> Option<&RemoteListing> {
        let PanelLocation::Remote(location) = &self.location else {
            return None;
        };
        self.remote_listing
            .as_ref()
            .filter(|listing| &listing.location == location)
    }

    fn base_entries(location: &PanelLocation) -> Vec<PanelEntry> {
        match location {
            PanelLocation::Media(_) => Vec::new(),
            PanelLocation::Drives => Vec::new(),
            PanelLocation::PartitionList(list) => vec![list.parent_entry()],
            PanelLocation::Partition(location) => vec![location.parent_entry()],
            PanelLocation::NetworkResources => vec![PanelEntry::go_to_drives()],
            PanelLocation::Filesystem(path) => {
                if let Some(parent) = path.parent() {
                    vec![PanelEntry::parent(parent.to_path_buf())]
                } else {
                    vec![PanelEntry::go_to_drives()]
                }
            }
            PanelLocation::Remote(remote) => {
                if let Some(parent) = remote_parent_path(&remote.path) {
                    vec![PanelEntry::parent(parent)]
                } else {
                    vec![PanelEntry::network_placeholder()]
                }
            }
            PanelLocation::Archive(archive) => {
                if archive.inside_path.as_os_str().is_empty() {
                    vec![PanelEntry::parent(archive.archive_path.clone())]
                } else {
                    vec![PanelEntry::parent(
                        archive
                            .inside_path
                            .parent()
                            .map(Path::to_path_buf)
                            .unwrap_or_default(),
                    )]
                }
            }
            PanelLocation::FavoriteDirectories | PanelLocation::FavoriteFiles => {
                vec![PanelEntry::go_to_drives()]
            }
        }
    }

    fn loading_entries(location: &PanelLocation) -> Vec<PanelEntry> {
        let mut entries = Self::base_entries(location);
        entries.push(PanelEntry::loading());
        entries
    }

    fn current_dir(&self) -> Option<&Path> {
        match &self.location {
            PanelLocation::Media(_) => None,
            PanelLocation::Filesystem(path) => Some(path.as_path()),
            PanelLocation::Remote(_) | PanelLocation::Archive(_) | PanelLocation::Partition(_) | PanelLocation::PartitionList(_) => None,
            PanelLocation::Drives
            | PanelLocation::NetworkResources
            | PanelLocation::FavoriteDirectories
            | PanelLocation::FavoriteFiles => None,
        }
    }

    fn current_dir_owned(&self) -> Option<PathBuf> {
        self.current_dir().map(Path::to_path_buf)
    }

    fn current_remote_dir_owned(&self) -> Option<PathBuf> {
        match &self.location {
            PanelLocation::Remote(remote) => Some(remote.path.clone()),
            _ => None,
        }
    }

    fn location_label(&self) -> String {
        match &self.location {
            PanelLocation::Media(list) => format!("{}: Multimedia, {}. F5 pobiera, Escape wraca.", self.title, pluralized_elements(list.items.len())),
            PanelLocation::Partition(location) => format!("{}: {}", self.title, location.label(self.partition_status.as_ref())),
            PanelLocation::PartitionList(list) => format!("{}: {}{}", self.title, list.title(), if self.loading { " [ładowanie]" } else { "" }),
            PanelLocation::Filesystem(path) => {
                if let Some(search) = &self.search_state {
                    format!(
                        "{}: {} [{}{}: {}]",
                        self.title,
                        path.display(),
                        if self.search_in_progress {
                            "trwa wyszukiwanie"
                        } else {
                            "wyniki wyszukiwania"
                        },
                        if search.definition.recursive {
                            ", rekurencyjnie"
                        } else {
                            ""
                        },
                        search.definition.pattern
                    )
                } else if self.loading {
                    format!("{}: {} [ładowanie]", self.title, path.display())
                } else {
                    format!("{}: {}", self.title, path.display())
                }
            }
            PanelLocation::Remote(remote) => {
                let suffix = remote_display_suffix(&remote.path);
                let state = if self.loading {
                    if self.current_remote_listing().is_some() {
                        " [odświeżanie]"
                    } else {
                        " [ładowanie]"
                    }
                } else if self.current_remote_listing().is_some_and(|listing| listing.stale) {
                    " [ostatnia wczytana lista]"
                } else {
                    ""
                };
                format!(
                    "{}: {}{suffix}{state}",
                    self.title,
                    remote.resource.effective_display_name(),
                )
            }
            PanelLocation::Archive(archive) => {
                let inside = archive_internal_display_path(&archive.inside_path);
                if self.loading {
                    format!(
                        "{}: archiwum {}{} [ładowanie]",
                        self.title,
                        archive.archive_path.display(),
                        inside
                    )
                } else {
                    format!(
                        "{}: archiwum {}{}",
                        self.title,
                        archive.archive_path.display(),
                        inside
                    )
                }
            }
            PanelLocation::Drives => {
                if self.loading {
                    format!("{}: Lokalizacje — dyski, sieć i ulubione [ładowanie]", self.title)
                } else {
                    format!("{}: Lokalizacje — dyski, sieć i ulubione", self.title)
                }
            }
            PanelLocation::NetworkResources => {
                if self.loading {
                    format!("{}: Zasoby sieciowe [ładowanie]", self.title)
                } else {
                    format!("{}: Zasoby sieciowe", self.title)
                }
            }
            PanelLocation::FavoriteDirectories => {
                if self.loading {
                    format!("{}: Ulubione katalogi [ładowanie]", self.title)
                } else {
                    format!("{}: Ulubione katalogi", self.title)
                }
            }
            PanelLocation::FavoriteFiles => {
                if self.loading {
                    format!("{}: Ulubione pliki [ładowanie]", self.title)
                } else {
                    format!("{}: Ulubione pliki", self.title)
                }
            }
        }
    }

    fn selected_entry(&self) -> Option<&PanelEntry> {
        self.filter.row_index(self.selected, self.entries.len())?;
        self.entries.get(self.selected)
    }

    fn visible_entries(&self) -> impl Iterator<Item = &PanelEntry> {
        self.filter.indices(self.entries.len()).map(|index| &self.entries[index])
    }

    fn folder_count_announcement(&self, options: ViewOptions) -> Option<String> {
        if !options.announce_folder_item_count
            || self.is_search_active()
            || !matches!(self.location, PanelLocation::Filesystem(_) | PanelLocation::Remote(_) | PanelLocation::Archive(_))
        {
            return None;
        }
        let visible = self.visible_entries().filter(|entry| entry.is_operable()).count();
        Some(pluralized_elements(visible))
    }

    fn adjacent_marked(&self, forward: bool) -> Option<usize> {
        let count = self.entries.len();
        let row = self.filter.row_index(self.selected, count)?;
        let next = range_selection::nearest_marked(row, self.filter.len(count), forward, |row| {
            self.filter.entry_index(row, count).and_then(|i| self.entries[i].mark_key())
                .is_some_and(|path| self.marked.contains(path))
        })?;
        self.filter.entry_index(next, count)
    }

    fn file_with_same_extension(&self, forward: bool) -> Option<usize> {
        let current = self.selected_entry()?;
        if current.kind != EntryKind::File {
            return None;
        }
        let extension = file_extension_for_navigation(&current.name);
        let count = self.entries.len();
        let row = self.filter.row_index(self.selected, count)?;
        let candidate = |row| {
            let index = self.filter.entry_index(row, count)?;
            let entry = &self.entries[index];
            (entry.kind == EntryKind::File && file_extension_for_navigation(&entry.name) == extension)
                .then_some(index)
        };
        if forward {
            (row + 1..self.filter.len(count)).find_map(candidate)
        } else {
            (0..row).rev().find_map(candidate)
        }
    }

    fn only_hidden_marks(&self) -> bool {
        self.filter.active() && !self.marked.is_empty()
            && !self.visible_entries().filter_map(PanelEntry::mark_key).any(|path| self.marked.contains(path))
    }

    fn is_search_active(&self) -> bool {
        self.search_state.is_some()
    }

    fn result_folder<'a>(&self, entry: &'a PanelEntry, options: ViewOptions) -> Option<&'a Path> {
        (self.is_search_active() && options.announce_collection_folder)
            .then(|| entry.path.as_deref().and_then(Path::parent)).flatten()
    }

    fn set_selection(&mut self, index: usize) {
        let next = index.min(self.entries.len().saturating_sub(1));
        if self.selected != next {
            self.range_selection = None;
            self.selected = next;
        }
    }

    fn adjacent_selection_row(&self, forward: bool) -> Option<(usize, usize)> {
        let count = self.entries.len();
        let row = self.filter.row_index(self.selected, count)?;
        Some((row, range_selection::adjacent_row(row, self.filter.len(count), forward)?))
    }

    fn preferred_path_after_removal(&self, removed: &HashSet<PathBuf>) -> Option<PathBuf> {
        let surviving = |index: usize| {
            let path = self.entries.get(index)?.path.as_ref()?;
            // A recursive result can disappear along with a selected parent directory.
            let gone = removed.contains(path)
                || (self.is_search_active() && path.ancestors().skip(1).any(|p| removed.contains(p)));
            (!gone).then_some(path)
        };
        let visible = || self.filter.indices(self.entries.len());
        visible()
            .skip_while(|&index| index < self.selected)
            .find_map(surviving)
            .or_else(|| visible().take_while(|&index| index < self.selected).filter_map(surviving).last())
            .cloned()
    }

    fn select_path(&mut self, path: &Path) {
        if let Some(index) = self
            .entries
            .iter()
            .position(|entry| entry.path.as_deref() == Some(path))
        {
            self.selected = index;
        }
    }

    fn select_named_location_landing(&mut self) {
        if !self.entries.iter().any(PanelEntry::is_operable) {
            self.entries.push(PanelEntry::empty_folder());
        }
        self.filter.rebuild(&self.entries);
        self.selected = self.filter.indices(self.entries.len())
            .find(|&index| {
                let entry = &self.entries[index];
                entry.is_operable() || entry.kind == EntryKind::EmptyFolder
            })
            .unwrap_or(usize::MAX);
    }

    fn resort_entries(&mut self, sort: PanelSort) {
        let current = self.selected_entry().map(|entry| (entry.kind, entry.path.clone(), entry.name.clone()));
        let first = self.entries.iter().position(PanelEntry::is_operable).unwrap_or(self.entries.len());
        if let Some(search) = &self.search_state {
            search.definition.sort(&mut self.entries[first..], sort);
        } else {
            sort.apply(&mut self.entries[first..]);
        }
        if let Some((kind, path, name)) = current
            && let Some(index) = self.entries.iter().position(|entry| entry.kind == kind && entry.path == path && entry.name == name)
        {
            self.selected = index;
        }
    }

    fn selection_announcement(&self, view_options: ViewOptions) -> String {
        let mut message = self
            .selected_entry()
            .map(|entry| {
                let marked = entry
                    .mark_key()
                    .map(|path| self.marked.contains(path))
                    .unwrap_or(false);
                entry.accessible_label(marked, view_options, self.result_folder(entry, view_options))
            })
            .unwrap_or_else(|| if self.filter.active() { "Brak wyników" } else { "brak elementów" }.to_string());

        if self.filter.row_index(self.selected, self.entries.len()).is_some_and(|row| row + 1 == self.filter.len(self.entries.len())) {
            message.push_str(", koniec listy");
        }

        message
    }
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum PanelAction {
    Open,
    Up,
    ToggleMark,
    ExtendSelection(bool),
    ExtendToEdge(bool),
    ClipboardCopy,
    ClipboardCut,
    ClipboardPaste,
    UnmarkAll,
    InvertMarks,
    SwitchPanel,
    ContextMenu,
    Rename,
    Copy,
    Move,
    NewFolder,
    Delete,
    DeletePermanently,
    Refresh,
    Sort(SortBy),
    UndoFileOperation,
    SelectFirst,
    SelectLast,
    SelectPage(bool),
    CreateArchive,
    ExtractArchive,
    PreviousSameExtension,
    NextSameExtension,
    JumpMarked(bool),
    BackgroundAudio(u8),
    ConvertDocument,
    QuickFilters,
    QuickFilterSlot(u8),
    ClearPanelFilter,
    ReadContainingFolder,
    ShowResultFolder,
    MarkAll,
    Search,
    ExitSearch,
    MarkByExtension,
    MarkByName,
    MediaPreview,
    ToggleKeyboardHelp,
    ShortcutList,
    CommandPalette,
    Filter,
    Favorites,
    ToggleFavorite,
    FavoriteSlot(u8),
    AssignFavoriteSlot(u8),
    GoToPath,
    GoToDocuments,
    GoToDownloads,
    GoToProfile,
    GoToCloud(cloud_folders::Provider),
    CopyToCloud(cloud_folders::Provider),
    MoveToCloud(cloud_folders::Provider),
    CloudWindowsMenu(cloud_folders::Provider),
    ConfigureCloudFolders,
    DrivePicker(usize),
    HistoryBack,
    HistoryForward,
    RecentFiles,
    DeferFiles,
    DeferredFiles,
    ChangedFiles,
    Properties,
    FileDetails,
    FileDates,
    FilePreview,
    EditFile,
    NewTextFile,
    FileApplications,
    QuickFileApplication,
    WindowsOpenWith,
    CheckUpdate,
    MediaUpdate,
    SystemContextMenu,
    RevealInExplorer,
    CloudLinks,
    CopyPath,
    WindowsShare,
    PasteToFolder,
    CopyToFolder,
    MoveToFolder,
    Preferences,
}

impl PanelAction {
    // Keep these values stable. Shortcut settings use the same IDs as panel messages.
    fn from_wparam(value: WPARAM) -> Option<Self> {
        match value as u32 {
            1 => Some(Self::Open),
            2 => Some(Self::Up),
            3 => Some(Self::ToggleMark),
            4 => Some(Self::ClipboardCopy),
            5 => Some(Self::ClipboardCut),
            6 => Some(Self::ClipboardPaste),
            7 => Some(Self::UnmarkAll),
            8 => Some(Self::InvertMarks),
            9 => Some(Self::SwitchPanel),
            10 => Some(Self::ContextMenu),
            11 => Some(Self::Rename),
            12 => Some(Self::Copy),
            13 => Some(Self::Move),
            14 => Some(Self::NewFolder),
            15 => Some(Self::Delete),
            16 => Some(Self::Refresh),
            17 => Some(Self::SelectFirst),
            18 => Some(Self::SelectLast),
            19 => Some(Self::MarkAll),
            20 => Some(Self::Search),
            21 => Some(Self::ExitSearch),
            22 => Some(Self::MarkByExtension),
            23 => Some(Self::MarkByName),
            24 => Some(Self::MediaPreview),
            25 => Some(Self::ToggleKeyboardHelp),
            26 => Some(Self::ShortcutList),
            27 => Some(Self::CommandPalette),
            28 => Some(Self::Filter),
            29 => Some(Self::Favorites),
            30 => Some(Self::ToggleFavorite),
            40..=49 => Some(Self::FavoriteSlot((value - 40) as u8)),
            50..=59 => Some(Self::AssignFavoriteSlot((value - 50) as u8)),
            60 => Some(Self::GoToPath),
            61..=62 => Some(Self::DrivePicker((value - 61) as usize)),
            63 => Some(Self::HistoryBack),
            64 => Some(Self::HistoryForward),
            65 => Some(Self::Properties),
            66 => Some(Self::FilePreview),
            67 => Some(Self::EditFile),
            68 => Some(Self::NewTextFile),
            69 => Some(Self::FileApplications),
            70 => Some(Self::QuickFileApplication),
            71 => Some(Self::WindowsOpenWith),
            72 => Some(Self::CheckUpdate),
            154 => Some(Self::MediaUpdate),
            73 => Some(Self::SystemContextMenu),
            74 => Some(Self::CopyPath),
            75 => Some(Self::WindowsShare),
            76 => Some(Self::PasteToFolder),
            77 => Some(Self::CopyToFolder),
            78 => Some(Self::MoveToFolder),
            79 => Some(Self::Preferences),
            80 => Some(Self::DeletePermanently),
            81 => Some(Self::FileDetails),
            82 => Some(Self::RecentFiles),
            83 => Some(Self::ChangedFiles),
            85 => Some(Self::PreviousSameExtension),
            86 => Some(Self::NextSameExtension),
            87..=93 => Some(Self::BackgroundAudio((value - 87) as u8)),
            94 => Some(Self::ConvertDocument),
            95 => Some(Self::QuickFilters),
            96 => Some(Self::ClearPanelFilter),
            97..=105 => Some(Self::QuickFilterSlot((value - 96) as u8)),
            106 => Some(Self::ReadContainingFolder),
            107 => Some(Self::ShowResultFolder),
            108 => Some(Self::GoToDocuments),
            109 => Some(Self::GoToDownloads),
            110 => Some(Self::FileDates),
            111..=116 => match SortBy::from_index(value - 111) {
                Some(by) => Some(Self::Sort(by)),
                None => None,
            },
            117 => Some(Self::UndoFileOperation),
            118 => Some(Self::GoToCloud(cloud_folders::Provider::OneDrive)),
            119 => Some(Self::GoToCloud(cloud_folders::Provider::GoogleDrive)),
            120 => Some(Self::GoToCloud(cloud_folders::Provider::ICloudDrive)),
            121 => Some(Self::ConfigureCloudFolders),
            122 => Some(Self::GoToCloud(cloud_folders::Provider::Dropbox)),
            123 => Some(Self::CopyToCloud(cloud_folders::Provider::ICloudDrive)),
            124 => Some(Self::CopyToCloud(cloud_folders::Provider::GoogleDrive)),
            125 => Some(Self::CopyToCloud(cloud_folders::Provider::Dropbox)),
            126 => Some(Self::CopyToCloud(cloud_folders::Provider::OneDrive)),
            127..=128 => Some(Self::FavoriteSlot((value - 117) as u8)),
            129..=130 => Some(Self::AssignFavoriteSlot((value - 119) as u8)),
            131..=134 => Some(Self::MoveToCloud(cloud_folders::Provider::ALL[(value - 131) as usize])),
            135..=138 => Some(Self::CloudWindowsMenu(cloud_folders::Provider::ALL[(value - 135) as usize])),
            139 => Some(Self::GoToProfile),
            140 => Some(Self::DeferFiles),
            141 => Some(Self::DeferredFiles),
            142 => Some(Self::RevealInExplorer),
            143 => Some(Self::CloudLinks),
            144..=145 => Some(Self::ExtendSelection(value == 145)),
            146..=147 => Some(Self::SelectPage(value == 147)),
            148 => Some(Self::CreateArchive),
            149 => Some(Self::ExtractArchive),
            150..=151 => Some(Self::ExtendToEdge(value == 151)),
            152..=153 => Some(Self::JumpMarked(value == 153)),
            _ => None,
        }
    }

    const fn as_wparam(self) -> WPARAM {
        match self {
            Self::Open => 1,
            Self::Up => 2,
            Self::ToggleMark => 3,
            Self::ClipboardCopy => 4,
            Self::ClipboardCut => 5,
            Self::ClipboardPaste => 6,
            Self::UnmarkAll => 7,
            Self::InvertMarks => 8,
            Self::SwitchPanel => 9,
            Self::ContextMenu => 10,
            Self::Rename => 11,
            Self::Copy => 12,
            Self::Move => 13,
            Self::NewFolder => 14,
            Self::Delete => 15,
            Self::Refresh => 16,
            Self::SelectFirst => 17,
            Self::SelectLast => 18,
            Self::MarkAll => 19,
            Self::Search => 20,
            Self::ExitSearch => 21,
            Self::MarkByExtension => 22,
            Self::MarkByName => 23,
            Self::MediaPreview => 24,
            Self::ToggleKeyboardHelp => 25,
            Self::ShortcutList => 26,
            Self::CommandPalette => 27,
            Self::Filter => 28,
            Self::Favorites => 29,
            Self::ToggleFavorite => 30,
            Self::FavoriteSlot(slot) => (if slot < 10 { 40 } else { 117 }) + slot as WPARAM,
            Self::AssignFavoriteSlot(slot) => (if slot < 10 { 50 } else { 119 }) + slot as WPARAM,
            Self::GoToPath => 60,
            Self::DrivePicker(panel) => 61 + panel as WPARAM,
            Self::HistoryBack => 63,
            Self::HistoryForward => 64,
            Self::Properties => 65,
            Self::FilePreview => 66,
            Self::EditFile => 67,
            Self::NewTextFile => 68,
            Self::FileApplications => 69,
            Self::QuickFileApplication => 70,
            Self::WindowsOpenWith => 71,
            Self::CheckUpdate => 72,
            Self::MediaUpdate => 154,
            Self::SystemContextMenu => 73,
            Self::CopyPath => 74,
            Self::WindowsShare => 75,
            Self::PasteToFolder => 76,
            Self::CopyToFolder => 77,
            Self::MoveToFolder => 78,
            Self::Preferences => 79,
            Self::DeletePermanently => 80,
            Self::FileDetails => 81,
            Self::RecentFiles => 82,
            Self::ChangedFiles => 83,
            Self::PreviousSameExtension => 85,
            Self::NextSameExtension => 86,
            Self::BackgroundAudio(index) => 87 + index as WPARAM,
            Self::ConvertDocument => 94,
            Self::QuickFilters => 95,
            Self::ClearPanelFilter => 96,
            Self::QuickFilterSlot(digit) => 96 + digit as WPARAM,
            Self::ReadContainingFolder => 106,
            Self::ShowResultFolder => 107,
            Self::GoToDocuments => 108,
            Self::GoToDownloads => 109,
            Self::FileDates => 110,
            Self::Sort(by) => 111 + by as WPARAM,
            Self::UndoFileOperation => 117,
            Self::GoToCloud(cloud_folders::Provider::OneDrive) => 118,
            Self::GoToCloud(cloud_folders::Provider::GoogleDrive) => 119,
            Self::GoToCloud(cloud_folders::Provider::ICloudDrive) => 120,
            Self::ConfigureCloudFolders => 121,
            Self::GoToCloud(cloud_folders::Provider::Dropbox) => 122,
            Self::CopyToCloud(cloud_folders::Provider::ICloudDrive) => 123,
            Self::CopyToCloud(cloud_folders::Provider::GoogleDrive) => 124,
            Self::CopyToCloud(cloud_folders::Provider::Dropbox) => 125,
            Self::CopyToCloud(cloud_folders::Provider::OneDrive) => 126,
            Self::MoveToCloud(provider) => 131 + provider as WPARAM,
            Self::CloudWindowsMenu(provider) => 135 + provider as WPARAM,
            Self::GoToProfile => 139,
            Self::DeferFiles => 140,
            Self::DeferredFiles => 141,
            Self::RevealInExplorer => 142,
            Self::CloudLinks => 143,
            Self::ExtendSelection(forward) => 144 + forward as WPARAM,
            Self::SelectPage(forward) => 146 + forward as WPARAM,
            Self::CreateArchive => 148,
            Self::ExtractArchive => 149,
            Self::ExtendToEdge(last) => 150 + last as WPARAM,
            Self::JumpMarked(forward) => 152 + forward as WPARAM,
        }
    }
}

#[derive(Default, Clone, Copy)]
struct ItemCounts {
    files: usize,
    directories: usize,
    bytes: u64,
}

impl ItemCounts {
    fn add(&mut self, other: Self) {
        self.files += other.files;
        self.directories += other.directories;
        self.bytes = self.bytes.saturating_add(other.bytes);
    }

    fn added(mut self, other: Self) -> Self {
        self.add(other);
        self
    }

    fn scaled(self, ratio: f64) -> Self {
        let ratio = ratio.clamp(0.0, 1.0);
        Self {
            files: ((self.files as f64) * ratio).round() as usize,
            directories: ((self.directories as f64) * ratio).round() as usize,
            bytes: ((self.bytes as f64) * ratio).round() as u64,
        }
    }
}

struct InputDialogState {
    owner: HWND,
    password: bool,
    preserve_name: bool,
    prompt: String,
    prompt_lines: Vec<String>,
    accept_label: &'static str,
    cancel_label: &'static str,
    initial: String,
    result: Option<String>,
    done: bool,
    accepted: bool,
    prompt_hwnd: HWND,
    edit_hwnd: HWND,
    ok_hwnd: HWND,
    cancel_hwnd: HWND,
}

enum SearchDialogResult {
    Search { pattern: String, recursive: bool },
    ChangeScope(String),
    ShowHistory(String),
    ShowSavedSearches(String),
}

#[derive(Default)]
struct SearchDialogState {
    owner: HWND,
    recursive: bool,
    initial: String,
    result: Option<SearchDialogResult>,
    done: bool,
    prompt_lines: Vec<String>,
    prompt_hwnd: HWND,
    edit_hwnd: HWND,
    local_hwnd: HWND,
    recursive_hwnd: HWND,
    scope_hwnd: HWND,
    history_hwnd: HWND,
    saved_hwnd: HWND,
    cancel_hwnd: HWND,
}

impl SearchDialogState {
    unsafe fn move_focus(&self, current: HWND, previous: bool) {
        let order = [
            self.prompt_hwnd,
            self.edit_hwnd,
            self.recursive_hwnd,
            self.local_hwnd,
            self.scope_hwnd,
            self.history_hwnd,
            self.saved_hwnd,
            self.cancel_hwnd,
        ];
        let order: Vec<_> = order.into_iter().filter(|hwnd| !hwnd.is_null()).collect();
        focus_in_order(&order, current, previous);
    }
}

struct NetworkDialogState {
    owner: HWND,
    accept_label: &'static str,
    taken: Vec<String>,
    dropdown_selection: Option<(HWND, usize)>,
    initial: NetworkResource,
    result: Option<NetworkResource>,
    done: bool,
    accepted: bool,
    prompt_lines: Vec<String>,
    info_hwnd: HWND,
    protocol_hwnd: HWND,
    host_hwnd: HWND,
    username_hwnd: HWND,
    password_hwnd: HWND,
    ssh_key_label_hwnd: HWND,
    ssh_key_hwnd: HWND,
    ssh_key_browse_hwnd: HWND,
    directory_hwnd: HWND,
    display_name_hwnd: HWND,
    anonymous_hwnd: HWND,
    ok_hwnd: HWND,
    cancel_hwnd: HWND,
}

#[derive(Clone)]
struct SftpPermissionChange {
    mode: Option<String>,
    owner: Option<String>,
    recursive: bool,
}

struct SftpPermissionsDialogState {
    owner: HWND,
    result: Option<SftpPermissionChange>,
    done: bool,
    accepted: bool,
    prompt_lines: Vec<String>,
    info_hwnd: HWND,
    mode_hwnd: HWND,
    owner_hwnd: HWND,
    recursive_hwnd: HWND,
    permission_hwnds: [HWND; 9],
    mode_from_boxes: bool,
    ok_hwnd: HWND,
    cancel_hwnd: HWND,
}

struct DiscoveryDialogState {
    owner: HWND,
    result: Option<DiscoveredServer>,
    done: bool,
    servers: Vec<DiscoveredServer>,
    prompt_lines: Vec<String>,
    info_hwnd: HWND,
    list_hwnd: HWND,
    add_hwnd: HWND,
    cancel_hwnd: HWND,
}

#[derive(Clone)]
struct ArchiveCreateOptions {
    format: ArchiveFormat,
    name: String,
    compression_level: u8,
    encrypted: bool,
    encryption: String,
    password: String,
    volume_size: String,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum ArchiveFormat {
    SevenZip,
    Zip,
    Tar,
    TarGz,
    TarBz2,
    TarXz,
    Gzip,
    Bzip2,
    Xz,
    Wim,
}

impl ArchiveFormat {
    const ALL: [Self; 10] = [
        Self::SevenZip,
        Self::Zip,
        Self::Tar,
        Self::TarGz,
        Self::TarBz2,
        Self::TarXz,
        Self::Gzip,
        Self::Bzip2,
        Self::Xz,
        Self::Wim,
    ];

    const fn label(self) -> &'static str {
        match self {
            Self::SevenZip => "7z",
            Self::Zip => "zip",
            Self::Tar => "tar",
            Self::TarGz => "tar.gz",
            Self::TarBz2 => "tar.bz2",
            Self::TarXz => "tar.xz",
            Self::Gzip => "gzip (.gz, jeden plik)",
            Self::Bzip2 => "bzip2 (.bz2, jeden plik)",
            Self::Xz => "xz (.xz, jeden plik)",
            Self::Wim => "wim",
        }
    }

    const fn extension(self) -> &'static str {
        match self {
            Self::SevenZip => "7z",
            Self::Zip => "zip",
            Self::Tar => "tar",
            Self::TarGz => "tar.gz",
            Self::TarBz2 => "tar.bz2",
            Self::TarXz => "tar.xz",
            Self::Gzip => "gz",
            Self::Bzip2 => "bz2",
            Self::Xz => "xz",
            Self::Wim => "wim",
        }
    }

    const fn seven_zip_type(self) -> &'static str {
        match self {
            Self::SevenZip => "7z",
            Self::Zip => "zip",
            Self::Tar | Self::TarGz | Self::TarBz2 | Self::TarXz => "tar",
            Self::Gzip => "gzip",
            Self::Bzip2 => "bzip2",
            Self::Xz => "xz",
            Self::Wim => "wim",
        }
    }

    const fn compressed_tar_codec(self) -> Option<&'static str> {
        match self {
            Self::TarGz => Some("gzip"),
            Self::TarBz2 => Some("bzip2"),
            Self::TarXz => Some("xz"),
            _ => None,
        }
    }

    const fn is_single_file_compressor(self) -> bool {
        matches!(self, Self::Gzip | Self::Bzip2 | Self::Xz)
    }

    const fn supports_encryption(self) -> bool {
        matches!(self, Self::SevenZip | Self::Zip)
    }

    fn from_index(index: usize) -> Self {
        Self::ALL.get(index).copied().unwrap_or(Self::SevenZip)
    }
}

#[derive(Clone, Copy)]
enum ExtractMode {
    Here,
    NamedFolder,
    OtherPanel,
}

struct ArchiveCreateDialogState {
    owner: HWND,
    base_dir: PathBuf,
    initial_name: String,
    single_file_source: bool,
    dropdown_selection: Option<(HWND, usize)>,
    result: Option<ArchiveCreateOptions>,
    done: bool,
    accepted: bool,
    prompt_lines: Vec<String>,
    info_hwnd: HWND,
    format_hwnd: HWND,
    name_hwnd: HWND,
    level_hwnd: HWND,
    encrypted_hwnd: HWND,
    encryption_hwnd: HWND,
    password_hwnd: HWND,
    volume_hwnd: HWND,
    ok_hwnd: HWND,
    cancel_hwnd: HWND,
}

struct OperationPromptState {
    owner: HWND,
    lines: Vec<String>,
    done: bool,
    result: i32,
    buttons: Vec<DialogButton>,
    details: bool,
    content_height: i32,
    ready: bool,
    info_hwnd: HWND,
    button_hwnds: Vec<HWND>,
    chosen_number: Option<usize>,
    return_focus: HWND,
    require_enter: bool,
}

struct ProgressDialogState {
    spoken_progress: progress_io::SpokenProgress,
    owner: HWND,
    lines: Vec<String>,
    done: bool,
    running: bool,
    options: ProgressDialogOptions,
    cancel_flag: Arc<AtomicBool>,
    receiver: Receiver<ProgressEvent>,
    conflict_response_sender: Sender<ConflictChoice>,
    shared_outcome: Arc<Mutex<WorkerOutcome>>,
    info_hwnd: HWND,
    action_hwnd: HWND,
    current_line: usize,
}

#[derive(Clone, Copy)]
struct DialogButton {
    id: i32,
    label: &'static str,
    is_default: bool,
}

#[derive(Clone, Copy, Default)]
struct ProgressDialogOptions {
    auto_close_on_success: bool,
    auto_close_on_cancel: bool,
    auto_close_on_retryable_error: bool,
    defer_open: bool,
    details_on_request: bool,
}

impl ProgressDialogOptions {
    fn file_transfer() -> Self {
        Self {
            auto_close_on_success: true,
            auto_close_on_cancel: true,
            auto_close_on_retryable_error: true,
            defer_open: true,
            details_on_request: true,
        }
    }

    // The caller reports the outcome once the window has closed.
    fn archive_task() -> Self {
        Self { auto_close_on_success: true, auto_close_on_cancel: true, ..Self::default() }
    }

    fn preparation() -> Self {
        Self { auto_close_on_retryable_error: false, ..Self::file_transfer() }
    }

    fn closes_for_sftp_retry(self, outcome: &WorkerOutcome) -> bool {
        self.auto_close_on_retryable_error
            && matches!(outcome, WorkerOutcome::Error(message) if is_sftp_retry_message(message))
    }
}

struct PanelLoadMessage {
    automatic: bool,
    search_report: Option<wide_search::SearchReport>,
    panel_index: usize,
    generation: u64,
    partition_status: Option<partition_browser::Status>,
    entries: Vec<PanelEntry>,
    first_chunk: bool,
    last_chunk: bool,
    stale: bool,
    sort: PanelSort,
    error: Option<io::Error>,
}

#[derive(Clone)]
enum MediaPreviewSource {
    Online { path: PathBuf, name: String, item: downloads::Item },
    Local {
        path: PathBuf,
        name: String,
    },
    Archive {
        archive: PathBuf,
        path: PathBuf,
        name: String,
        size: Option<u64>,
    },
    Remote {
        remote: RemoteLocation,
        path: PathBuf,
        name: String,
        stream_url: Option<String>,
    },
}

enum PreparedMediaPreview {
    File(Arc<transfer_io::WorkingFile>),
    Url(String),
}

enum MediaPreviewCommand {
    Play {
        id: u64,
        source: MediaPreviewSource,
        cancel_flag: Arc<AtomicBool>,
        feedback: Option<media_window::Feedback>,
        resume_at: Option<u64>,
        cached_file: Option<Arc<transfer_io::WorkingFile>>,
    },
    Transport { id: u64, transport: media_window::Transport },
    ClipPosition {
        id: u64, point: audio_clip::Point, window: usize, file: audio_clip::PlaybackFile,
    },
    InspectFile(file_details::MediaRequest),
    Stop,
    Shutdown,
}

enum MediaPreviewEvent {
    Started { id: u64, name: String },
    Finished { id: u64 },
    Error { id: u64, message: String },
    FileInspected(file_details::MediaRequest, String),
    BackgroundTransport { id: u64, feedback: media_window::ControlFeedback },
}

#[derive(PartialEq, Eq)]
enum PreviewSignature {
    Online(downloads::Item),
    Local(PathBuf),
    Archive(PathBuf, PathBuf),
    Remote(String, PathBuf),
}

struct MediaPreviewController {
    sender: Sender<MediaPreviewCommand>,
    event_sender: Sender<MediaPreviewEvent>,
    receiver: Receiver<MediaPreviewEvent>,
    current_id: Option<u64>,
    current_cancel: Option<Arc<AtomicBool>>,
    current_signature: Option<PreviewSignature>,
    current_feedback: Option<media_window::Feedback>,
    follow_selection: bool,
    next_id: u64,
    enabled: bool,
    active: bool,
}

struct AppState {
    hwnd: HWND,
    panels: [PanelModel; 2],
    active_panel: usize,
    status_hwnd: HWND,
    status_line: String,
    settings_startup_notice: Option<&'static str>,
    keyboard_help: bool,
    nvda: NvdaController,
    font: HFONT,
    background_brush: HBRUSH,
    panel_load_sender: Sender<PanelLoadMessage>,
    panel_load_receiver: Receiver<PanelLoadMessage>,
    settings: AppSettings,
    view_options: ViewOptions,
    discovery_cache: DiscoveryCache,
    clipboard: Option<AppClipboardState>,
    media_preview: Option<MediaPreviewController>,
    file_details_cancel: Option<Arc<AtomicBool>>,
    update: Option<application_update::UpdateState>,
    media_update: Option<media_update::Worker>,
    windows_share: Option<windows_actions::ShareSession>,
    windows_open_with: Option<Receiver<io::Result<()>>>,
    indexed_recent: indexed_recent::Snapshot,
    cloud_folders: cloud_folders::Snapshot,
    file_undo: file_undo::History,
    remote_edits: remote_edit::Sessions,
    // The outcome of the last operation, until the list it changed is read again.
    result_speech: Option<(String, Instant)>,
}

struct ProgressReporter {
    phase: progress_io::Phase,
    publication: progress_io::PublicationProgress,
    report_saved_counts: bool,
    last_percent: Option<u8>,
    sender: Sender<ProgressEvent>,
    notify_hwnd: HWND,
    cancel_flag: Arc<AtomicBool>,
    action: &'static str,
    total: ItemCounts,
    processed: ItemCounts,
    started_at: Instant,
    last_sent: Instant,
    last_lines: Vec<String>,
    status: String,
    current: Option<PathBuf>,
    destination: Option<PathBuf>,
    numbered_copies: Vec<PathBuf>,
    remote_staging_paths: Vec<String>,
    retained_versions: Vec<PathBuf>,
    local_transfer_source: Option<PathBuf>,
    transfer_roots: cloud_folders::Snapshot,
    partial_move_destination: Option<PathBuf>,
    failed: Option<PathBuf>,
    problems: Vec<String>,
    conflict_answers: transfer_merge::SharedAnswers,
    preset_conflict: Option<(PathBuf, ConflictChoice)>,
    undo_unavailable: bool,
    replacement_requires_bin: bool,
    connections: remote_connections::RemoteConnections,
    conflict_response_receiver: Receiver<ConflictChoice>,
}

#[derive(Clone)]
enum ProgressEvent {
    DownloadMark { destination: PathBuf, answer: Sender<bool> },
    Measured(Vec<String>, Option<u8>),
    Update(Vec<String>),
    FileProblem { message: String, answer: Sender<bool> },
    Conflict {
        details: Vec<String>,
        destination: PathBuf,
        can_keep_both: bool,
        backup: ConflictBackup,
        answers: transfer_merge::SharedAnswers,
    },
    Finished {
        lines: Vec<String>,
        speech: String,
        outcome: WorkerOutcome,
    },
}

/// What the window promises about the existing item. An answer "Replace all" covers only
/// later conflicts with at least as good a backup.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum ConflictBackup {
    /// A folder on both sides. It can be joined, never replaced.
    Merge,
    /// A folder is in the way and can be neither joined nor replaced.
    Folder,
    Server,
    /// Without the Recycle Bin: other volumes, shares, downloads and administrator rights.
    Permanent,
    Cloud,
    Recycled,
    Undoable,
}

impl ConflictBackup {
    fn description(self) -> Option<&'static str> {
        match self {
            Self::Merge => Some("Połączenie zachowa pozycje, które są tylko w folderze docelowym. O zajęte nazwy plików w środku program zapyta."),
            Self::Folder => Some("Tego folderu nie można zastąpić, bo zniknęłaby jego zawartość."),
            Self::Server => Some("Po wybraniu Zastąp poprzednia wersja zostanie trwale usunięta z serwera. Nie będzie można jej przywrócić."),
            Self::Permanent => Some("Po wybraniu Zastąp poprzednia wersja zostanie trwale usunięta, bez Kosza Windows. Ctrl+Z jej nie przywróci."),
            Self::Cloud => Some("Po zastąpieniu pliku Amiga spróbuje przenieść poprzednią wersję do Kosza. Jeśli się nie uda, zachowa ją obok pod inną nazwą."),
            Self::Recycled => Some("Po wybraniu Zastąp poprzednia wersja trafi do Kosza Windows."),
            Self::Undoable => Some("Po wybraniu Zastąp poprzednia wersja trafi do Kosza Windows. Ctrl+Z może ją przywrócić."),
        }
    }
}

#[derive(Clone, PartialEq, Eq)]
enum WorkerOutcome {
    Success,
    Canceled,
    Error(String),
}

#[derive(Clone, Debug, Default, Serialize, Deserialize)]
struct PermanentDeletion {
    removed: HashSet<PathBuf>,
    changed: bool,
    uncertain: bool,
    #[serde(skip)]
    failed: Option<PathBuf>,
    /// Items left out because another program uses them, with the reason.
    #[serde(skip)]
    busy: Vec<(PathBuf, String)>,
    /// The message contains names of files, so it cannot tell why the deletion stopped.
    #[serde(skip)]
    access_refused: bool,
}

#[derive(Clone, Debug, Serialize, Deserialize)]
enum ElevatedLocalOperation {
    Rename {
        source: PathBuf,
        destination: PathBuf,
    },
    CreateDir {
        path: PathBuf,
    },
    DeleteTargets {
        targets: Vec<PathBuf>,
    },
    CopyMove {
        items: Vec<elevated_transfer::Item>,
        move_mode: bool,
    },
}

#[derive(Clone, Debug, Serialize, Deserialize)]
struct ElevatedLocalRequestFile {
    operation: ElevatedLocalOperation,
    success: Option<bool>,
    error: Option<String>,
    #[serde(default)]
    deletion: PermanentDeletion,
    #[serde(default)]
    transferred: Vec<(PathBuf, PathBuf)>,
}

impl MediaPreviewSource {
    fn path(&self) -> &Path {
        match self {
            Self::Online { path, .. } | Self::Local { path, .. } | Self::Archive { path, .. } | Self::Remote { path, .. } => path,
        }
    }

    fn name(&self) -> &str {
        match self {
            Self::Online { name, .. } | Self::Local { name, .. } | Self::Archive { name, .. } | Self::Remote { name, .. } => name,
        }
    }

    fn signature(&self) -> PreviewSignature {
        match self {
            Self::Online { item, .. } => PreviewSignature::Online(item.clone()),
            Self::Local { path, .. } => PreviewSignature::Local(path.clone()),
            Self::Archive { archive, path, .. } => PreviewSignature::Archive(archive.clone(), path.clone()),
            Self::Remote { remote, path, .. } => {
                PreviewSignature::Remote(remote.resource.stable_key(), path.clone())
            }
        }
    }
}

impl MediaPreviewController {
    fn start(hwnd: HWND) -> Self {
        let (command_sender, command_receiver) = mpsc::channel();
        let (event_sender, event_receiver) = mpsc::channel();
        let hwnd = hwnd as usize;
        let worker_events = event_sender.clone();
        thread::spawn(move || media_preview_worker(command_receiver, worker_events, hwnd));
        Self {
            sender: command_sender,
            event_sender,
            receiver: event_receiver,
            current_id: None,
            current_cancel: None,
            current_signature: None,
            current_feedback: None,
            follow_selection: false,
            next_id: 1,
            enabled: false,
            active: false,
        }
    }

    fn play(&mut self, source: MediaPreviewSource) -> u64 {
        self.stop_without_event();
        let id = self.next_id;
        self.next_id = self.next_id.wrapping_add(1).max(1);
        let signature = source.signature();
        let cancel_flag = Arc::new(AtomicBool::new(false));
        let feedback = Arc::new(Mutex::new(media_window::Snapshot::new(media_window::PlaybackStatus::Loading)));
        let _ = self.sender.send(MediaPreviewCommand::Play {
            id,
            source,
            cancel_flag: cancel_flag.clone(),
            feedback: Some(feedback.clone()),
            resume_at: None,
            cached_file: None,
        });
        self.current_id = Some(id);
        self.current_cancel = Some(cancel_flag);
        self.current_signature = Some(signature);
        self.current_feedback = Some(feedback);
        self.follow_selection = true;
        self.enabled = true;
        self.active = true;
        id
    }

    fn stop(&mut self) {
        self.enabled = false;
        self.follow_selection = false;
        self.stop_current();
    }

    fn uses_recycle_target(&self, paths: &[PathBuf]) -> bool {
        let Some(PreviewSignature::Local(playing)) = &self.current_signature else {
            return false;
        };
        // The F3 player can keep a paused file open independently of the cursor.
        // Compare whole components, including the case of accented letters on Windows.
        paths.iter().any(|target| playing.ancestors().any(|p| cloud_folders::same_path(p, target)))
    }

    fn stop_for_recycle(&mut self, paths: &[PathBuf]) {
        if self.uses_recycle_target(paths) {
            self.stop();
        }
    }

    fn stop_current(&mut self) {
        self.stop_without_event();
        let _ = self.sender.send(MediaPreviewCommand::Stop);
    }

    fn stop_without_event(&mut self) {
        if let Some(cancel) = &self.current_cancel {
            cancel.store(true, Ordering::Relaxed);
        }
        self.current_id = None;
        self.current_cancel = None;
        self.current_signature = None;
        self.current_feedback = None;
        self.active = false;
    }

    fn shutdown(&mut self) {
        self.enabled = false;
        self.stop_without_event();
        let _ = self.sender.send(MediaPreviewCommand::Shutdown);
    }

    fn drain_events(&mut self) -> Vec<MediaPreviewEvent> {
        let mut events = Vec::new();
        while let Ok(event) = self.receiver.try_recv() {
            events.push(event);
        }
        events
    }

    fn accepts_event(&self, id: u64) -> bool {
        self.current_id == Some(id)
    }

    fn background_action_available(&self, index: u8) -> bool {
        let Some(feedback) = &self.current_feedback else { return false; };
        let Some(action) = media_window::BACKGROUND_TRANSPORTS.get(usize::from(index)) else { return false; };
        action.available(&feedback.lock().unwrap_or_else(std::sync::PoisonError::into_inner))
    }

    fn mark_finished(&mut self, id: u64) {
        if self.current_id == Some(id) {
            self.current_id = None;
            self.current_cancel = None;
            self.current_signature = None;
            self.current_feedback = None;
            self.active = false;
        }
    }
}

type BassBool = i32;
type BassDword = u32;
type BassHandle = u32;
type BassQword = u64;
type BassInit =
    unsafe extern "system" fn(i32, BassDword, BassDword, HWND, *const c_void) -> BassBool;
type BassFree = unsafe extern "system" fn() -> BassBool;
type BassStreamCreateFile = unsafe extern "system" fn(
    BassBool,
    *const c_void,
    BassQword,
    BassQword,
    BassDword,
) -> BassHandle;
type BassStreamCreateUrl = unsafe extern "system" fn(
    *const c_void,
    BassQword,
    BassDword,
    *const c_void,
    *const c_void,
) -> BassHandle;
type BassStreamFree = unsafe extern "system" fn(BassHandle) -> BassBool;
type BassChannelPlay = unsafe extern "system" fn(BassHandle, BassBool) -> BassBool;
type BassChannelStop = unsafe extern "system" fn(BassHandle) -> BassBool;
type BassChannelIsActive = unsafe extern "system" fn(BassHandle) -> BassDword;
type BassErrorGetCode = unsafe extern "system" fn() -> i32;
type BassPluginLoad = unsafe extern "system" fn(*const c_void, BassDword) -> BassHandle;
type BassPluginFree = unsafe extern "system" fn(BassHandle) -> BassBool;
type BassChannelPause = unsafe extern "system" fn(BassHandle) -> BassBool;
type BassChannelGet = unsafe extern "system" fn(BassHandle, BassDword) -> BassQword;
type BassChannelSetPosition = unsafe extern "system" fn(BassHandle, BassQword, BassDword) -> BassBool;
type BassChannelBytes2Seconds = unsafe extern "system" fn(BassHandle, BassQword) -> f64;
type BassChannelSeconds2Bytes = unsafe extern "system" fn(BassHandle, f64) -> BassQword;
type BassChannelGetAttribute = unsafe extern "system" fn(BassHandle, BassDword, *mut f32) -> BassBool;
type BassChannelSetAttribute = unsafe extern "system" fn(BassHandle, BassDword, f32) -> BassBool;

const BASS_UNICODE: BassDword = 0x8000_0000;
const BASS_DEVICE_DEFAULT: i32 = -1;
const BASS_DEVICE_NO_SOUND: i32 = 0;
const BASS_ACTIVE_STOPPED: BassDword = 0;
const BASS_ACTIVE_PAUSED: BassDword = 3;
const BASS_POS_BYTE: BassDword = 0;
const BASS_STREAM_DECODE: BassDword = 0x20_0000;
const BASS_FX_FREESOURCE: BassDword = 0x1_0000;
const BASS_ATTRIB_TEMPO: BassDword = 0x1_0000;

struct BassTransport {
    pause: BassChannelPause,
    position: BassChannelGet,
    length: BassChannelGet,
    set_position: BassChannelSetPosition,
    to_seconds: BassChannelBytes2Seconds,
    to_bytes: BassChannelSeconds2Bytes,
}

impl BassTransport {
    unsafe fn load(library: &Library) -> Option<Self> {
        Some(Self {
            pause: load_bass_symbol(library, b"BASS_ChannelPause\0").ok()?,
            position: load_bass_symbol(library, b"BASS_ChannelGetPosition\0").ok()?,
            length: load_bass_symbol(library, b"BASS_ChannelGetLength\0").ok()?,
            set_position: load_bass_symbol(library, b"BASS_ChannelSetPosition\0").ok()?,
            to_seconds: load_bass_symbol(library, b"BASS_ChannelBytes2Seconds\0").ok()?,
            to_bytes: load_bass_symbol(library, b"BASS_ChannelSeconds2Bytes\0").ok()?,
        })
    }

    unsafe fn seconds(&self, stream: BassHandle, bytes: BassQword) -> Option<f64> {
        if bytes == BassQword::MAX { return None; }
        let seconds = (self.to_seconds)(stream, bytes);
        (seconds.is_finite() && seconds >= 0.0).then_some(seconds)
    }
}

struct BassRate {
    _library: Library,
    create: unsafe extern "system" fn(BassHandle, BassDword) -> BassHandle,
    get: BassChannelGetAttribute,
    set: BassChannelSetAttribute,
}

impl BassRate {
    unsafe fn load(library: &Library, path: &Path) -> Option<Self> {
        let path = path.parent()?.join("bass_fx.dll");
        let effects = Library::new(fs::canonicalize(path).ok()?).ok()?;
        Some(Self {
            create: load_bass_symbol(&effects, b"BASS_FX_TempoCreate\0").ok()?,
            _library: effects,
            get: load_bass_symbol(library, b"BASS_ChannelGetAttribute\0").ok()?,
            set: load_bass_symbol(library, b"BASS_ChannelSetAttribute\0").ok()?,
        })
    }

    unsafe fn percent(&self, stream: BassHandle) -> Option<u16> {
        let mut tempo = 0.0;
        ((self.get)(stream, BASS_ATTRIB_TEMPO, &mut tempo) != 0 && tempo.is_finite())
            .then_some((100.0 + tempo).round() as u16)
    }
}

struct BassRuntime {
    _library: Library,
    plugins: Vec<BassHandle>,
    free: BassFree,
    stream_create_file: BassStreamCreateFile,
    stream_create_url: BassStreamCreateUrl,
    stream_free: BassStreamFree,
    channel_play: BassChannelPlay,
    channel_stop: BassChannelStop,
    channel_is_active: BassChannelIsActive,
    error_get_code: BassErrorGetCode,
    plugin_free: BassPluginFree,
    transport: Option<BassTransport>,
    rate: Option<BassRate>,
}

impl BassRuntime {
    unsafe fn load(device: i32) -> io::Result<Self> {
        // Keep loading local plug-ins and the optional FX extension from the installation.
        if let Some((library, installed)) = media_update::bass_library()
            && let Ok(runtime) = Self::initialize(device, library, installed)
        {
            return Ok(runtime);
        }
        let (library, library_path) = load_bass_library()?;
        Self::initialize(device, library, library_path)
    }

    unsafe fn initialize(device: i32, library: Library, library_path: PathBuf) -> io::Result<Self> {
        let init: BassInit = load_bass_symbol(&library, b"BASS_Init\0")?;
        let free: BassFree = load_bass_symbol(&library, b"BASS_Free\0")?;
        let stream_create_file: BassStreamCreateFile =
            load_bass_symbol(&library, b"BASS_StreamCreateFile\0")?;
        let stream_create_url: BassStreamCreateUrl =
            load_bass_symbol(&library, b"BASS_StreamCreateURL\0")?;
        let stream_free: BassStreamFree = load_bass_symbol(&library, b"BASS_StreamFree\0")?;
        let channel_play: BassChannelPlay = load_bass_symbol(&library, b"BASS_ChannelPlay\0")?;
        let channel_stop: BassChannelStop = load_bass_symbol(&library, b"BASS_ChannelStop\0")?;
        let channel_is_active: BassChannelIsActive =
            load_bass_symbol(&library, b"BASS_ChannelIsActive\0")?;
        let error_get_code: BassErrorGetCode = load_bass_symbol(&library, b"BASS_ErrorGetCode\0")?;
        let plugin_load: BassPluginLoad = load_bass_symbol(&library, b"BASS_PluginLoad\0")?;
        let plugin_free: BassPluginFree = load_bass_symbol(&library, b"BASS_PluginFree\0")?;
        let transport = BassTransport::load(&library);
        let rate = BassRate::load(&library, &library_path);

        if init(device, 44_100, 0, null_mut(), null()) == 0 {
            let code = error_get_code();
            return Err(io::Error::other(format!(
                "BASS_Init: {}",
                bass_error_message(code)
            )));
        }

        let mut runtime = Self {
            _library: library,
            plugins: Vec::new(),
            free,
            stream_create_file,
            stream_create_url,
            stream_free,
            channel_play,
            channel_stop,
            channel_is_active,
            error_get_code,
            plugin_free,
            transport,
            rate,
        };
        runtime.load_plugins_near(&library_path, plugin_load);
        Ok(runtime)
    }

    unsafe fn load_plugins_near(&mut self, library_path: &Path, plugin_load: BassPluginLoad) {
        let Some(directory) = library_path
            .parent()
            .filter(|path| !path.as_os_str().is_empty())
        else {
            return;
        };
        for name in [
            "bass_aac.dll",
            "bassalac.dll",
            "bassape.dll",
            "bass_aac.dll",
            "bass_ac3.dll",
            "bassdsd.dll",
            "bassflac.dll",
            "basshls.dll",
            "bassmidi.dll",
            "bass_mpc.dll",
            "bassopus.dll",
            "bass_spx.dll",
            "bass_tta.dll",
            "basswebm.dll",
            "basswma.dll",
            "basswv.dll",
            "bassmix.dll",
        ] {
            let path = directory.join(name);
            if let Some((updated, _guard)) = media_update::bass_plugin(&path) {
                let handle = plugin_load(path_wide(&updated).as_ptr().cast(), BASS_UNICODE);
                if handle != 0 {
                    self.plugins.push(handle);
                    continue;
                }
            }
            if !path.exists() {
                continue;
            }
            let wide_path = path_wide(&path);
            let handle = plugin_load(wide_path.as_ptr() as *const c_void, BASS_UNICODE);
            if handle != 0 {
                self.plugins.push(handle);
            }
        }
    }

    unsafe fn play_file(&self, path: &Path, cancel: &AtomicBool, use_tempo: bool, resume_at: Option<u64>) -> io::Result<BassHandle> {
        let wide_path = path_wide(path);
        let open = |flags| (self.stream_create_file)(0, wide_path.as_ptr() as *const c_void, 0, 0, BASS_UNICODE | flags);
        let mut stream = 0;
        if use_tempo && let Some(rate) = &self.rate {
            let source = open(BASS_STREAM_DECODE);
            if source != 0 {
                stream = (rate.create)(source, BASS_FX_FREESOURCE);
                if stream == 0 {
                    (self.stream_free)(source);
                }
            }
        }
        if stream == 0 {
            stream = open(0);
        }
        if stream == 0 {
            let code = (self.error_get_code)();
            return Err(io::Error::other(format!(
                "BASS nie otworzył pliku: {}",
                bass_error_message(code)
            )));
        }
        if cancel.load(Ordering::Acquire) {
            (self.stream_free)(stream);
            return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
        }
        if let (Some(seconds), Some(transport)) = (resume_at, &self.transport) {
            let length = (transport.length)(stream, BASS_POS_BYTE);
            if transport.seconds(stream, length).is_some_and(|duration| (seconds as f64) < duration) {
                let bytes = (transport.to_bytes)(stream, seconds as f64);
                let _ = (transport.set_position)(stream, bytes, BASS_POS_BYTE);
            }
        }
        if (self.channel_play)(stream, 0) == 0 {
            let code = (self.error_get_code)();
            let _ = (self.stream_free)(stream);
            return Err(io::Error::other(format!(
                "BASS nie uruchomił odtwarzania: {}",
                bass_error_message(code)
            )));
        }
        Ok(stream)
    }

    unsafe fn play_url(&self, url: &str, cancel: &AtomicBool) -> io::Result<BassHandle> {
        let wide_url = wide(url);
        let stream = (self.stream_create_url)(
            wide_url.as_ptr() as *const c_void,
            0,
            BASS_UNICODE,
            null(),
            null(),
        );
        if stream == 0 {
            let code = (self.error_get_code)();
            return Err(io::Error::other(format!(
                "BASS nie otworzył strumienia: {}",
                bass_error_message(code)
            )));
        }
        if cancel.load(Ordering::Acquire) {
            (self.stream_free)(stream);
            return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
        }
        if (self.channel_play)(stream, 1) == 0 {
            let code = (self.error_get_code)();
            let _ = (self.stream_free)(stream);
            return Err(io::Error::other(format!(
                "BASS nie uruchomił strumienia: {}",
                bass_error_message(code)
            )));
        }
        Ok(stream)
    }

    unsafe fn stop_stream(&self, stream: BassHandle) {
        let _ = (self.channel_stop)(stream);
        let _ = (self.stream_free)(stream);
    }

    unsafe fn is_stream_stopped(&self, stream: BassHandle) -> bool {
        (self.channel_is_active)(stream) == BASS_ACTIVE_STOPPED
    }

    unsafe fn window_snapshot(&self, stream: BassHandle, seekable: bool) -> media_window::Snapshot {
        use media_window::{PlaybackStatus, Snapshot};
        let mut state = Snapshot::new(if (self.channel_is_active)(stream) == BASS_ACTIVE_PAUSED { PlaybackStatus::Paused } else { PlaybackStatus::Playing });
        if let Some(transport) = &self.transport {
            state.can_pause = true;
            state.position = transport.seconds(stream, (transport.position)(stream, BASS_POS_BYTE)).map(|seconds| seconds as u64);
            let duration = transport.seconds(stream, (transport.length)(stream, BASS_POS_BYTE));
            state.duration = duration.map(|seconds| seconds as u64);
            state.can_seek = seekable && state.position.is_some() && duration.is_some_and(|length| length > 0.0);
        }
        if let Ok(get) = load_bass_symbol::<BassChannelGetAttribute>(&self._library, b"BASS_ChannelGetAttribute\0") {
            let mut bitrate = 0.0;
            if get(stream, 12, &mut bitrate) != 0 && bitrate.is_finite() && bitrate >= 0.5 {
                state.bitrate = Some(bitrate.round() as u32);
            }
        }
        if let Some(rate) = &self.rate {
            state.rate = rate.percent(stream);
        }
        state
    }

    unsafe fn set_window_rate(&self, stream: BassHandle, offset: Option<i16>) -> bool {
        let Some(rate) = &self.rate else { return false; };
        let tempo = if let Some(offset) = offset {
            let Some(current) = rate.percent(stream) else { return false; };
            (i32::from(current) + i32::from(offset)).clamp(50, 200) as f32 - 100.0
        } else {
            0.0
        };
        (rate.set)(stream, BASS_ATTRIB_TEMPO, tempo) != 0
    }

    unsafe fn window_transport(&self, stream: BassHandle, action: media_window::Transport, seekable: bool) -> bool {
        use media_window::Transport;
        match action {
            Transport::ChangeRate(offset) => self.set_window_rate(stream, Some(offset)),
            Transport::ResetRate => self.set_window_rate(stream, None),
            Transport::PauseOrResume => {
                let Some(api) = &self.transport else { return false; };
                if (self.channel_is_active)(stream) == BASS_ACTIVE_PAUSED {
                    (self.channel_play)(stream, 0) != 0
                } else { (api.pause)(stream) != 0 }
            }
            Transport::Seek(_) | Transport::SeekPercent(_) | Transport::SeekBeforeEnd(_) | Transport::SeekMillis(_) if seekable => {
                let Some(api) = &self.transport else { return false; };
                let length = (api.length)(stream, BASS_POS_BYTE);
                let Some(duration) = api.seconds(stream, length) else { return false; };
                let position = match action {
                    Transport::Seek(offset) => {
                        let Some(position) = api.seconds(stream, (api.position)(stream, BASS_POS_BYTE)) else { return false; };
                        (position + f64::from(offset)).clamp(0.0, duration)
                    }
                    Transport::SeekPercent(percent) => duration * f64::from(percent) / 100.0,
                    Transport::SeekBeforeEnd(seconds) => (duration - seconds as f64).max(0.0),
                    Transport::SeekMillis(millis) => (millis as f64 / 1000.0).min(duration),
                    _ => unreachable!(),
                };
                let bytes = (api.to_bytes)(stream, position);
                bytes != BassQword::MAX && (api.set_position)(stream, bytes.min(length.saturating_sub(1)), BASS_POS_BYTE) != 0
            }
            _ => false,
        }
    }

    unsafe fn shutdown(&self) {
        for plugin in &self.plugins {
            let _ = (self.plugin_free)(*plugin);
        }
        let _ = (self.free)();
    }
}

unsafe fn load_bass_symbol<T: Copy>(library: &Library, name: &[u8]) -> io::Result<T> {
    library
        .get::<T>(name)
        .map(|symbol| *symbol)
        .map_err(|error| io::Error::other(format!("brak funkcji BASS: {error}")))
}

unsafe fn load_bass_library() -> io::Result<(Library, PathBuf)> {
    let mut candidates = Vec::new();
    if let Ok(path) = std::env::var("AMIGAFM_BASS_DLL") {
        candidates.push(PathBuf::from(path));
    }
    if let Ok(exe) = std::env::current_exe() {
        if let Some(dir) = exe.parent() {
            candidates.push(dir.join("bass.dll"));
            candidates.push(dir.join("bass").join("bass.dll"));
        }
    }
    candidates.push(PathBuf::from("bass.dll"));
    candidates.push(PathBuf::from(r"C:\nvgt\lib\bass.dll"));
    candidates.push(PathBuf::from(r"C:\Program Files\FastPlay\lib\bass.dll"));

    let mut last_error = None;
    for candidate in candidates {
        if candidate.is_absolute() && !candidate.exists() {
            continue;
        }
        match Library::new(&candidate) {
            Ok(library) => return Ok((library, candidate)),
            Err(error) => last_error = Some(error.to_string()),
        }
    }

    Err(io::Error::new(
        io::ErrorKind::NotFound,
        format!(
            "nie znaleziono bass.dll. Umieść bass.dll obok amiga_fm.exe albo ustaw AMIGAFM_BASS_DLL.{}",
            last_error
                .map(|error| format!(" Ostatni błąd: {error}"))
                .unwrap_or_default()
        ),
    ))
}

fn bass_error_message(code: i32) -> String {
    let description = match code {
        0 => "brak błędu",
        2 => "brak pamięci",
        3 => "nie można otworzyć pliku",
        5 => "nieprawidłowy uchwyt",
        6 => "nieobsługiwany format wyjścia",
        8 => "BASS nie został zainicjalizowany",
        14 => "nieznany błąd",
        20 => "problem z urządzeniem audio",
        21 => "urządzenie nie odtwarza",
        32 => "nie można utworzyć strumienia",
        37 => "funkcja niedostępna",
        38 => "strumień jest dekodujący, nie odtwarzający",
        40 => "przekroczono limit czasu",
        41 => "BASS lub jego pluginy nie obsługują formatu pliku",
        43 => "niezgodna wersja biblioteki BASS",
        44 => "brak kodeka dla tego formatu",
        -1 => "nieznany błąd",
        _ => "błąd BASS",
    };
    format!("{description} ({code})")
}

struct CancelableFileWriter {
    file: fs::File,
    cancel_flag: Arc<AtomicBool>,
}

impl CancelableFileWriter {
    fn new(file: fs::File, cancel_flag: Arc<AtomicBool>) -> Self {
        Self { file, cancel_flag }
    }
}

impl Write for CancelableFileWriter {
    fn write(&mut self, buffer: &[u8]) -> io::Result<usize> {
        if self.cancel_flag.load(Ordering::Relaxed) {
            // io::copy retries Interrupted; a canceled preview must actually stop.
            return Err(io::Error::other("anulowano podgląd"));
        }
        self.file.write(buffer)
    }

    fn flush(&mut self) -> io::Result<()> {
        self.file.flush()
    }
}

fn media_preview_worker(
    command_receiver: Receiver<MediaPreviewCommand>,
    event_sender: Sender<MediaPreviewEvent>,
    hwnd: usize,
) {
    use media_window::{PlaybackStatus, Snapshot, Transport, refresh_feedback, set_feedback};
    let mut bass = None::<BassRuntime>;
    let mut current_stream = None::<BassHandle>;
    let mut current_process = None::<preview_player::Player>;
    let mut online = None::<stream_player::AudioPipe>;
    let mut current_file = None::<Arc<transfer_io::WorkingFile>>;
    let mut current_id = None::<u64>;
    let mut window = None::<media_window::Feedback>;
    let mut seekable = false;

    let send_event = |event: MediaPreviewEvent| {
        let _ = event_sender.send(event);
        unsafe {
            PostMessageW(hwnd as HWND, WM_MEDIA_PREVIEW_EVENT, 0, 0);
        }
    };

    let stop_current = |bass: &Option<BassRuntime>,
                        stream: &mut Option<BassHandle>,
                        process: &mut Option<preview_player::Player>,
                        file: &mut Option<Arc<transfer_io::WorkingFile>>| {
        if let (Some(runtime), Some(handle)) = (bass.as_ref(), stream.take()) {
            unsafe {
                runtime.stop_stream(handle);
            }
        }
        drop(process.take());
        drop(file.take());
    };

    loop {
        if current_stream.is_none() { online = None; }
        // With nothing to monitor, sleep until the next command.
        let command = if current_stream.is_none() && current_process.is_none() {
            command_receiver.recv().map_err(|_| mpsc::RecvTimeoutError::Disconnected)
        } else {
            let tick = if online.is_some() { 30 } else { 250 };
            command_receiver.recv_timeout(Duration::from_millis(tick))
        };
        match command {
            Ok(MediaPreviewCommand::Play {
                id,
                source,
                cancel_flag,
                feedback,
                resume_at,
                cached_file,
            }) => {
                stop_current(
                    &bass,
                    &mut current_stream,
                    &mut current_process,
                    &mut current_file,
                );
                current_id = Some(id);
                window = feedback;
                seekable = false;
                online = None;
                if cancel_flag.load(Ordering::Acquire) {
                    current_id = None;
                    continue;
                }
                if let MediaPreviewSource::Online { item, name, .. } = &source {
                    let result = (|| {
                        if bass.is_none() { bass = Some(unsafe { BassRuntime::load(BASS_DEVICE_DEFAULT)? }); }
                        stream_player::AudioPipe::preview(item, bass.as_ref().unwrap(), &cancel_flag)
                    })();
                    match result {
                        Ok((pipe, stream)) => {
                            online = Some(pipe);
                            current_stream = Some(stream);
                            set_feedback(window.as_ref(), Snapshot::new(PlaybackStatus::Playing));
                            send_event(MediaPreviewEvent::Started { id, name: name.clone() });
                        }
                        Err(error) => {
                            current_id = None;
                            if !cancel_flag.load(Ordering::Acquire) {
                                set_feedback(window.as_ref(), Snapshot::new(PlaybackStatus::Failed));
                                send_event(MediaPreviewEvent::Error { id, message: error.to_string() });
                            }
                        }
                    }
                    continue;
                }
                let prepared = match cached_file {
                    Some(file) => Ok(PreparedMediaPreview::File(file)),
                    None => prepare_media_preview_source(&source, cancel_flag.clone()),
                };
                match prepared {
                    Ok(prepared) => {
                        if cancel_flag.load(Ordering::Relaxed) {
                            send_event(MediaPreviewEvent::Finished { id });
                            current_id = None;
                            continue;
                        }
                        let mut bass_error = None::<String>;
                        if bass.is_none() {
                            match unsafe { BassRuntime::load(BASS_DEVICE_DEFAULT) } {
                                Ok(runtime) => bass = Some(runtime),
                                Err(error) => bass_error = Some(error.to_string()),
                            }
                        }
                        let mut started = false;
                        if let Some(runtime) = bass.as_ref() {
                            let play_result = match &prepared {
                                PreparedMediaPreview::File(file) => unsafe {
                                    runtime.play_file(&file.path, &cancel_flag, window.is_some(), resume_at)
                                },
                                PreparedMediaPreview::Url(url) => unsafe {
                                    runtime.play_url(url, &cancel_flag)
                                },
                            };
                            match play_result {
                                Ok(stream) => {
                                    current_stream = Some(stream);
                                    current_file = match &prepared {
                                        PreparedMediaPreview::File(file) => Some(Arc::clone(file)),
                                        PreparedMediaPreview::Url(_) => None,
                                    };
                                    seekable = current_file.is_some();
                                    started = true;
                                    if window.is_some() {
                                        set_feedback(window.as_ref(), unsafe { runtime.window_snapshot(stream, seekable) });
                                    }
                                    send_event(MediaPreviewEvent::Started {
                                        id,
                                        name: source.name().to_string(),
                                    });
                                }
                                Err(error) => bass_error = Some(error.to_string()),
                            }
                        }
                        if !started {
                            if cancel_flag.load(Ordering::Acquire) {
                                current_id = None;
                                continue;
                            }
                            if matches!(source, MediaPreviewSource::Archive { .. }) {
                                send_event(MediaPreviewEvent::Error {
                                    id,
                                    message: "Nie można odtworzyć tego nagrania z archiwum w podglądzie.".to_owned(),
                                });
                                set_feedback(window.as_ref(), Snapshot::new(PlaybackStatus::Failed));
                                current_id = None;
                                continue;
                            }
                            let target = match &prepared {
                                PreparedMediaPreview::File(file) => {
                                    file.path.display().to_string()
                                }
                                PreparedMediaPreview::Url(url) => url.clone(),
                            };
                            match start_hidden_media_process_target(&target) {
                                Ok(child) => {
                                    current_process = Some(child);
                                    set_feedback(window.as_ref(), Snapshot::new(PlaybackStatus::Playing));
                                    current_file = match prepared {
                                        PreparedMediaPreview::File(file) => Some(file),
                                        PreparedMediaPreview::Url(_) => None,
                                    };
                                    send_event(MediaPreviewEvent::Started {
                                        id,
                                        name: source.name().to_string(),
                                    });
                                }
                                Err(error) => {
                                    let message = match bass_error {
                                        Some(bass_error) => {
                                            format!("{bass_error}; fallback ffplay/mpv: {error}")
                                        }
                                        None => error.to_string(),
                                    };
                                    send_event(MediaPreviewEvent::Error { id, message });
                                    set_feedback(window.as_ref(), Snapshot::new(PlaybackStatus::Failed));
                                    current_id = None;
                                }
                            }
                        }
                    }
                    Err(error) if error.kind() == io::ErrorKind::Interrupted => {
                        send_event(MediaPreviewEvent::Finished { id });
                        set_feedback(window.as_ref(), Snapshot::new(PlaybackStatus::Stopped));
                        current_id = None;
                    }
                    Err(error) => {
                        send_event(MediaPreviewEvent::Error {
                            id,
                            message: error.to_string(),
                        });
                        set_feedback(window.as_ref(), Snapshot::new(PlaybackStatus::Failed));
                        current_id = None;
                    }
                }
            }
            Ok(MediaPreviewCommand::Transport { id, transport }) if current_id == Some(id) && window.is_some() => {
                if matches!(transport, Transport::Stop) {
                    stop_current(&bass, &mut current_stream, &mut current_process, &mut current_file);
                    set_feedback(window.take().as_ref(), Snapshot::new(PlaybackStatus::Stopped));
                    current_id = None;
                } else if let (Some(runtime), Some(stream)) = (bass.as_ref(), current_stream) {
                    let succeeded = unsafe { runtime.window_transport(stream, transport, seekable) };
                    let mut state = unsafe { runtime.window_snapshot(stream, seekable) };
                    state.control_feedback = state.transport_feedback(transport, succeeded);
                    if let Some(feedback) = state.control_feedback.clone() {
                        send_event(MediaPreviewEvent::BackgroundTransport { id, feedback });
                    } else if succeeded && transport == Transport::PauseOrResume {
                        let message = if state.status == PlaybackStatus::Paused { "Wstrzymano" } else { "Wznowiono" };
                        send_event(MediaPreviewEvent::BackgroundTransport { id, feedback: media_window::ControlFeedback::Action(message.to_owned()) });
                    }
                    set_feedback(window.as_ref(), state);
                }
            }
            Ok(MediaPreviewCommand::Transport { .. }) => {}
            Ok(MediaPreviewCommand::ClipPosition { id, point, window: hwnd, file }) => {
                let millis = if current_id == Some(id) && window.is_some() && seekable
                    && let (Some(api), Some(stream)) = (bass.as_ref().and_then(|runtime| runtime.transport.as_ref()), current_stream)
                {
                    unsafe { api.seconds(stream, (api.position)(stream, BASS_POS_BYTE)) }
                        .map_or(-1, |seconds| (seconds * 1000.0).round() as isize)
                } else {
                    -1
                };
                if millis >= 0 {
                    *file.lock().unwrap_or_else(std::sync::PoisonError::into_inner) = current_file.clone();
                }
                unsafe { PostMessageW(hwnd as HWND, media_window::clip_position_message(point), id as usize, millis); }
            }
            Ok(MediaPreviewCommand::InspectFile(request)) => {
                if let Some(details) = request.inspect(bass.as_ref()) {
                    send_event(MediaPreviewEvent::FileInspected(request, details));
                }
            }
            Ok(MediaPreviewCommand::Stop) => {
                stop_current(
                    &bass,
                    &mut current_stream,
                    &mut current_process,
                    &mut current_file,
                );
                set_feedback(window.take().as_ref(), Snapshot::new(PlaybackStatus::Stopped));
                current_id = None;
            }
            Ok(MediaPreviewCommand::Shutdown) | Err(mpsc::RecvTimeoutError::Disconnected) => {
                stop_current(
                    &bass,
                    &mut current_stream,
                    &mut current_process,
                    &mut current_file,
                );
                if let Some(runtime) = &bass {
                    unsafe {
                        runtime.shutdown();
                    }
                }
                audio_summary::shutdown();
                break;
            }
            Err(mpsc::RecvTimeoutError::Timeout) => {
                if let (Some(runtime), Some(stream), Some(id)) =
                    (bass.as_ref(), current_stream, current_id)
                {
                    if let Some(pipe) = &mut online { unsafe { pipe.pump(stream); } }
                    if unsafe { runtime.is_stream_stopped(stream) } {
                        stop_current(
                            &bass,
                            &mut current_stream,
                            &mut current_process,
                            &mut current_file,
                        );
                        current_id = None;
                        set_feedback(window.take().as_ref(), Snapshot::new(PlaybackStatus::Ended));
                        send_event(MediaPreviewEvent::Finished { id });
                    } else if let Some(feedback) = &window {
                        refresh_feedback(feedback, unsafe { runtime.window_snapshot(stream, seekable) });
                    }
                }
                if let (Some(child), Some(id)) = (current_process.as_mut(), current_id) {
                    if child.finished() {
                        stop_current(
                            &bass,
                            &mut current_stream,
                            &mut current_process,
                            &mut current_file,
                        );
                        current_id = None;
                        set_feedback(window.take().as_ref(), Snapshot::new(PlaybackStatus::Ended));
                        send_event(MediaPreviewEvent::Finished { id });
                    }
                }
            }
        }
    }
}

fn start_hidden_media_process_target(target: &str) -> io::Result<preview_player::Player> {
    preview_player::Player::spawn(
        "ffplay.exe",
        &["-nodisp", "-autoexit", "-loglevel", "quiet", "-i", target],
    )
    .or_else(|first| {
        preview_player::Player::spawn(
            "mpv.exe",
            &[
                "--no-video",
                "--really-quiet",
                "--force-window=no",
                "--",
                target,
            ],
        )
        .map_err(|second| {
            io::Error::other(format!(
                "nie udało się uruchomić ffplay ({first}) ani mpv ({second})"
            ))
        })
    })
}

fn prepare_media_preview_source(
    source: &MediaPreviewSource,
    cancel_flag: Arc<AtomicBool>,
) -> io::Result<PreparedMediaPreview> {
    let file = |path, temporary| PreparedMediaPreview::File(Arc::new(transfer_io::WorkingFile { path, temporary }));
    match source {
        MediaPreviewSource::Online { .. } => Err(io::Error::other("Podgląd online wymaga strumienia.")),
        MediaPreviewSource::Local { path, .. } => Ok(file(path.clone(), false)),
        MediaPreviewSource::Archive { archive, path, size, .. } => {
            let extension = path.extension().and_then(OsStr::to_str).unwrap_or("bin");
            let copy = unique_temp_file_path("AmigaFmPreview", &format!("nagranie-z-archiwum.{extension}"))?;
            extract_archive_copy(archive, path, *size, &copy, &cancel_flag)?;
            Ok(file(copy, true))
        }
        MediaPreviewSource::Remote {
            remote,
            path,
            stream_url,
            ..
        } => {
            if let Some(url) = stream_url {
                return Ok(PreparedMediaPreview::Url(url.clone()));
            }
            let local_path = download_remote_file_to_temp_for_preview(remote, path, cancel_flag)?;
            Ok(file(local_path, true))
        }
    }
}

impl AppState {
    fn new() -> io::Result<Self> {
        let (settings, notice) = load_settings();
        let mut app = Self::with_settings(settings)?;
        app.settings_startup_notice = notice;
        Ok(app)
    }

    fn with_settings(mut settings: AppSettings) -> io::Result<Self> {
        settings.migrate_network_profile_ids();
        let fallback_dir = std::env::current_dir().unwrap_or_else(|_| PathBuf::from("C:\\"));
        let (left_location, left_fallback) =
            startup_panel_location(settings.left_panel_location.clone());
        let (right_location, right_fallback) =
            startup_panel_location(settings.right_panel_location.clone());
        let left_last_filesystem =
            last_filesystem_path_for_startup(settings.left_panel_location.as_ref(), &fallback_dir);
        let right_last_filesystem =
            last_filesystem_path_for_startup(settings.right_panel_location.as_ref(), &fallback_dir);
        let left = PanelModel::new("LEWY", left_location, left_last_filesystem, left_fallback)?;
        let right = PanelModel::new(
            "PRAWY",
            right_location,
            right_last_filesystem,
            right_fallback,
        )?;
        let nvda = NvdaController::new();
        let (panel_load_sender, panel_load_receiver) = mpsc::channel();
        let status_line = if nvda.is_available() {
            "NVDA podłączone".to_string()
        } else {
            "NVDA niedostępne".to_string()
        };

        let font = unsafe {
            CreateFontW(
                -20,
                0,
                0,
                0,
                FW_BOLD as i32,
                0,
                0,
                0,
                DEFAULT_CHARSET.into(),
                OUT_DEFAULT_PRECIS.into(),
                CLIP_DEFAULT_PRECIS.into(),
                CLEARTYPE_QUALITY.into(),
                (DEFAULT_PITCH | FF_MODERN) as u32,
                wide("Consolas").as_ptr(),
            )
        };

        let background_brush = unsafe { CreateSolidBrush(BLACK) };

        Ok(Self {
            hwnd: null_mut(),
            panels: [left, right],
            active_panel: 0,
            status_hwnd: null_mut(),
            status_line,
            settings_startup_notice: None,
            keyboard_help: false,
            nvda,
            font,
            background_brush,
            panel_load_sender,
            panel_load_receiver,
            settings: settings.clone(),
            view_options: settings.view_options,
            discovery_cache: settings.discovery_cache.clone(),
            clipboard: None,
            media_preview: None,
            file_details_cancel: None,
            update: None,
            media_update: None,
            windows_share: None,
            windows_open_with: None,
            indexed_recent: indexed_recent::Snapshot::default(),
            cloud_folders: cloud_folders::Snapshot::default(),
            file_undo: file_undo::History::default(),
            remote_edits: remote_edit::Sessions::default(),
            result_speech: None,
        })
    }

    fn save_settings(&mut self) -> io::Result<()> {
        self.settings.view_options = self.view_options;
        self.settings.discovery_cache = self.discovery_cache.clone();
        self.settings.left_panel_location = Some(self.panels[0].saved_location().clone());
        self.settings.right_panel_location = Some(self.panels[1].saved_location().clone());
        save_settings_file(&self.settings)
    }

    fn save_settings_or_report(&mut self) {
        if let Err(error) = self.save_settings() {
            self.report_error(error);
        }
    }

    unsafe fn settings_copy_path(&mut self, title: &str, accept: &'static str) -> Option<PathBuf> {
        let suggested = panel_navigation::windows_folder(&windows::Win32::UI::Shell::FOLDERID_Documents)
            .ok().or_else(|| self.panels[self.active_panel].current_dir_owned()).unwrap_or_default()
            .join("AmigaFM-ustawienia.json");
        let text = show_input_dialog_with_labels(self.hwnd, InputDialogLabels {
            title,
            field: "Ścieżka do pliku kopii",
            instructions: Some("Wpisz lub wklej pełną ścieżkę pliku JSON."),
            accept,
            cancel: "&Anuluj",
        }, &suggested.to_string_lossy(), Some(&self.nvda))?;
        let path = PathBuf::from(text.trim().trim_matches('"'));
        if !path.is_absolute() {
            self.notify("Podaj pełną ścieżkę do pliku kopii");
            return None;
        }
        Some(path)
    }

    unsafe fn export_settings(&mut self) {
        let Some(destination) = self.settings_copy_path("Zapisz kopię ustawień", "&Zapisz") else { return; };
        let profile = settings_file_path();
        let same_directory = destination.parent().and_then(|path| path.canonicalize().ok())
            == profile.parent().and_then(|path| path.canonicalize().ok());
        if same_directory {
            self.notify("Wybierz folder poza katalogiem bieżącej konfiguracji Amiga FM");
            return;
        }
        if destination.exists() && !show_operation_prompt(self.hwnd, "Zastąp kopię ustawień", vec![
            format!("Zastąpić plik {}?", destination.display()),
        ], Some(&self.nvda)) {
            return;
        }
        let result = self.save_settings().and_then(|()| fs::read(&profile))
            .and_then(|bytes| settings_io::write_settings(&destination, &bytes));
        match result {
            Ok(()) => self.notify("Zapisano kopię ustawień"),
            Err(error) => self.report_error(format!("Nie można zapisać kopii ustawień. {error}")),
        }
    }

    unsafe fn import_settings(&mut self) {
        let Some(source) = self.settings_copy_path("Wczytaj kopię ustawień Amiga FM", "&Wczytaj") else { return; };
        let document = match read_settings_document(&source) {
            Ok(document) => document,
            Err(error) => return self.report_error(error),
        };
        if !show_operation_prompt(self.hwnd, "Wczytaj kopię ustawień", vec![
            "Wybrane ustawienia zostaną wczytane po ponownym uruchomieniu Amiga FM.".into(),
            "Zachowamy kopię dotychczasowych ustawień.".into(),
        ], Some(&self.nvda)) {
            return;
        }
        let result = self.save_settings().and_then(|()| {
            let bytes = serde_json::to_vec_pretty(&document).map_err(io::Error::other)?;
            settings_io::write_settings(&settings_io::restore_path(&settings_file_path()), &bytes)
        });
        match result {
            Ok(()) => self.notify("Kopia jest gotowa. Uruchom Amiga FM ponownie"),
            Err(error) => self.report_error(format!("Nie można przygotować kopii ustawień. {error}")),
        }
    }

    unsafe fn initialize_window(&mut self, hwnd: HWND) -> Result<(), String> {
        self.hwnd = hwnd;
        self.media_preview = Some(MediaPreviewController::start(hwnd));
        self.create_menu();
        self.create_controls()?;
        self.refresh_all().map_err(|error| error.to_string())?;
        self.update_status_control();
        SetFocus(self.panels[0].list_hwnd);
        self.announce_selection();
        if let Some(notice) = self.settings_startup_notice.take() {
            self.notify_non_interrupting(notice);
        }
        Ok(())
    }

    unsafe fn create_menu(&self) {
        let shortcuts = &self.settings.keyboard_shortcuts;
        let menu = CreateMenu();
        let file_menu = CreatePopupMenu();
        let edit_menu = CreatePopupMenu();
        let mark_menu = CreatePopupMenu();
        let view_menu = CreatePopupMenu();
        let options_menu = CreatePopupMenu();
        let favorites_menu = CreatePopupMenu();
        let navigation_menu = CreatePopupMenu();
        let help_menu = CreatePopupMenu();
        let old_menu = if self.hwnd.is_null() {
            null_mut()
        } else {
            GetMenu(self.hwnd)
        };
        append_file_menu_core(
            file_menu, shortcuts, panel_commands::CLOUD_COPY_COMMANDS.iter(),
            panel_commands::CLOUD_MOVE_COMMANDS.iter(), panel_commands::CLOUD_WINDOWS_COMMANDS.iter(),
            true, false,
        );
        AppendMenuW(file_menu, MF_SEPARATOR, 0, null());
        append_panel_command(file_menu, &panel_commands::RECENT_FILES, shortcuts);
        append_panel_command(file_menu, &panel_commands::CHANGED_FILES, shortcuts);
        AppendMenuW(file_menu, MF_STRING, IDM_WEBDAV_COPIES as usize, wide(remote_edit::COPIES_LABEL).as_ptr());
        let transport_menu = CreatePopupMenu();
        for command in &panel_commands::BACKGROUND_AUDIO {
            append_panel_command(transport_menu, command, shortcuts);
        }
        AppendMenuW(file_menu, MF_POPUP, transport_menu as usize, wide("Sterowanie audio w tle").as_ptr());
        AppendMenuW(file_menu, MF_SEPARATOR, 0, null());
        AppendMenuW(file_menu, MF_STRING, IDM_DOWNLOAD_LINK as usize, wide("Pobierz z linku...").as_ptr());
        AppendMenuW(file_menu, MF_STRING, IDM_DOWNLOAD_MEDIA as usize, wide("Pobierz multimedia...").as_ptr());
        AppendMenuW(file_menu, MF_SEPARATOR, 0, null());
        AppendMenuW(
            file_menu,
            MF_STRING,
            IDM_ADD_NETWORK_CONNECTION as usize,
            wide(ADD_NETWORK_CONNECTION_LABEL).as_ptr(),
        );
        AppendMenuW(
            file_menu,
            MF_STRING,
            IDM_DISCOVER_NETWORK_SERVERS as usize,
            wide("Wyszukaj serwery w sieci lokalnej").as_ptr(),
        );
        AppendMenuW(
            file_menu,
            MF_STRING,
            IDM_EDIT_NETWORK_CONNECTION as usize,
            wide(EDIT_NETWORK_CONNECTION_LABEL).as_ptr(),
        );
        AppendMenuW(
            file_menu,
            MF_STRING,
            IDM_REMOVE_NETWORK_CONNECTION as usize,
            wide("Usuń połączenie sieciowe").as_ptr(),
        );
        AppendMenuW(file_menu, MF_SEPARATOR, 0, null());
        AppendMenuW(file_menu, MF_STRING, IDM_ADMIN_APP as usize, wide("Uruchom Amiga FM w trybie administratora").as_ptr());
        AppendMenuW(
            file_menu,
            MF_STRING,
            IDM_QUIT as usize,
            wide("Zamknij\tAlt+F4").as_ptr(),
        );

        append_panel_command(edit_menu, &panel_commands::COPY_PATH, shortcuts);
        append_panel_command(edit_menu, &panel_commands::SEARCH, shortcuts);
        for (id, label, _) in wide_search::MENU_COMMANDS {
            AppendMenuW(edit_menu, MF_STRING, usize::from(*id), wide(label).as_ptr());
        }
        append_panel_command(edit_menu, &panel_commands::FILTER, shortcuts);
        append_panel_command(edit_menu, &panel_commands::QUICK_FILTERS, shortcuts);
        append_panel_command(edit_menu, &panel_commands::CLEAR_PANEL_FILTER, shortcuts);
        append_panel_command(edit_menu, &panel_commands::PREVIOUS_SAME_EXTENSION, shortcuts);
        append_panel_command(edit_menu, &panel_commands::NEXT_SAME_EXTENSION, shortcuts);
        append_panel_command(edit_menu, &panel_commands::PREVIOUS_MARKED, shortcuts);
        append_panel_command(edit_menu, &panel_commands::NEXT_MARKED, shortcuts);

        append_panel_command(mark_menu, &panel_commands::MARK_ALL, shortcuts);
        append_panel_command(mark_menu, &panel_commands::EXTEND_SELECTION_UP, shortcuts);
        append_panel_command(mark_menu, &panel_commands::EXTEND_SELECTION_DOWN, shortcuts);
        append_panel_command(mark_menu, &panel_commands::EXTEND_TO_FIRST, shortcuts);
        append_panel_command(mark_menu, &panel_commands::EXTEND_TO_LAST, shortcuts);
        AppendMenuW(
            mark_menu,
            MF_STRING,
            IDM_UNMARK_ALL as usize,
            wide("Odznacz wszystko").as_ptr(),
        );
        AppendMenuW(
            mark_menu,
            MF_STRING,
            IDM_INVERT_MARKS as usize,
            wide("Odwróć zaznaczenie").as_ptr(),
        );
        AppendMenuW(mark_menu, MF_SEPARATOR, 0, null());
        AppendMenuW(
            mark_menu,
            MF_STRING,
            IDM_MARK_EXTENSION as usize,
            wide("Zaznacz pliki po rozszerzeniu").as_ptr(),
        );
        AppendMenuW(
            mark_menu,
            MF_STRING,
            IDM_MARK_NAME as usize,
            wide("Zaznacz po nazwie lub regexie").as_ptr(),
        );
        append_panel_command(view_menu, &panel_commands::REFRESH, shortcuts);
        AppendMenuW(
            view_menu,
            MF_STRING
                | if self.view_options.show_size {
                    MF_CHECKED
                } else {
                    MF_UNCHECKED
                },
            IDM_VIEW_SIZE as usize,
            wide("Pokaż rozmiar elementu").as_ptr(),
        );
        AppendMenuW(
            view_menu,
            MF_STRING
                | if self.view_options.show_type {
                    MF_CHECKED
                } else {
                    MF_UNCHECKED
                },
            IDM_VIEW_TYPE as usize,
            wide("Pokaż typ elementu").as_ptr(),
        );
        AppendMenuW(
            view_menu,
            MF_STRING
                | if self.view_options.show_created {
                    MF_CHECKED
                } else {
                    MF_UNCHECKED
                },
            IDM_VIEW_CREATED as usize,
            wide("Pokaż datę utworzenia").as_ptr(),
        );
        AppendMenuW(
            view_menu,
            MF_STRING
                | if self.view_options.show_modified {
                    MF_CHECKED
                } else {
                    MF_UNCHECKED
                },
            IDM_VIEW_MODIFIED as usize,
            wide("Pokaż datę modyfikacji").as_ptr(),
        );
        AppendMenuW(view_menu, MF_SEPARATOR, 0, null());
        let sort = self.view_options.sort;
        for by in SortBy::MENU_ORDER {
            let submenu = CreatePopupMenu();
            append_panel_command(submenu, &panel_commands::sort_command(by), shortcuts);
            for descending in [false, true] {
                let checked = by == sort.by && sort.descending == descending;
                AppendMenuW(
                    submenu,
                    MF_STRING | if checked { MF_CHECKED } else { 0 },
                    usize::from(by.direction_menu_id(descending)),
                    wide(PanelSort::direction_label(descending)).as_ptr(),
                );
            }
            AppendMenuW(
                view_menu,
                MF_POPUP | if by == sort.by { MF_CHECKED } else { 0 },
                submenu as usize,
                wide(&format!("Sortowanie {}", by.criterion())).as_ptr(),
            );
        }
        AppendMenuW(
            view_menu,
            MF_STRING | if sort.folders_first { MF_CHECKED } else { 0 },
            IDM_FOLDERS_FIRST as usize,
            wide("Wyświetlaj katalogi na początku listy plików").as_ptr(),
        );
        append_panel_command(options_menu, &panel_commands::PREFERENCES, shortcuts);
        for id in [IDM_EXPORT_SETTINGS, IDM_IMPORT_SETTINGS] {
            let (name, _) = command_context::settings_file_command(id).unwrap();
            AppendMenuW(options_menu, MF_STRING, usize::from(id), wide(name).as_ptr());
        }
        append_panel_command(favorites_menu, &panel_commands::FAVORITES, shortcuts);
        append_panel_command(navigation_menu, &panel_commands::GO_TO_PATH, shortcuts);
        append_panel_command(navigation_menu, &panel_commands::GO_TO_PROFILE, shortcuts);
        append_panel_command(navigation_menu, &panel_commands::GO_TO_DOCUMENTS, shortcuts);
        append_panel_command(navigation_menu, &panel_commands::GO_TO_DOWNLOADS, shortcuts);
        for command in &panel_commands::CLOUD_FOLDERS {
            append_panel_command(navigation_menu, command, shortcuts);
        }
        append_panel_command(navigation_menu, &panel_commands::CONFIGURE_CLOUD_FOLDERS, shortcuts);
        append_panel_command(navigation_menu, &panel_commands::LEFT_DRIVES, shortcuts);
        append_panel_command(navigation_menu, &panel_commands::RIGHT_DRIVES, shortcuts);
        AppendMenuW(navigation_menu, MF_SEPARATOR, 0, null());
        append_panel_command(navigation_menu, &panel_commands::HISTORY_BACK, shortcuts);
        append_panel_command(navigation_menu, &panel_commands::HISTORY_FORWARD, shortcuts);
        append_panel_command(favorites_menu, &panel_commands::TOGGLE_FAVORITE, shortcuts);
        AppendMenuW(favorites_menu, MF_STRING, usize::from(IDM_ADD_CURRENT_FOLDER), wide("Dodaj bieżący folder do ulubionych").as_ptr());
        AppendMenuW(favorites_menu, MF_STRING | if self.settings.favorites.options.open_file_on_shortcut { MF_CHECKED } else { MF_UNCHECKED }, usize::from(IDM_FAVORITE_OPEN_DIRECTLY), wide("Otwieraj od razu plik przypisany do cyfry").as_ptr());
        let help_caption = wide(&panel_commands::KEYBOARD_HELP.menu_caption(shortcuts));
        AppendMenuW(
            help_menu,
            MF_STRING | if self.keyboard_help { MF_CHECKED } else { MF_UNCHECKED },
            usize::from(IDM_KEYBOARD_HELP),
            help_caption.as_ptr(),
        );
        append_panel_command(help_menu, &panel_commands::SHORTCUT_LIST, shortcuts);
        append_panel_command(help_menu, &panel_commands::COMMAND_PALETTE, shortcuts);
        AppendMenuW(help_menu, MF_SEPARATOR, 0, null());
        append_panel_command(help_menu, &panel_commands::CHECK_UPDATE, shortcuts);
        append_panel_command(help_menu, &panel_commands::MEDIA_UPDATE, shortcuts);
        AppendMenuW(help_menu, MF_STRING, usize::from(IDM_ABOUT), wide("O programie").as_ptr());

        AppendMenuW(menu, MF_POPUP, file_menu as usize, wide("&Plik").as_ptr());
        AppendMenuW(menu, MF_POPUP, edit_menu as usize, wide("&Edycja").as_ptr());
        AppendMenuW(
            menu,
            MF_POPUP,
            mark_menu as usize,
            wide("&Zaznaczanie").as_ptr(),
        );
        AppendMenuW(menu, MF_POPUP, view_menu as usize, wide("&Widok").as_ptr());
        AppendMenuW(menu, MF_POPUP, navigation_menu as usize, wide("&Nawigacja").as_ptr());
        AppendMenuW(menu, MF_POPUP, favorites_menu as usize, wide("&Ulubione").as_ptr());
        AppendMenuW(
            menu,
            MF_POPUP,
            options_menu as usize,
            wide("&Opcje").as_ptr(),
        );
        AppendMenuW(menu, MF_POPUP, help_menu as usize, wide("Pomo&c").as_ptr());
        self.refresh_command_menu(menu);
        SetMenu(self.hwnd, menu);
        DrawMenuBar(self.hwnd);
        if !old_menu.is_null() {
            DestroyMenu(old_menu);
        }
    }

    unsafe fn show_context_menu(&mut self, panel_index: usize) {
        self.activate_panel(panel_index, false);
        self.refresh_cloud_folders();
        let menu = self.create_panel_context_menu(panel_index);
        self.remove_unavailable_commands(menu, panel_index);
        let mut rect: RECT = std::mem::zeroed();
        GetWindowRect(self.panels[panel_index].list_hwnd, &mut rect);
        let x = rect.left + 24;
        let y = rect.top + 24;
        let command = TrackPopupMenu(
            menu,
            TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RETURNCMD,
            x,
            y,
            0,
            self.hwnd,
            null(),
        ) as u16;
        DestroyMenu(menu);
        if command != 0 {
            self.handle_command(command as WPARAM, 0);
        }
    }

    unsafe fn create_controls(&mut self) -> Result<(), String> {
        // Native accessibility obtains a list's name from its preceding label.
        // Keep the filter label next to the edit control and the location next to the list.
        self.create_filter_controls(0)?;
        self.panels[0].label_hwnd = create_static(self.hwnd, IDC_LEFT_LABEL)?;
        self.panels[0].list_hwnd = create_listbox(self.hwnd, IDC_LEFT_LIST)?;
        self.create_filter_controls(1)?;
        self.panels[1].label_hwnd = create_static(self.hwnd, IDC_RIGHT_LABEL)?;
        self.panels[1].list_hwnd = create_listbox(self.hwnd, IDC_RIGHT_LIST)?;
        self.status_hwnd = create_status_bar(self.hwnd)?;

        for panel_index in 0..2 {
            SendMessageW(
                self.panels[panel_index].label_hwnd,
                0x0030,
                self.font as WPARAM,
                1,
            );
            SendMessageW(
                self.panels[panel_index].list_hwnd,
                0x0030,
                self.font as WPARAM,
                1,
            );
            SetWindowSubclass(
                self.panels[panel_index].list_hwnd,
                Some(listbox_subclass_proc),
                panel_index + 1,
                panel_index,
            );
        }

        SendMessageW(self.status_hwnd, 0x0030, self.font as WPARAM, 1);
        self.layout();
        Ok(())
    }

    unsafe fn layout(&self) {
        let mut rect = std::mem::zeroed();
        GetClientRect(self.hwnd, &mut rect);

        let width = rect.right - rect.left;
        let height = rect.bottom - rect.top;
        let gap = 8;
        let label_height = 28;
        let status_height = 28;
        let top = 10;
        let left = 10;
        let panel_width = (width - left * 2 - gap) / 2;
        let list_top = top + label_height + 6;
        let list_height = height - list_top - status_height - 16;

        MoveWindow(
            self.panels[0].label_hwnd,
            left,
            top,
            panel_width,
            label_height,
            1,
        );
        MoveWindow(
            self.panels[1].label_hwnd,
            left + panel_width + gap,
            top,
            panel_width,
            label_height,
            1,
        );
        for panel_index in 0..2 {
            let x = left + if panel_index == 0 { 0 } else { panel_width + gap };
            let offset = self.layout_filter(panel_index, x, list_top, panel_width);
            MoveWindow(self.panels[panel_index].list_hwnd, x, list_top + offset, panel_width, (list_height - offset).max(0), 1);
        }
        MoveWindow(
            self.status_hwnd,
            left,
            height - status_height - 8,
            width - left * 2,
            status_height,
            1,
        );
    }

    fn update_status_control(&self) {
        if !self.status_hwnd.is_null() {
            unsafe {
                use windows_sys::Win32::UI::Controls::SB_SETTEXTW;
                SendMessageW(self.status_hwnd, SB_SETTEXTW, 0, wide(&self.status_line).as_ptr() as LPARAM);
                self.update_detail_title(false);
            }
        }
    }

    fn set_status(&mut self, message: impl Into<String>) {
        if let Some(cancel) = self.file_details_cancel.take() {
            cancel.store(true, Ordering::Relaxed);
        }
        self.status_line = error_text::for_display(message);
        self.update_status_control();
    }

    fn notify(&mut self, message: impl Into<String>) {
        let message = error_text::for_display(message);
        self.set_status(message.clone());
        self.nvda.speak(&message);
    }

    fn notify_non_interrupting(&mut self, message: impl Into<String>) {
        let message = error_text::for_display(message);
        self.set_status(message.clone());
        self.nvda.speak_non_interrupting(&message);
    }

    // Reports the outcome of an operation that has just requested a new listing.
    // Reading that listing stops speech, so it has to repeat the outcome.
    fn notify_result(&mut self, message: impl Into<String>) {
        let message = error_text::for_display(message);
        self.keep_result_speech(&message);
        self.notify_non_interrupting(message);
    }

    fn keep_result_speech(&mut self, message: &str) {
        let earlier = self.take_result_speech();
        self.result_speech = Some((after_result(earlier, message), Instant::now()));
    }

    fn take_result_speech(&mut self) -> Option<String> {
        self.result_speech.take().filter(|(text, at)| {
            at.elapsed() < RESULT_SPEECH_LIMIT.min(RESULT_SPEECH_PER_CHAR * text.chars().count() as u32)
        }).map(|(text, _)| text)
    }

    fn notify_extra_result(&mut self, message: &str) {
        if self.view_options.announce_extra_actions {
            self.keep_result_speech(message);
        }
        self.notify_extra_action(message);
    }

    fn notify_extra_action(&mut self, message: impl Into<String>) {
        if self.view_options.announce_extra_actions {
            self.notify_non_interrupting(message);
        } else {
            self.set_status(message);
        }
    }

    fn report_error<E: std::fmt::Display>(&mut self, error: E) {
        self.report_error_for(self.hwnd, error);
    }

    fn report_error_for(&mut self, owner: HWND, error: impl std::fmt::Display) {
        let error = error_text::for_display(error.to_string());
        self.notify(format!("błąd: {error}"));
        unsafe {
            MessageBoxW(
                owner,
                wide(&error).as_ptr(),
                wide("Błąd").as_ptr(),
                MB_OK | MB_ICONERROR,
            );
        }
    }

    fn announce_panel_for(&mut self, panel_index: usize) {
        let label = if panel_index == 0 {
            "lewy"
        } else {
            "prawy"
        };
        if self.view_options.announce_panel_switches {
            self.notify(label);
        } else {
            self.set_status(label);
        }
    }

    fn announce_selection(&mut self) {
        let message = self.panels[self.active_panel].selection_announcement(self.view_options);
        self.set_status(self.navigation_status(&message));
        let result = self.take_result_speech();
        self.nvda.speak(&after_result(result, &message));
        unsafe {
            self.update_media_preview_for_focus();
        }
    }

    unsafe fn announce_navigation_selection(&mut self, panel_index: usize) {
        use windows_sys::Win32::UI::WindowsAndMessaging::GetForegroundWindow;

        let panel = &self.panels[panel_index];
        if GetForegroundWindow() == self.hwnd && GetFocus() == panel.list_hwnd {
            // The focused Win32 list reports the new row through its own accessibility events.
            let message = panel.selection_announcement(self.view_options);
            self.set_status(self.navigation_status(&message));
            self.update_media_preview_for_focus();
        } else {
            self.announce_selection();
        }
        if self.view_options.announce_collection_details && self.panels[panel_index].is_search_active()
            && self.panels[panel_index].selected_entry().is_some_and(|entry| entry.kind == EntryKind::File)
        {
            self.announce_file_details(panel_index, false);
        }
    }

    unsafe fn start_panel_load(&mut self, panel_index: usize, preferred_path: Option<PathBuf>) {
        self.request_panel_entries(panel_index, preferred_path, false, None);
    }

    unsafe fn request_panel_entries(
        &mut self,
        panel_index: usize,
        preferred_path: Option<PathBuf>,
        reuse_entries: bool,
        location_name: Option<String>,
    ) {
        self.reset_filter_on_navigation(panel_index);
        let panel = &mut self.panels[panel_index];
        if !panel.loading && !panel.is_search_active() {
            let selected = panel.filter.row_index(panel.selected, panel.entries.len()).and_then(|_| panel.entries.get(panel.selected));
            panel.history.save_cursor(selected);
        }
        panel.load_cancel.cancel();
        let load_token = Arc::new(panel_watch::LoadToken::new(self.view_options.sort));
        panel.load_cancel = load_token.clone();
        panel.load_generation = panel.load_generation.wrapping_add(1);
        let generation = panel.load_generation;
        let location = panel.location.clone();
        panel.history.retarget(&location);
        let recheck = panel.search_state.as_mut().is_some_and(|s| std::mem::take(&mut s.recheck));
        let search = panel.search_state.as_ref().map(|s| (s.definition.clone(), s.query.clone()));
        panel.pending_select =
            preferred_path.or_else(|| panel.selected_entry().and_then(|e| e.path.clone()));
        panel.pending_key = panel
            .selected_entry()
            .filter(|e| e.path.is_none())
            .map(|e| (e.kind, e.name.clone()));
        panel.pending_location_name = location_name;
        if panel.pending_location_name.is_some() {
            panel.pending_select = None;
            panel.pending_key = None;
        }
        let current_listing = panel.current_remote_listing();
        let retain_remote_rows = current_listing.is_some();
        let stale = reuse_entries && current_listing.is_some_and(|listing| listing.stale);
        let cached = (reuse_entries && !matches!(location, PanelLocation::Partition(_) | PanelLocation::PartitionList(_)) && (!panel.loading || retain_remote_rows)).then(|| {
            if retain_remote_rows {
                panel.entries.clone()
            } else {
                std::mem::take(&mut panel.entries)
            }
        });
        let archive_listing = panel.archive_listing.for_load(&location);
        panel.loading = true;
        panel.partition_status = None;
        panel.search_in_progress = search.is_some();
        if retain_remote_rows {
            SetWindowTextW(panel.label_hwnd, wide(&panel.location_label()).as_ptr());
        } else {
            panel.remote_listing = None;
            panel.entries = if search.is_some() {
                vec![PanelEntry::search_loading()]
            } else {
                PanelModel::loading_entries(&location)
            };
            panel.selected = 0;
            self.rebuild_panel(panel_index);
            self.update_media_preview_for_focus();
        }

        let favorites = match &location {
            PanelLocation::FavoriteDirectories => self.settings.favorites.directories.clone(),
            PanelLocation::FavoriteFiles => self.settings.favorites.files.clone(),
            _ => Vec::new(),
        };
        let resources = matches!(location, PanelLocation::NetworkResources)
            .then(|| self.settings.network_resources.clone());
        let ViewOptions { sort, show_hidden, auto_refresh_local, .. } = self.view_options;
        let sender = self.panel_load_sender.clone();
        let hwnd = self.hwnd as usize;
        thread::spawn(move || {
            let cancel = load_token.flag();
            let sortable = location.can_sort();
            // Subscribe before reading so changes during the initial scan are not lost.
            let watch = match &location {
                PanelLocation::Filesystem(path) if auto_refresh_local && search.is_none() =>
                    panel_watch::Watch::open(path),
                _ => None,
            };
            let mut partition_status = None;
            let mut search_report = None;
            let result = if let Some(mut rows) = cached {
                rows.retain(PanelEntry::is_operable);
                if recheck && let Some((_, query)) = &search {
                    wide_search::recheck_results(&mut rows, query, show_hidden, cancel);
                }
                Ok(rows)
            } else if let Some((definition, query)) = &search {
                let (entries, report) = definition.scan(query, show_hidden, cancel);
                search_report = Some(report);
                Ok(entries)
            } else {
                match &location {
                    PanelLocation::Media(list) => Ok(list.entries()),
                    PanelLocation::Drives => Ok(read_drive_entries()),
                    PanelLocation::PartitionList(list) => list.read(),
                    PanelLocation::NetworkResources => Ok(read_network_resource_entries(
                        resources.as_deref().unwrap_or_default(),
                    )),
                    PanelLocation::FavoriteDirectories | PanelLocation::FavoriteFiles => {
                        Ok(read_favorite_entries(
                            &favorites,
                            matches!(location, PanelLocation::FavoriteDirectories),
                        ))
                    }
                    PanelLocation::Archive(archive) => read_archive_entries(archive, &archive_listing, cancel),
                    PanelLocation::Partition(folder) => folder.read().map(|(status, rows)| {
                        partition_status = Some(status);
                        rows
                    }),
                    PanelLocation::Remote(remote) => read_remote_entries(remote),
                    PanelLocation::Filesystem(path) => {
                        read_filesystem_entries(path, show_hidden, cancel)
                    }
                }
            };
            let mut send = |entries, first_chunk, last_chunk, error, automatic, sort| {
                !cancel.load(Ordering::Relaxed)
                    && sender
                        .send(PanelLoadMessage {
                            automatic,
                            search_report: search_report.take(),
                            panel_index,
                            generation,
                            partition_status: if first_chunk { partition_status.clone() } else { None },
                            entries,
                            first_chunk,
                            last_chunk,
                            stale,
                            sort,
                            error,
                        })
                        .is_ok()
                    && unsafe { PostMessageW(hwnd as HWND, WM_PANEL_LOAD_EVENT, 0, 0) != 0 }
            };
            match result {
                Ok(mut entries) if !cancel.load(Ordering::Relaxed) => {
                    if let Some((definition, _)) = &search {
                        definition.sort(&mut entries, sort);
                    } else if sortable {
                        sort.apply(&mut entries);
                    }
                    let mut iter = entries.into_iter();
                    let mut first = true;
                    loop {
                        let chunk = iter.by_ref().take(PANEL_LOAD_CHUNK_SIZE).collect();
                        let last = iter.len() == 0;
                        if !send(chunk, first, last, None, false, sort) {
                            return;
                        }
                        if last {
                            break;
                        }
                        first = false;
                    }
                    // The watcher can stay here for hours; free the emptied list first.
                    drop(iter);
                    if let Some(watch) = watch {
                        watch.run(&load_token, hwnd as HWND, show_hidden, reuse_entries,
                            |rows, sort| send(rows, true, true, None, true, sort));
                    }
                }
                Err(error) => {
                    send(Vec::new(), true, true, Some(error), false, sort);
                }
                _ => {}
            }
        });
    }

    unsafe fn process_panel_load_messages(&mut self) {
        if let Ok(message) = self.panel_load_receiver.try_recv() {
            if self.panels[message.panel_index].load_generation != message.generation {
                return;
            }
            if message.automatic {
                self.apply_folder_update(message.panel_index, message.entries, message.sort);
                return;
            }

            if let Some(cause) = message.error {
                let error = cause.to_string();
                let favorite = self.panels[message.panel_index].pending_location_name.take();
                let location = self.panels[message.panel_index].location.clone();
                let retry_remote = match location {
                    PanelLocation::Remote(remote) => self.next_sftp_retry_remote(&remote, &error),
                    PanelLocation::Archive(_) => None,
                    _ => None,
                };
                if let Some(remote) = retry_remote {
                    self.panels[message.panel_index].loading = false;
                    self.panels[message.panel_index].location = PanelLocation::Remote(remote);
                    if favorite.is_some() {
                        self.request_panel_entries(message.panel_index, None, false, favorite);
                    } else {
                        let _ = self.refresh_and_keep(message.panel_index, None);
                    }
                    return;
                }
                if let Some(previous) = self.panels[message.panel_index].history.cancel_failed_step() {
                    self.request_visit(message.panel_index, previous);
                    self.notify(format!("Nie można wrócić do tej lokalizacji. {error}"));
                    return;
                }
                if self.panels[message.panel_index].fallback_to_drives_on_load_error
                    && !matches!(
                        self.panels[message.panel_index].location,
                        PanelLocation::Drives
                    )
                {
                    let panel = &mut self.panels[message.panel_index];
                    panel.fallback_to_drives_on_load_error = false;
                    panel.search_state = None;
                    panel.search_in_progress = false;
                    panel.marked.clear();
                    panel.location = PanelLocation::Drives;
                    panel.entries = PanelModel::loading_entries(&panel.location);
                    panel.selected = 0;
                    self.rebuild_panel(message.panel_index);
                    let _ = self.refresh_panel_after_mutation(message.panel_index, None);
                    if self.active_panel == message.panel_index {
                        self.notify(
                            "poprzednia lokalizacja panelu jest niedostępna, pokazuję dyski",
                        );
                    }
                    return;
                }
                let panel = &mut self.panels[message.panel_index];
                panel.fallback_to_drives_on_load_error = false;
                panel.loading = false;
                panel.search_in_progress = false;
                if panel.current_remote_listing().is_some() {
                    if let Some(listing) = &mut panel.remote_listing {
                        listing.stale = true;
                    }
                    SetWindowTextW(panel.label_hwnd, wide(&panel.location_label()).as_ptr());
                    self.notify_non_interrupting(format!(
                        "Nie udało się odświeżyć katalogu. Pokazuję ostatnią wczytaną listę. {error}"
                    ));
                    return;
                }
                panel.entries = if panel.is_search_active() {
                    vec![PanelEntry::search_empty()]
                } else {
                    PanelModel::base_entries(&panel.location)
                };
                self.rebuild_panel(message.panel_index);
                if self.offer_admin_folder(message.panel_index, &cause) { return; }
                if let Some(name) = favorite {
                    self.report_error(format!("Nie można otworzyć folderu „{name}”. {error}"));
                } else {
                    self.report_error(error);
                }
                return;
            }

            let panel = &mut self.panels[message.panel_index];
            let search = panel.is_search_active();
            let named_location = panel.pending_location_name.is_some();
            if message.first_chunk {
                if let (Some(state), Some(report)) = (&mut panel.search_state, message.search_report) {
                    state.report = report;
                }
                panel.partition_status = message.partition_status;
                panel.remote_listing = None;
                panel.selected = 0;
                panel.entries = if search {
                    Vec::new()
                } else {
                    PanelModel::base_entries(&panel.location)
                };
            }
            let start = panel.entries.len();
            panel.entries.extend(message.entries);
            if message.first_chunk && matches!(panel.location, PanelLocation::PartitionList(_))
                && panel.pending_key.is_none() && panel.pending_select.is_none() && start < panel.entries.len()
            {
                panel.selected = start;
            }
            let matches = panel.entries.len();
            let sort = self.view_options.sort;
            let sort_changed = message.last_chunk && message.sort != sort && panel.location.can_sort();
            if message.last_chunk {
                panel.search_in_progress = false;
                panel.loading = false;
                panel.fallback_to_drives_on_load_error = false;
                if let PanelLocation::Remote(location) = &panel.location {
                    panel.remote_listing = Some(RemoteListing {
                        location: location.clone(),
                        stale: message.stale,
                    });
                }
                if search && matches == 0 {
                    panel.entries.push(PanelEntry::search_empty());
                }
                if sort_changed {
                    panel.resort_entries(sort);
                }
                if !panel.marked.is_empty() {
                    let paths: HashSet<_> = panel
                        .entries
                        .iter()
                        .filter_map(|entry| entry.mark_key().map(PathBuf::as_path))
                        .collect();
                    panel.marked.retain(|path| paths.contains(path.as_path()));
                }
                if named_location {
                    panel.select_named_location_landing();
                } else if let Some(path) = panel.pending_select.take() {
                    panel.select_path(&path);
                } else if let Some((kind, name)) = panel.pending_key.take() {
                    if let Some(i) = panel
                        .entries
                        .iter()
                        .position(|entry| entry.kind == kind && entry.name == name)
                    {
                        panel.selected = i;
                    }
                }
                if !named_location {
                    panel.selected = panel.selected.min(panel.entries.len().saturating_sub(1));
                }
                panel.name_jump.reset();
            }
            if named_location && !message.last_chunk {
                return;
            }
            let (list, label) = (panel.list_hwnd, panel.label_hwnd);
            let favorite = panel.pending_location_name.take();
            let native_focus = windows_sys::Win32::UI::WindowsAndMessaging::GetForegroundWindow() == self.hwnd
                && self.active_panel == message.panel_index && GetFocus() == list;
            if native_focus && let Some(name) = &favorite {
                self.notify_non_interrupting(name.clone());
            }
            let rebuild = named_location || message.first_chunk || sort_changed;
            if rebuild {
                self.rebuild_panel(message.panel_index);
            } else {
                let panel = &mut self.panels[message.panel_index];
                panel.filter.append(&panel.entries, start);
                self.append_entries_to_panel(message.panel_index, start);
            }
            if message.last_chunk {
                if !named_location && !rebuild {
                    self.update_listbox_view(message.panel_index);
                }
                let panel = &mut self.panels[message.panel_index];
                let selected = panel.filter.row_index(panel.selected, panel.entries.len()).and_then(|_| panel.entries.get(panel.selected));
                if !search { panel.history.loaded(&panel.location, selected); }
                SetWindowTextW(
                    label,
                    wide(&self.panels[message.panel_index].location_label()).as_ptr(),
                );
                if self.active_panel == message.panel_index && GetFocus() == list {
                    if let Some(name) = favorite {
                        let panel = &self.panels[message.panel_index];
                        let selection = panel.selection_announcement(self.view_options);
                        let count = panel.folder_count_announcement(self.view_options);
                        let announcement = format!("{name}. {selection}");
                        if native_focus {
                            self.set_status(announcement);
                        } else {
                            self.notify_non_interrupting(announcement);
                        }
                        if let Some(count) = count {
                            self.notify_non_interrupting(count);
                        }
                    } else if let Some(search) = &self.panels[message.panel_index].search_state {
                        let found = search.report.announcement(matches);
                        let result = self.take_result_speech();
                        self.notify(after_result(result, &found));
                    } else {
                        self.announce_selection();
                        if let Some(count) = self.panels[message.panel_index].folder_count_announcement(self.view_options) {
                            self.notify_non_interrupting(count);
                        }
                    }
                    self.update_media_preview_for_focus();
                }
            }
        }
    }

    unsafe fn refresh_all(&mut self) -> io::Result<()> {
        self.refresh_panel_after_mutation(0, None)?;
        self.refresh_panel_after_mutation(1, None)?;
        Ok(())
    }

    unsafe fn rebuild_panel(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        panel.name_jump.reset();
        panel.range_selection = None;
        panel.filter.rebuild(&panel.entries);
        let list = panel.list_hwnd;
        SetWindowTextW(panel.label_hwnd, wide(&panel.location_label()).as_ptr());
        SendMessageW(list, LB_RESETCONTENT, 0, 0);
        self.append_entries_to_panel(panel_index, 0);
        self.update_listbox_view(panel_index);
        InvalidateRect(list, null(), 1);
    }

    unsafe fn append_entries_to_panel(&self, panel_index: usize, start: usize) {
        let panel = &self.panels[panel_index];
        use windows_sys::Win32::UI::WindowsAndMessaging::{LB_INITSTORAGE, WM_SETREDRAW};
        let hint = panel.entries.len().saturating_sub(start).min(panel.filter.len(panel.entries.len()));
        if hint == 0 {
            return;
        }
        SendMessageW(panel.list_hwnd, WM_SETREDRAW, 0, 0);
        SendMessageW(
            panel.list_hwnd,
            LB_INITSTORAGE,
            hint,
            (hint * 96) as LPARAM,
        );
        for index in panel.filter.indices(panel.entries.len()).skip_while(|&index| index < start) {
            let entry = &panel.entries[index];
            let marked = entry
                .mark_key()
                .map(|path| panel.marked.contains(path))
                .unwrap_or(false);
            let text = wide(&entry.visual_label(marked, self.view_options, panel.result_folder(entry, self.view_options)));
            SendMessageW(panel.list_hwnd, LB_ADDSTRING, 0, text.as_ptr() as LPARAM);
        }
        SendMessageW(panel.list_hwnd, WM_SETREDRAW, 1, 0);
        InvalidateRect(panel.list_hwnd, null(), 1);
    }

    unsafe fn sync_selection_from_control(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        let current = SendMessageW(panel.list_hwnd, LB_GETCURSEL, 0, 0);
        if let Some(index) = panel.filter.entry_index(current as usize, panel.entries.len()) {
            panel.set_selection(index);
        }
    }

    unsafe fn update_listbox_view(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        let row = if panel.pending_location_name.is_some() || panel.selected == usize::MAX {
            usize::MAX
        } else if let Some(row) = panel.filter.row_index(panel.selected, panel.entries.len()) {
            row
        } else if let Some(index) = panel.filter.entry_index(0, panel.entries.len()) {
            panel.selected = index;
            0
        } else {
            usize::MAX
        };
        SendMessageW(panel.list_hwnd, LB_SETCURSEL, row, 0);
        if row != usize::MAX {
            SendMessageW(panel.list_hwnd, LB_SETTOPINDEX, row.saturating_sub(2), 0);
        }
    }

    unsafe fn activate_panel(&mut self, panel_index: usize, announce: bool) {
        if self.active_panel != panel_index {
            self.active_panel = panel_index;
            self.update_detail_title(false);
            if announce {
                self.announce_panel_for(panel_index);
            }
        }
    }

    unsafe fn focus_panel(&mut self, panel_index: usize, announce: bool) {
        self.activate_panel(panel_index, announce);
        SetFocus(self.panels[panel_index].list_hwnd);
        self.update_media_preview_for_focus();
    }

    unsafe fn handle_panel_action(&mut self, panel_index: usize, action: PanelAction) {
        self.result_speech = None;
        self.commit_name_jump(panel_index, false);
        self.panels[panel_index].name_jump.reset();
        self.activate_panel(panel_index, matches!(action, PanelAction::SwitchPanel));
        self.sync_selection_from_control(panel_index);
        if matches!(action, PanelAction::GoToCloud(_) | PanelAction::CopyToCloud(_) | PanelAction::MoveToCloud(_) | PanelAction::CloudWindowsMenu(_) | PanelAction::CloudLinks) {
            self.refresh_cloud_folders();
        }
        if !matches!(action, PanelAction::FavoriteSlot(_))
            && let Some(reason) = self.unavailable_action_message(panel_index, action)
        {
            if !matches!(action, PanelAction::ExtendSelection(_) | PanelAction::ExtendToEdge(_)) {
                self.notify(reason);
            }
            return;
        }
        if self.media_result_action(panel_index, action) { return; }
        if self.partition_operation(panel_index, action) { return; }
        match action {
            PanelAction::Open => self.open_selected(panel_index),
            PanelAction::Up => self.go_up(panel_index),
            PanelAction::ToggleMark => self.toggle_mark(panel_index),
            PanelAction::ExtendSelection(forward) => self.extend_panel_selection(panel_index, forward),
            PanelAction::ExtendToEdge(last) => self.extend_panel_range(panel_index, last, true),
            PanelAction::ClipboardCopy => self.copy_selection_to_clipboard(panel_index, false),
            PanelAction::ClipboardCut => self.copy_selection_to_clipboard(panel_index, true),
            PanelAction::ClipboardPaste => self.paste_clipboard_into_panel(panel_index, false),
            PanelAction::UnmarkAll => self.unmark_all(panel_index),
            PanelAction::InvertMarks => self.invert_marks(panel_index),
            PanelAction::SwitchPanel => self.focus_panel(1 - panel_index, true),
            PanelAction::ContextMenu => self.show_context_menu(panel_index),
            PanelAction::Rename => self.rename_selected(panel_index),
            PanelAction::Copy => self.copy_or_move_selected(panel_index, false),
            PanelAction::Move => self.copy_or_move_selected(panel_index, true),
            PanelAction::CreateArchive => self.create_archive_from_selection(panel_index),
            PanelAction::ExtractArchive => self.extract_selected_archive_items(panel_index, ExtractMode::OtherPanel),
            PanelAction::NewFolder => self.create_folder(panel_index),
            PanelAction::Delete => self.recycle_selection(panel_index),
            PanelAction::DeletePermanently => self.delete_selected(panel_index),
            PanelAction::Refresh => {
                if let Err(error) = self.refresh_and_keep(panel_index, None) {
                    self.report_error(error);
                }
            }
            PanelAction::Sort(by) => self.apply_panel_sort(self.view_options.sort.cycle(by)),
            PanelAction::UndoFileOperation => { self.undo_file_operation(); }
            PanelAction::SelectFirst => self.select_visible_row(panel_index, 0),
            PanelAction::SelectLast => {
                let panel = &self.panels[panel_index];
                self.select_visible_row(panel_index, panel.filter.len(panel.entries.len()).saturating_sub(1));
            }
            PanelAction::SelectPage(forward) => self.select_visible_page(panel_index, forward),
            PanelAction::JumpMarked(forward) => {
                if let Some(index) = self.panels[panel_index].adjacent_marked(forward) {
                    self.select_index(panel_index, index, true);
                } else {
                    self.notify(if forward {
                        "Dalej nie ma zaznaczonych pozycji."
                    } else {
                        "Wcześniej nie ma zaznaczonych pozycji."
                    });
                }
            }
            PanelAction::PreviousSameExtension | PanelAction::NextSameExtension => {
                let forward = action == PanelAction::NextSameExtension;
                if let Some(index) = self.panels[panel_index].file_with_same_extension(forward) {
                    self.select_index(panel_index, index, true);
                } else {
                    self.notify(if forward {
                        "Dalej nie ma pliku o tym samym rozszerzeniu."
                    } else {
                        "Wcześniej nie ma pliku o tym samym rozszerzeniu."
                    });
                }
            }
            PanelAction::MarkAll => self.mark_all(panel_index),
            PanelAction::Search => self.show_wide_search(panel_index),
            PanelAction::ExitSearch => self.exit_search_results(panel_index),
            PanelAction::MarkByExtension => self.mark_by_extension(panel_index),
            PanelAction::MarkByName => self.mark_by_name_pattern(panel_index),
            PanelAction::FilePreview => self.show_file_preview(panel_index),
            PanelAction::ConvertDocument => self.convert_panel_documents(panel_index),
            PanelAction::DeferFiles => self.defer_panel_files(panel_index),
            PanelAction::DeferredFiles => { self.show_deferred_files(panel_index); }
            PanelAction::BackgroundAudio(index) => {
                if let Some(preview) = &self.media_preview
                    && let Some(id) = preview.current_id
                    && preview.background_action_available(index)
                {
                    let transport = media_window::BACKGROUND_TRANSPORTS[usize::from(index)];
                    let _ = preview.sender.send(MediaPreviewCommand::Transport { id, transport });
                }
            }
            PanelAction::MediaPreview => self.toggle_media_preview(panel_index),
            PanelAction::EditFile => self.open_file_in_application(panel_index, file_apps::Purpose::Editor),
            PanelAction::NewTextFile => self.create_text_file_for_panel(panel_index),
            PanelAction::FileApplications => self.open_file_in_application(panel_index, file_apps::Purpose::Once),
            PanelAction::QuickFileApplication => self.open_file_in_application(panel_index, file_apps::Purpose::Quick),
            PanelAction::WindowsOpenWith => self.show_windows_open_with(panel_index),
            PanelAction::CheckUpdate => self.start_update_check(true),
            PanelAction::MediaUpdate => self.start_media_update(true),
            PanelAction::Preferences => self.show_preferences(),
            PanelAction::SystemContextMenu => self.show_shell_context_for_selected(panel_index, ShellMenuMode::Windows),
            PanelAction::RevealInExplorer => self.show_selection_in_explorer(panel_index),
            PanelAction::CopyPath => self.copy_path_text(panel_index),
            PanelAction::WindowsShare => self.share_in_windows(panel_index),
            PanelAction::PasteToFolder => self.paste_clipboard_into_panel(panel_index, true),
            PanelAction::CopyToFolder => self.transfer_selection_to_folder(panel_index, false),
            PanelAction::MoveToFolder => self.transfer_selection_to_folder(panel_index, true),
            PanelAction::ToggleKeyboardHelp => self.toggle_keyboard_help(),
            PanelAction::ShortcutList => self.show_picker(panel_index, command_picker::Mode::Help),
            PanelAction::CommandPalette => self.show_picker(panel_index, command_picker::Mode::Palette),
            PanelAction::Filter => self.edit_panel_filter(panel_index),
            PanelAction::QuickFilters => self.show_quick_filters(panel_index),
            PanelAction::QuickFilterSlot(digit) => self.apply_quick_filter_slot(panel_index, digit),
            PanelAction::ClearPanelFilter => self.clear_panel_filter(panel_index),
            PanelAction::ReadContainingFolder => {
                if let Some(folder) = self.panels[panel_index].selected_entry()
                    .and_then(|entry| entry.path.as_deref()).and_then(Path::parent)
                {
                    self.notify_non_interrupting(folder.display().to_string());
                }
            }
            PanelAction::ShowResultFolder => {
                let path = self.panels[panel_index].selected_entry().and_then(|entry| entry.path.clone());
                let folder = path.as_deref().and_then(Path::parent).map(Path::to_path_buf);
                let line = folder.iter().map(|folder| folder.display().to_string()).collect();
                match run_read_only_worker(self.hwnd, "Sprawdzanie folderu", line, &self.nvda, move |_| {
                    folder.filter(|folder| folder.is_dir())
                }) {
                    Ok(Some(Some(folder))) => self.open_local_location(panel_index, folder, path),
                    Ok(None) => {}
                    _ => self.notify("Folder wyniku jest niedostępny."),
                }
            }
            PanelAction::Favorites => self.show_favorites(panel_index),
            PanelAction::RecentFiles => self.show_recent_files(panel_index),
            PanelAction::ChangedFiles => self.show_changed_files(panel_index),
            PanelAction::ToggleFavorite => self.toggle_favorite_under_cursor(panel_index),
            PanelAction::FavoriteSlot(digit) => self.navigate_numbered_favorite(panel_index, digit),
            PanelAction::AssignFavoriteSlot(digit) => self.assign_favorite_under_cursor(panel_index, digit),
            PanelAction::GoToPath => self.go_to_path(panel_index),
            PanelAction::GoToProfile => self.open_windows_folder(
                panel_index, &windows::Win32::UI::Shell::FOLDERID_Profile, "użytkownika",
            ),
            PanelAction::GoToDocuments => self.open_windows_folder(
                panel_index, &windows::Win32::UI::Shell::FOLDERID_Documents, "Dokumenty",
            ),
            PanelAction::GoToDownloads => self.open_windows_folder(
                panel_index, &windows::Win32::UI::Shell::FOLDERID_Downloads, "Pobrane",
            ),
            PanelAction::GoToCloud(provider) => self.open_cloud_folder(panel_index, provider),
            PanelAction::CopyToCloud(provider) => self.transfer_to_cloud_folder(panel_index, provider, false),
            PanelAction::MoveToCloud(provider) => self.transfer_to_cloud_folder(panel_index, provider, true),
            PanelAction::CloudWindowsMenu(provider) => self.show_shell_context_for_selected(panel_index, ShellMenuMode::Provider(provider)),
            PanelAction::CloudLinks => {
                if let Some(provider) = self.cloud_link_provider(panel_index) {
                    self.show_shell_context_for_selected(panel_index, ShellMenuMode::Links(provider));
                }
            }
            PanelAction::ConfigureCloudFolders => self.configure_cloud_folders(),
            PanelAction::DrivePicker(target) => self.show_drive_picker(target),
            PanelAction::HistoryBack => self.step_panel_history(panel_index, false),
            PanelAction::HistoryForward => self.step_panel_history(panel_index, true),
            PanelAction::Properties => self.show_properties_for_selected(panel_index),
            PanelAction::FileDetails => self.announce_file_details(panel_index, true),
            PanelAction::FileDates => {
                if let Some(entry) = self.panels[panel_index].selected_entry() {
                    self.notify_non_interrupting(entry.dates_announcement());
                }
            }
        }
    }

    unsafe fn select_index(&mut self, panel_index: usize, index: usize, announce: bool) {
        let previous = self.panels[panel_index].selected;
        self.panels[panel_index].set_selection(index);
        self.update_listbox_view(panel_index);
        if self.active_panel != panel_index {
            self.active_panel = panel_index;
        }
        if announce {
            if self.panels[panel_index].selected != previous {
                self.announce_navigation_selection(panel_index);
            } else {
                self.announce_selection();
            }
        }
    }

    unsafe fn select_visible_row(&mut self, panel_index: usize, row: usize) {
        let panel = &self.panels[panel_index];
        if let Some(index) = panel.filter.entry_index(row, panel.entries.len()) {
            self.select_index(panel_index, index, true);
        }
    }

    unsafe fn select_visible_page(&mut self, panel_index: usize, forward: bool) {
        use windows_sys::Win32::UI::WindowsAndMessaging::LB_GETITEMHEIGHT;

        let panel = &self.panels[panel_index];
        let mut viewport: RECT = std::mem::zeroed();
        let item_height = SendMessageW(panel.list_hwnd, LB_GETITEMHEIGHT, 0, 0);
        if item_height <= 0 || GetClientRect(panel.list_hwnd, &mut viewport) == 0 {
            return;
        }
        let count = panel.filter.len(panel.entries.len());
        let page_size = ((viewport.bottom - viewport.top) as usize / item_height as usize).max(1);
        let row = panel.filter.row_index(panel.selected, panel.entries.len());
        let next = match row {
            Some(row) if forward => row.saturating_add(page_size).min(count.saturating_sub(1)),
            Some(row) => row.saturating_sub(page_size),
            None => 0,
        };
        if row != Some(next) {
            self.select_visible_row(panel_index, next);
        }
    }

    unsafe fn jump_by_name(&mut self, panel_index: usize, ch: char) {
        let panel = &mut self.panels[panel_index];
        let entries = &panel.entries;
        let filter = &panel.filter;
        let current = panel.name_jump.pending_index().unwrap_or(panel.selected);
        let selected = filter.row_index(current, entries.len()).unwrap_or_default();
        let found = panel.name_jump.advance(filter.len(entries.len()), selected, Instant::now(), ch, |row| {
            let index = filter.entry_index(row, entries.len())?;
            let entry = &entries[index];
            let name = entry.name.as_str();
            if matches!(entry.kind, EntryKind::Loading | EntryKind::SearchLoading | EntryKind::SearchEmpty | EntryKind::EmptyFolder) {
                return None;
            }
            Some(name_jump::name_and_initial_words(name, entry.kind == EntryKind::File))
        });
        if let Some(index) = found.and_then(|row| filter.entry_index(row, entries.len())) {
            panel.name_jump.set_pending_index((index != panel.selected).then_some(index));
        }
        let timer = name_jump::TIMER_START + panel_index;
        if panel.name_jump.pending_index().is_none() {
            KillTimer(self.hwnd, timer);
        } else if SetTimer(self.hwnd, timer, name_jump::FOCUS_DELAY_MS, None) == 0 {
            self.commit_name_jump(panel_index, true);
        }
    }

    unsafe fn finish_name_jump(&mut self, panel_index: usize) {
        let timer = name_jump::TIMER_START + panel_index;
        KillTimer(self.hwnd, timer);
        let panel = &mut self.panels[panel_index];
        if self.active_panel != panel_index || GetFocus() != panel.list_hwnd {
            panel.name_jump.reset();
            return;
        }
        let Some(remaining) = panel.name_jump.focus_delay(Instant::now()) else {
            return;
        };
        // A timer already in the message queue may precede the pause after the latest key.
        if !remaining.is_zero()
            && SetTimer(self.hwnd, timer, remaining.as_millis().max(1) as u32, None) != 0
        {
            return;
        }
        self.commit_name_jump(panel_index, true);
    }

    unsafe fn commit_name_jump(&mut self, panel_index: usize, announce: bool) {
        let panel = &mut self.panels[panel_index];
        let Some(index) = panel.name_jump.take_pending_index() else { return; };
        KillTimer(self.hwnd, name_jump::TIMER_START + panel_index);
        let Some(row) = panel.filter.row_index(index, panel.entries.len()) else { return; };
        panel.pending_select = None;
        panel.pending_key = None;
        panel.set_selection(index);
        // Selecting a native list item produces a focus event of its own.
        SendMessageW(panel.list_hwnd, LB_SETCURSEL, row, 0);
        if announce {
            self.announce_navigation_selection(panel_index);
        }
    }

    unsafe fn enter_directory(&mut self, panel_index: usize, path: PathBuf) {
        self.panels[panel_index].leave_search();
        match &self.panels[panel_index].location {
            PanelLocation::Remote(current) => {
                self.panels[panel_index].location = PanelLocation::Remote(RemoteLocation {
                    resource: current.resource.clone(),
                    original_resource: current.original_resource.clone(),
                    path: path.clone(),
                    sftp_privilege_mode: current.sftp_privilege_mode,
                });
            }
            PanelLocation::Archive(current) => {
                self.panels[panel_index].location = PanelLocation::Archive(ArchiveLocation {
                    archive_path: current.archive_path.clone(),
                    inside_path: normalize_archive_inner_path(&path),
                });
            }
            _ => {
                self.panels[panel_index].location = PanelLocation::Filesystem(path.clone());
                self.panels[panel_index].last_filesystem_path = path.clone();
            }
        }
        if let Err(error) = self.refresh_and_keep(panel_index, None) {
            self.report_error(error);
        }
    }

    unsafe fn open_local_file_or_link(&mut self, panel_index: usize, entry: PanelEntry) {
        let Some(path) = entry.path else {
            return;
        };

        if is_windows_shortcut_path(&path) {
            match resolve_windows_shortcut(&path) {
                Ok(target) => {
                    if local_path_is_directory(&target) {
                        self.enter_directory(panel_index, target.clone());
                        self.notify(format!("otwieram skrót do {}", display_name(&target)));
                    } else {
                        match self.open_and_record_local_file(&target) {
                            Ok(()) => {
                                self.notify_extra_action(format!("otwieram skrót do {}", display_name(&target)))
                            }
                            Err(error) => self.report_error(error),
                        }
                    }
                    return;
                }
                Err(error) => {
                    self.notify_non_interrupting(format!(
                        "nie udało się odczytać skrótu, otwieram normalnie: {error}"
                    ));
                }
            }
        }

        if let Some(target) = entry.link_target {
            if local_path_is_directory(&target) {
                self.enter_directory(panel_index, target.clone());
                self.notify(format!("otwieram link do {}", display_name(&target)));
                return;
            }
            if target.is_file() {
                match self.open_and_record_local_file(&target) {
                    Ok(()) => self.notify_extra_action(format!("otwieram link do {}", display_name(&target))),
                    Err(error) => self.report_error(error),
                }
                return;
            }
        }

        if enter_opens_archive(&path) {
            if seven_zip_executable().is_err() {
                self.notify(ARCHIVE_REQUIRES_7ZIP);
                return;
            }
            self.panels[panel_index].leave_search();
            self.panels[panel_index].location =
                PanelLocation::Archive(ArchiveLocation::root(path.clone()));
            if let Err(error) = self.refresh_and_keep(panel_index, None) {
                self.report_error(error);
            } else {
                self.notify(format!("otwieram archiwum {}", display_name(&path)));
            }
            return;
        }

        match self.open_and_record_local_file(&path) {
            Ok(()) => self.notify_extra_action(format!("otwieram {}", display_name(&path))),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn open_remote_file_or_link(
        &mut self,
        panel_index: usize,
        remote: RemoteLocation,
        entry: PanelEntry,
    ) {
        let Some(path) = entry.path.clone() else {
            return;
        };

        let link = entry.link_target.is_some();
        let target = entry.link_target.clone().unwrap_or(path);
        let worker_remote = remote.clone();
        let worker_target = target.clone();
        let result = run_read_only_worker(
            self.hwnd,
            "Sprawdzanie pliku na serwerze",
            vec![format!("Plik: {}", entry.name)],
            &self.nvda,
            move |_| inspect_remote_target(&worker_remote, &worker_target, link),
        );
        let found = match result {
            Ok(Some(Ok(found))) => found,
            Ok(Some(Err(error))) => {
                if is_sftp_retry_error(&error)
                    && let Some(candidate) = self.next_sftp_retry_remote(&remote, &error.to_string())
                {
                    self.open_remote_file_or_link(panel_index, candidate, entry);
                } else {
                    self.report_error(error);
                }
                return;
            }
            Ok(None) => return,
            Err(error) => {
                self.report_error(error);
                return;
            }
        };
        if found.directory {
            let kind = if link { "link do" } else { "katalog" };
            self.enter_directory(panel_index, found.path.clone());
            self.notify(format!("otwieram {kind} {}", remote_shell_path(&found.path)));
            return;
        }
        let name = if link { display_name(&target) } else { entry.name };
        self.open_remote_file_in_background(remote, found.path, name, found.client);
    }

    unsafe fn open_selected(&mut self, panel_index: usize) {
        if let PanelLocation::Partition(location) = self.panels[panel_index].location.clone() {
            self.partition_open(panel_index, location);
            return;
        }
        let entry = match self.panels[panel_index].selected_entry().cloned() {
            Some(entry) => entry,
            None => {
                self.notify("brak elementów");
                return;
            }
        };

        match entry.kind {
            EntryKind::Loading => {
                self.notify("ładowanie katalogu");
            }
            EntryKind::SearchLoading => {
                self.notify("trwa wyszukiwanie");
            }
            EntryKind::SearchEmpty => {
                self.notify("brak wyników");
            }
            EntryKind::EmptyFolder => {
                self.notify("Pusty folder");
            }
            EntryKind::GoToDrives => {
                if matches!(self.panels[panel_index].location, PanelLocation::PartitionList(_)) {
                    self.go_up(panel_index);
                    return;
                }
                let drive = self.panels[panel_index].current_dir_owned();
                self.panels[panel_index].location = PanelLocation::Drives;
                if let Err(error) = self.refresh_and_keep(panel_index, drive.as_deref()) {
                    self.report_error(error);
                }
            }
            EntryKind::NetworkResource => {
                if let Some(resource) = entry.network_resource {
                    if !self.sign_in_to_share(&resource) {
                        return;
                    }
                    if let Some(location) = resource.as_remote_location() {
                        self.panels[panel_index].search_state = None;
                        self.panels[panel_index].location = PanelLocation::Remote(location);
                        if let Err(error) = self.refresh_and_keep(panel_index, None) {
                            self.report_error(error);
                        } else {
                            self.notify(format!(
                                "otwieram zasób {}",
                                resource.effective_display_name()
                            ));
                        }
                    } else if let Some(path) = resource.smb_filesystem_path() {
                        self.panels[panel_index].search_state = None;
                        self.panels[panel_index].location = PanelLocation::Filesystem(path.clone());
                        self.panels[panel_index].last_filesystem_path = path.clone();
                        if let Err(error) = self.refresh_and_keep(panel_index, None) {
                            self.report_error(error);
                        } else {
                            self.notify(format!(
                                "otwieram zasób {}",
                                resource.effective_display_name()
                            ));
                        }
                    } else {
                        match open_network_resource(&resource) {
                            Ok(()) => self.notify(format!(
                                "otwieram zasób {}",
                                resource.effective_display_name()
                            )),
                            Err(error) => self.report_error(error),
                        }
                    }
                }
            }
            EntryKind::FavoritesRoot => self.show_favorites(panel_index),
            EntryKind::Partitions => self.show_partitions(panel_index),
            EntryKind::PartitionTarget => {
                if let Some(target) = entry.partition_target {
                    if let Err(error) = self.open_partition_target(panel_index, &target) {
                        self.report_error(error);
                    }
                }
            }
            EntryKind::Parent => {
                if let PanelLocation::PartitionList(list) = self.panels[panel_index].location {
                    self.partition_list_up(panel_index, list);
                    return;
                }
                if let Some(path) = entry.path {
                    let child = match &self.panels[panel_index].location {
                        PanelLocation::Media(_) => None,
                        PanelLocation::Filesystem(current) => Some(current.clone()),
                        PanelLocation::Remote(current) => Some(current.path.clone()),
                        PanelLocation::Archive(current) if current.inside_path.as_os_str().is_empty() => Some(current.archive_path.clone()),
                        PanelLocation::Archive(current) => Some(current.inside_path.clone()),
                        PanelLocation::Partition(_) | PanelLocation::PartitionList(_) | PanelLocation::Drives
                        | PanelLocation::NetworkResources
                        | PanelLocation::FavoriteDirectories
                        | PanelLocation::FavoriteFiles => None,
                    };
                    match &self.panels[panel_index].location {
                        PanelLocation::Remote(current) => {
                            let next_remote =
                                if current.sftp_privilege_mode != SftpPrivilegeMode::Normal {
                                    current.downgraded_sftp_location(path.clone())
                                } else {
                                    RemoteLocation {
                                        resource: current.resource.clone(),
                                        original_resource: current.original_resource.clone(),
                                        path: path.clone(),
                                        sftp_privilege_mode: current.sftp_privilege_mode,
                                    }
                                };
                            self.panels[panel_index].location = PanelLocation::Remote(next_remote);
                        }
                        PanelLocation::Archive(current) => {
                            if path == current.archive_path {
                                let archive_path = current.archive_path.clone();
                                let parent = archive_path
                                    .parent()
                                    .map(Path::to_path_buf)
                                    .unwrap_or_else(|| PathBuf::from("."));
                                self.panels[panel_index].location =
                                    PanelLocation::Filesystem(parent.clone());
                                self.panels[panel_index].last_filesystem_path = parent;
                            } else {
                                self.panels[panel_index].location =
                                    PanelLocation::Archive(ArchiveLocation {
                                        archive_path: current.archive_path.clone(),
                                        inside_path: normalize_archive_inner_path(&path),
                                    });
                            }
                        }
                        _ => {
                            self.panels[panel_index].location =
                                PanelLocation::Filesystem(path.clone());
                            self.panels[panel_index].last_filesystem_path = path.clone();
                        }
                    }
                    if let Err(error) = self.refresh_and_keep(panel_index, child.as_deref()) {
                        self.report_error(error);
                    }
                }
            }
            EntryKind::Directory | EntryKind::Drive => {
                if let Some(path) = entry.path {
                    self.enter_directory(panel_index, path);
                }
            }
            EntryKind::File => match self.panels[panel_index].location.clone() {
                PanelLocation::Remote(remote) => {
                    self.open_remote_file_or_link(panel_index, remote, entry);
                }
                PanelLocation::Archive(archive) => {
                    if let Some(path) = entry.path {
                        if let Some(copy) = self.prepare_archive_copy(&archive.archive_path, &path, entry.size_bytes, None) {
                            match open_with_system(&copy) {
                                Ok(()) => self.notify_non_interrupting(format!("otwieram {}", entry.name)),
                                Err(error) => self.report_error(error),
                            }
                        }
                    }
                }
                _ => self.open_local_file_or_link(panel_index, entry),
            },
            EntryKind::NetworkPlaceholder => {
                if let PanelLocation::Remote(remote) = self.panels[panel_index].location.clone() {
                    self.show_connections(panel_index, &remote);
                    return;
                }
                self.panels[panel_index].search_state = None;
                self.panels[panel_index].location = PanelLocation::NetworkResources;
                if let Err(error) = self.refresh_and_keep(panel_index, None) {
                    self.report_error(error);
                }
            }
        }
    }

    unsafe fn toggle_media_preview(&mut self, panel_index: usize) {
        if self
            .media_preview
            .as_ref()
            .map(|preview| preview.enabled)
            .unwrap_or(false)
        {
            if let Some(preview) = &mut self.media_preview {
                preview.stop();
            }
            self.notify("zatrzymano podgląd multimediów");
            return;
        }

        let Some(entry) = self.panels[panel_index].selected_entry().cloned() else {
            self.notify("brak elementu do podglądu");
            return;
        };
        let source = match Self::media_preview_source(&self.panels[panel_index].location, &entry) {
            Ok(source) => source,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        if let Some(preview) = &mut self.media_preview {
            preview.play(source);
        } else {
            self.notify("podgląd multimediów jest niedostępny");
        }
    }

    fn focused_media_preview_source(&self) -> Option<MediaPreviewSource> {
        let panel = &self.panels[self.active_panel];
        let entry = panel.selected_entry()?;
        Self::media_preview_source(&panel.location, entry).ok()
    }

    unsafe fn update_media_preview_for_focus(&mut self) {
        if !self
            .media_preview
            .as_ref()
            .map(|preview| preview.enabled && preview.follow_selection)
            .unwrap_or(false)
        {
            return;
        }

        let source = self.focused_media_preview_source();
        let Some(preview) = &mut self.media_preview else {
            return;
        };
        match source {
            Some(source) => {
                let signature = source.signature();
                if preview.current_signature.as_ref() == Some(&signature) {
                    return;
                }
                preview.play(source);
            }
            None => {
                if preview.active || preview.current_signature.is_some() {
                    preview.stop_current();
                    if self.view_options.audio_announcements {
                        self.notify_non_interrupting("podgląd multimediów zatrzymany".to_owned());
                    }
                }
            }
        }
    }

    fn media_preview_source(
        location: &PanelLocation,
        entry: &PanelEntry,
    ) -> Result<MediaPreviewSource, String> {
        if entry.kind != EntryKind::File {
            return Err("podgląd multimediów działa tylko na plikach".to_string());
        }
        let path = entry
            .path
            .clone()
            .ok_or_else(|| "brak ścieżki pliku do podglądu".to_string())?;
        let name = entry.name.clone();
        match location {
            PanelLocation::Media(list) => {
                let item = list.find(&path).ok_or("Brak nagrania")?;
                Ok(MediaPreviewSource::Online { path, name, item: item.clone() })
            }
            PanelLocation::Remote(remote) => {
                if !is_media_extension(&path) {
                    return Err("to nie jest rozpoznany plik audio ani video".to_string());
                }
                let stream_url = remote_media_preview_stream_target(&remote.resource, &path);
                Ok(MediaPreviewSource::Remote {
                    remote: remote.clone(),
                    path,
                    name,
                    stream_url,
                })
            }
            PanelLocation::Archive(archive) => {
                if !is_media_extension(&path) {
                    return Err("to nie jest rozpoznany plik audio ani video".to_string());
                }
                Ok(MediaPreviewSource::Archive {
                    archive: archive.archive_path.clone(),
                    path,
                    name,
                    size: entry.size_bytes,
                })
            }
            _ => {
                let resolved = entry
                    .link_target
                    .as_ref()
                    .filter(|target| target.is_file())
                    .cloned()
                    .unwrap_or(path);
                if !is_media_extension(&resolved) {
                    return Err("to nie jest rozpoznany plik audio ani video".to_string());
                }
                Ok(MediaPreviewSource::Local {
                    path: resolved,
                    name,
                })
            }
        }
    }

    fn process_media_preview_messages(&mut self) {
        let mut file_details = Vec::new();
        let notifications = {
            let Some(preview) = &mut self.media_preview else {
                return;
            };
            let events = preview.drain_events();
            let mut notifications = Vec::new();
            for event in events {
                match event {
                    MediaPreviewEvent::Started { id, name } if preview.accepts_event(id) => {
                        preview.active = true;
                        notifications.push(Ok(format!("odtwarzam podgląd {}", name)));
                    }
                    MediaPreviewEvent::Finished { id } if preview.accepts_event(id) => {
                        preview.mark_finished(id);
                        notifications.push(Ok("podgląd multimediów zakończony".to_string()));
                    }
                    MediaPreviewEvent::Error { id, message } if preview.accepts_event(id) => {
                        preview.mark_finished(id);
                        notifications.push(Err(format!("podgląd multimediów: {message}")));
                    }
                    MediaPreviewEvent::FileInspected(request, details) => {
                        file_details.push((request, details));
                    }
                    MediaPreviewEvent::BackgroundTransport { id, feedback } if preview.accepts_event(id) => {
                        if let Some(message) = feedback.spoken(self.view_options.audio_announcements) {
                            self.nvda.speak_non_interrupting(message);
                        }
                    }
                    _ => {}
                }
            }
            notifications
        };

        for notification in notifications {
            match notification {
                Ok(message) if self.view_options.audio_announcements => self.notify_non_interrupting(message),
                Ok(_) => {},
                Err(message) => self.report_error(message),
            }
        }
        for (request, details) in file_details {
            self.present_file_details(request, &details);
        }
    }

    unsafe fn go_up(&mut self, panel_index: usize) {
        if self.panels[panel_index].is_search_active() {
            self.exit_search_results(panel_index);
            return;
        }
        let location = self.panels[panel_index].location.clone();
        match location {
            PanelLocation::Media(list) => self.open_visit(panel_index, list.back()),
            PanelLocation::Partition(location) => self.partition_up(panel_index, location),
            PanelLocation::PartitionList(list) => self.partition_list_up(panel_index, list),
            PanelLocation::Drives => {
                let restore = self.panels[panel_index].last_filesystem_path.clone();
                self.panels[panel_index].location = PanelLocation::Filesystem(restore.clone());
                if let Err(error) = self.refresh_and_keep(panel_index, Some(restore.as_path())) {
                    self.report_error(error);
                }
            }
            PanelLocation::NetworkResources => {
                self.panels[panel_index].location = PanelLocation::Drives;
                if let Err(error) = self.refresh_and_keep(panel_index, None) {
                    self.report_error(error);
                }
            }
            PanelLocation::Remote(remote) => {
                if let Some(parent) = remote_parent_path(&remote.path) {
                    let child = remote.path.clone();
                    let next_remote = if remote.sftp_privilege_mode != SftpPrivilegeMode::Normal {
                        remote.downgraded_sftp_location(parent.clone())
                    } else {
                        RemoteLocation {
                            resource: remote.resource,
                            original_resource: remote.original_resource,
                            path: parent.clone(),
                            sftp_privilege_mode: remote.sftp_privilege_mode,
                        }
                    };
                    self.panels[panel_index].location = PanelLocation::Remote(next_remote);
                    if let Err(error) = self.refresh_and_keep(panel_index, Some(child.as_path())) {
                        self.report_error(error);
                    }
                } else {
                    self.show_connections(panel_index, &remote);
                }
            }
            PanelLocation::Archive(archive) => {
                if archive.inside_path.as_os_str().is_empty() {
                    let archive_path = archive.archive_path.clone();
                    let parent = archive_path
                        .parent()
                        .map(Path::to_path_buf)
                        .unwrap_or_else(|| PathBuf::from("."));
                    self.panels[panel_index].location = PanelLocation::Filesystem(parent.clone());
                    self.panels[panel_index].last_filesystem_path = parent;
                    if let Err(error) = self.refresh_and_keep(panel_index, Some(&archive_path)) {
                        self.report_error(error);
                    }
                } else {
                    let select = archive.inside_path.clone();
                    let parent = archive
                        .inside_path
                        .parent()
                        .map(Path::to_path_buf)
                        .unwrap_or_default();
                    self.panels[panel_index].location = PanelLocation::Archive(ArchiveLocation {
                        archive_path: archive.archive_path,
                        inside_path: parent,
                    });
                    if let Err(error) = self.refresh_and_keep(panel_index, Some(&select)) {
                        self.report_error(error);
                    }
                }
            }
            PanelLocation::FavoriteDirectories | PanelLocation::FavoriteFiles => {
                self.panels[panel_index].location = PanelLocation::Drives;
                if let Err(error) = self.refresh_and_keep(panel_index, None) {
                    self.report_error(error);
                }
            }
            PanelLocation::Filesystem(path) => {
                if let Some(parent) = path.parent() {
                    let select = path.clone();
                    self.panels[panel_index].location =
                        PanelLocation::Filesystem(parent.to_path_buf());
                    self.panels[panel_index].last_filesystem_path = parent.to_path_buf();
                    if let Err(error) = self.refresh_and_keep(panel_index, Some(select.as_path())) {
                        self.report_error(error);
                    }
                } else {
                    self.panels[panel_index].location = PanelLocation::Drives;
                    if let Err(error) = self.refresh_and_keep(panel_index, Some(path.as_path())) {
                        self.report_error(error);
                    }
                }
            }
        }
    }

    unsafe fn refresh_and_keep(
        &mut self,
        panel_index: usize,
        preferred_path: Option<&Path>,
    ) -> io::Result<()> {
        self.refresh_panel_after_mutation(panel_index, preferred_path.map(Path::to_path_buf))?;
        self.keep_refreshed_panel(panel_index);
        Ok(())
    }

    unsafe fn keep_refreshed_panel(&mut self, panel_index: usize) {
        self.focus_panel(panel_index, false);
        self.notify(if self.panels[panel_index].is_search_active() {
            "odświeżam wyniki wyszukiwania"
        } else {
            "ładowanie katalogu"
        });
    }

    fn announce_mark_change(&mut self, status: impl Into<String>) {
        let status = status.into();
        self.set_status(status.clone());
        speak_mark_change(&self.nvda, self.view_options, &status);
    }

    unsafe fn toggle_mark(&mut self, panel_index: usize) {
        let Some(entry) = self.panels[panel_index].selected_entry().cloned() else {
            self.notify("brak elementów");
            return;
        };
        if !entry.is_markable() {
            self.notify(entry.accessible_label(false, self.view_options, None));
            return;
        }
        let Some(path) = entry.mark_key().cloned() else {
            self.notify(entry.accessible_label(false, self.view_options, None));
            return;
        };

        let panel = &mut self.panels[panel_index];
        panel.range_selection = None;
        let selected = panel.selected;
        let Some(row) = panel.filter.row_index(selected, panel.entries.len()) else { return; };
        let marked = panel.marked.insert(path.clone());
        if !marked {
            panel.marked.remove(&path);
        }
        use windows_sys::Win32::UI::WindowsAndMessaging::{
            LB_DELETESTRING, LB_GETTOPINDEX, LB_INSERTSTRING,
        };
        let entry = &panel.entries[selected];
        let label = wide(&entry.visual_label(panel.marked.contains(&path), self.view_options, panel.result_folder(entry, self.view_options)));
        let top = SendMessageW(panel.list_hwnd, LB_GETTOPINDEX, 0, 0);
        SendMessageW(panel.list_hwnd, LB_DELETESTRING, row, 0);
        SendMessageW(
            panel.list_hwnd,
            LB_INSERTSTRING,
            row,
            label.as_ptr() as LPARAM,
        );
        SendMessageW(panel.list_hwnd, LB_SETCURSEL, row, 0);
        SendMessageW(panel.list_hwnd, LB_SETTOPINDEX, top as usize, 0);
        self.focus_panel(panel_index, false);
        self.announce_mark_change(if marked { "Zaznaczono" } else { "Odznaczono" });
    }

    unsafe fn extend_panel_selection(&mut self, panel_index: usize, forward: bool) {
        self.extend_panel_range(panel_index, forward, false);
    }

    unsafe fn extend_panel_range(&mut self, panel_index: usize, forward: bool, edge: bool) {
        use windows_sys::Win32::UI::WindowsAndMessaging::{
            LB_DELETESTRING, LB_GETTOPINDEX, LB_INSERTSTRING,
        };
        let panel = &mut self.panels[panel_index];
        let Some((row, next)) = panel.adjacent_selection_row(forward) else { return; };
        let entries = &panel.entries;
        let entry_at = |row| panel.filter.entry_index(row, entries.len()).and_then(|index| entries.get(index));
        let entry_count = entries.len();
        let next = if !edge { next } else if forward { panel.filter.len(entry_count) - 1 } else { 0 };
        let changed = range_selection::extend_to(&mut panel.range_selection, &mut panel.marked, row, next, |row| {
            entry_at(row).filter(|entry| entry.is_markable()).and_then(|entry| entry.mark_key().map(PathBuf::as_path))
        });
        let top = SendMessageW(panel.list_hwnd, LB_GETTOPINDEX, 0, 0);
        if changed.len() > 32 {
            SendMessageW(panel.list_hwnd, LB_RESETCONTENT, 0, 0);
            self.append_entries_to_panel(panel_index, 0);
        } else {
            for row in changed {
                if let Some(entry) = entry_at(row) {
                    let marked = entry.mark_key().is_some_and(|path| panel.marked.contains(path));
                    let label = wide(&entry.visual_label(marked, self.view_options, panel.result_folder(entry, self.view_options)));
                    SendMessageW(panel.list_hwnd, LB_DELETESTRING, row, 0);
                    SendMessageW(panel.list_hwnd, LB_INSERTSTRING, row, label.as_ptr() as LPARAM);
                }
            }
        }
        let panel = &mut self.panels[panel_index];
        SendMessageW(panel.list_hwnd, LB_SETTOPINDEX, top as usize, 0);
        SendMessageW(panel.list_hwnd, LB_SETCURSEL, next, 0);
        panel.selected = panel.filter.entry_index(next, entry_count).unwrap_or(panel.selected);
        self.announce_navigation_selection(panel_index);
        if edge {
            let count = self.panels[panel_index].visible_entries()
                .filter(|entry| entry.mark_key().is_some_and(|key| self.panels[panel_index].marked.contains(key)))
                .count();
            self.notify_non_interrupting(format!("Zaznaczono. {}", pluralized_elements(count)));
        }
    }

    unsafe fn mark_all(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        if !panel.filter.active() { panel.marked.clear(); }
        let mut count = 0;
        for index in panel.filter.indices(panel.entries.len()) {
            let entry = &panel.entries[index];
            if entry.is_markable() && let Some(path) = entry.mark_key() {
                panel.marked.insert(path.clone());
                count += 1;
            }
        }
        self.rebuild_panel(panel_index);
        self.focus_panel(panel_index, false);
        self.announce_mark_change(format!("Zaznaczono {}", pluralized_elements(count)));
    }

    unsafe fn unmark_all(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        let filtered = panel.filter.active();
        if filtered {
            for index in panel.filter.indices(panel.entries.len()) {
                if let Some(path) = panel.entries[index].mark_key() { panel.marked.remove(path); }
            }
        } else {
            panel.marked.clear();
        }
        self.rebuild_panel(panel_index);
        self.focus_panel(panel_index, false);
        self.announce_mark_change(if filtered { "Odznaczono widoczne elementy" } else { "Odznaczono wszystkie elementy" });
    }

    unsafe fn invert_marks(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        let visible_paths = panel.visible_entries()
            .filter(|entry| entry.is_markable())
            .filter_map(|entry| entry.mark_key().cloned())
            .collect::<Vec<_>>();
        for path in visible_paths {
            if !panel.marked.insert(path.clone()) {
                panel.marked.remove(&path);
            }
        }
        let count = panel.visible_entries()
            .filter_map(PanelEntry::mark_key)
            .filter(|path| panel.marked.contains(*path))
            .count();
        self.rebuild_panel(panel_index);
        self.focus_panel(panel_index, false);
        self.announce_mark_change(format!("Zaznaczono {}", pluralized_elements(count)));
    }

    unsafe fn apply_panel_sort(&mut self, sort: PanelSort) {
        let previous = self.view_options.sort;
        if previous != sort {
            self.sync_selection_from_control(self.active_panel);
            self.view_options.sort = sort;
            self.create_menu();
            for index in 0..self.panels.len() {
                let panel = &mut self.panels[index];
                panel.load_cancel.set_sort(sort);
                if panel.location.can_sort() && (!panel.loading || panel.current_remote_listing().is_some()) {
                    panel.resort_entries(sort);
                    self.rebuild_panel(index);
                }
            }
            self.save_settings_or_report();
        }
        if previous.folders_first != sort.folders_first {
            self.notify(if sort.folders_first { "Katalogi na początku listy" } else { "Sortuj katalogi razem z plikami" });
        } else {
            let direction = PanelSort::direction_label(sort.descending).to_lowercase();
            self.notify(format!("Sortowanie {}, {direction}", sort.by.criterion()));
        }
    }

    unsafe fn refresh_view_options(&mut self, reload_local: bool) -> io::Result<()> {
        self.create_menu();
        for panel_index in 0..2 {
            let preferred_path = self.panels[panel_index]
                .selected_entry()
                .and_then(|entry| entry.path.clone());
            if !matches!(
                self.panels[panel_index].location,
                PanelLocation::Drives | PanelLocation::NetworkResources
            ) {
                let reuse_entries = !reload_local
                    || !matches!(self.panels[panel_index].location, PanelLocation::Filesystem(_));
                self.request_panel_entries(panel_index, preferred_path, reuse_entries, None);
            }
        }
        self.focus_panel(self.active_panel, false);
        self.notify("odświeżono widok");
        Ok(())
    }

    unsafe fn refresh_toggled_view(&mut self, name: &str, shown: bool) {
        match self.refresh_view_options(false) {
            Ok(()) => self.notify(format!("{name}: {}", if shown { "włączone" } else { "wyłączone" })),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn refresh_panel_after_mutation(
        &mut self,
        panel_index: usize,
        preferred_path: Option<PathBuf>,
    ) -> io::Result<()> {
        self.start_panel_load(panel_index, preferred_path);
        Ok(())
    }

    unsafe fn exit_search_results(&mut self, panel_index: usize) {
        let Some(origin) = self.panels[panel_index].leave_search() else { return; };
        self.reset_panel_filter(panel_index);
        self.request_visit(panel_index, origin);
        self.notify("wyjście z wyników wyszukiwania");
    }

    unsafe fn mark_by_extension(&mut self, panel_index: usize) {
        let Some(extension) = ({
            self.notify("zaznaczanie po rozszerzeniu, pole edycji");
            show_input_dialog(
                self.hwnd,
                "Zaznacz po rozszerzeniu",
                "Rozszerzenie:",
                "",
                Some(&self.nvda),
            )
        }) else {
            self.notify("anulowano");
            return;
        };
        let normalized = extension.trim().trim_start_matches('.').to_lowercase();
        if normalized.is_empty() {
            self.notify("rozszerzenie nie może być puste");
            return;
        }
        let panel = &mut self.panels[panel_index];
        let mut matched = 0usize;
        for index in panel.filter.indices(panel.entries.len()) {
            let entry = &panel.entries[index];
            if entry.kind != EntryKind::File {
                continue;
            }
            let Some(path) = entry.mark_key() else {
                continue;
            };
            let entry_extension = Path::new(&entry.name)
                .extension()
                .map(|item| item.to_string_lossy().to_lowercase())
                .unwrap_or_default();
            if entry_extension == normalized {
                panel.marked.insert(path.clone());
                matched += 1;
            }
        }
        self.rebuild_panel(panel_index);
        self.focus_panel(panel_index, false);
        self.announce_mark_change(format!("Zaznaczono {}", pluralized_elements(matched)));
    }

    unsafe fn mark_by_name_pattern(&mut self, panel_index: usize) {
        let Some(pattern) = ({
            self.notify("zaznaczanie po nazwie, pole edycji");
            show_input_dialog_with_labels(
                self.hwnd,
                InputDialogLabels {
                    title: "Zaznacz po nazwie",
                    field: "Wzorzec nazwy",
                    instructions: Some(search_pattern::HINT),
                    accept: "&Zaznacz",
                    cancel: "&Anuluj",
                },
                "",
                Some(&self.nvda),
            )
        }) else {
            self.notify("anulowano");
            return;
        };
        let pattern = pattern.trim();
        if pattern.is_empty() {
            self.notify("nazwa nie może być pusta");
            return;
        }
        let query = match search_pattern::Pattern::filename(pattern) {
            Ok(query) => query,
            Err(error) => {
                self.report_error(error);
                return;
            }
        };
        let panel = &mut self.panels[panel_index];
        let mut matched = 0usize;
        for index in panel.filter.indices(panel.entries.len()) {
            let entry = &panel.entries[index];
            if !entry.is_markable() {
                continue;
            }
            let Some(path) = entry.mark_key() else {
                continue;
            };
            if query.matches(&entry.name) {
                panel.marked.insert(path.clone());
                matched += 1;
            }
        }
        self.rebuild_panel(panel_index);
        self.focus_panel(panel_index, false);
        self.announce_mark_change(format!("Zaznaczono {}", pluralized_elements(matched)));
    }

    // Operation targets in list order. Checks that only need to look at them
    // use this directly; operations take the sorted copy below.
    fn target_paths(&self, panel_index: usize) -> Result<impl Iterator<Item = &PathBuf>, String> {
        let panel = &self.panels[panel_index];
        if matches!(panel.location, PanelLocation::Media(_)) {
            return Err("Pobierz multimedia klawiszem F5.".into());
        }
        let mut marked = panel.visible_entries()
            .filter_map(|entry| entry.path.as_ref())
            .filter(|path| panel.marked.contains(*path))
            .peekable();
        if marked.peek().is_some() {
            return Ok(marked.chain(None));
        }
        if panel.only_hidden_marks() {
            return Err(panel_filter::HIDDEN_MARKS_MESSAGE.to_string());
        }

        let Some(entry) = panel.selected_entry() else {
            return Err("brak elementów".to_string());
        };
        if !entry.is_operable() {
            return Err("wybierz plik lub katalog".to_string());
        }
        let path = entry.path.as_ref().ok_or_else(|| "nie można wykonać operacji".to_string())?;
        Ok(marked.chain(Some(path)))
    }

    fn has_targets(&self, panel_index: usize) -> bool {
        self.target_paths(panel_index).is_ok()
    }

    fn current_targets(&self, panel_index: usize) -> Result<Vec<PathBuf>, String> {
        let mut items = self.target_paths(panel_index)?.cloned().collect::<Vec<_>>();
        items.sort();
        Ok(items)
    }

    fn recursive_targets(&self, panel_index: usize) -> Result<Vec<PathBuf>, String> {
        let mut paths = self.current_targets(panel_index)?;
        if self.panels[panel_index].is_search_active() {
            // current_targets sorts by path components, so each subtree is contiguous.
            paths.dedup_by(|path, previous| path.starts_with(previous.as_path()));
        }
        Ok(paths)
    }

    fn operation_selection(&self, panel: usize, paths: &[PathBuf]) -> String {
        if self.panels[panel].is_search_active() {
            let mut labels = paths.iter().take(3).map(|p| p.display().to_string()).collect::<Vec<_>>();
            if paths.len() > 3 { labels.push(format!("pozostałe: {}", paths.len() - 3)); }
            if paths.len() > 1 {
                format!("{}, {}", pluralized_elements(paths.len()), labels.join(", "))
            } else {
                labels.join(", ")
            }
        } else if (2..=3).contains(&paths.len()) {
            format!("{}, {}", pluralized_elements(paths.len()), confirmation_items(paths))
        } else {
            summarize_targets(paths)
        }
    }

    unsafe fn copy_selection_to_clipboard(&mut self, panel_index: usize, cut_mode: bool) {
        let targets = match self.recursive_targets(panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        let source_remote = self.remote_location_for_panel(panel_index);
        self.copy_targets_to_clipboard(Some(panel_index), source_remote, targets, cut_mode, None);
    }

    unsafe fn copy_targets_to_clipboard(
        &mut self,
        source_panel_index: Option<usize>,
        source_remote: Option<RemoteLocation>,
        targets: Vec<PathBuf>,
        cut_mode: bool,
        expected_sequence: Option<u32>,
    ) {
        let requested_operation = if cut_mode {
            ClipboardOperation::Move
        } else {
            ClipboardOperation::Copy
        };

        let expected_sequence = expected_sequence.or_else(|| source_remote.as_ref().map(|_| GetClipboardSequenceNumber()));
        let staging = if let Some(remote) = &source_remote {
            match self.stage_remote_targets_for_clipboard(remote, &targets) {
                Ok(Some(staging)) => Some(staging),
                Ok(None) => return,
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            }
        } else {
            None
        };
        let remote_cut = cut_mode && staging.is_some();
        let (paths, system_operation) = match &staging {
            Some(staging) => (staging.paths.as_slice(), ClipboardOperation::Copy),
            None => (targets.as_slice(), requested_operation),
        };

        match clipboard_files::publish(self.hwnd, paths, system_operation, expected_sequence) {
            Ok(Some(sequence)) => {
                let count = targets.len();
                let (staging_dir, paths_for_clipboard) = match staging {
                    Some(staging) => {
                        let (directory, paths) = staging.keep();
                        (Some(directory), paths)
                    }
                    None => (None, targets.clone()),
                };
                self.clear_internal_clipboard();
                self.clipboard = Some(AppClipboardState {
                    operation: requested_operation,
                    source_panel_index,
                    source_remote,
                    entries: targets
                        .into_iter()
                        .zip(paths_for_clipboard)
                        .map(|(source, system)| ClipboardEntry { source, system })
                        .collect(),
                    staging_dir,
                    clipboard_sequence: sequence,
                });
                if remote_cut {
                    self.notify("Wycięto do schowka. Poza Amiga FM pliki zostaną wklejone jako kopie");
                } else {
                    let verb = if cut_mode { "Wycięto" } else { "Skopiowano" };
                    self.notify_non_interrupting(format!("{verb} do schowka. {}", pluralized_elements(count)));
                }
            }
            Ok(None) => {
                drop(staging);
                show_info_prompt(
                    self.hwnd,
                    "Schowek zmienił się podczas przygotowania",
                    vec!["Zachowano bieżącą zawartość schowka.".into()],
                    Some(&self.nvda),
                );
            }
            Err(error) => {
                drop(staging);
                self.report_error(error);
            }
        }
    }

    unsafe fn paste_clipboard_into_panel(&mut self, panel_index: usize, choose_destination: bool) {
        self.paste_file_clipboard(panel_index, choose_destination);
    }

    unsafe fn paste_file_clipboard(&mut self, panel_index: usize, choose_destination: bool) -> HashSet<PathBuf> {
        let current_sequence = GetClipboardSequenceNumber();
        let internal = self.clipboard.as_ref()
            .filter(|clipboard| clipboard.clipboard_sequence == current_sequence);
        let from_amigafm = internal.is_some();
        let mut clipboard = match internal.cloned() {
            Some(clipboard) => clipboard,
            None => match clipboard_files::read(self.hwnd) {
                Ok(Some(clipboard)) => clipboard,
                Ok(None) => {
                    self.notify("schowek nie zawiera plików ani katalogów");
                    return HashSet::new();
                }
                Err(error) => {
                    self.report_error(error);
                    return HashSet::new();
                }
            },
        };

        if clipboard.entries.is_empty() {
            self.notify("schowek nie zawiera plików ani katalogów");
            return HashSet::new();
        }

        let moving = clipboard.operation == ClipboardOperation::Move;
        let destination = if choose_destination {
            let Some(destination) = self.choose_transfer_destination(panel_index, moving) else {
                return HashSet::new();
            };
            destination
        } else {
            transfer_destinations::Destination::Panel(panel_index)
        };
        let committed = self.transfer_targets(
            clipboard.source_panel_index,
            destination,
            clipboard.source_remote.clone(),
            clipboard.entries.iter().map(|entry| entry.source.clone()).collect(),
            moving,
            false,
        );
        // An incomplete transfer has already reported how much it saved.
        if committed.len() == clipboard.entries.len() {
            let verb = if moving { "Przeniesiono" } else { "Wklejono" };
            self.notify_result(format!("{verb} {}.", pluralized_elements(committed.len())));
        }
        if !moving {
            return HashSet::new();
        }
        if committed.is_empty() {
            return committed;
        }

        let active_cut = if from_amigafm {
            self
                .clipboard
                .as_mut()
                .filter(|clipboard| clipboard.clipboard_sequence == current_sequence)
        } else {
            Some(&mut clipboard)
        };
        if let Some(active_cut) = active_cut {
            let owner = self.hwnd;
            match active_cut.finish_cut(&committed, |expected_sequence, paths, operation| {
                clipboard_files::publish(owner, paths, operation, Some(expected_sequence))
            }) {
                Ok(true) if from_amigafm => self.clear_internal_clipboard(),
                Ok(_) => {}
                Err(error) => self.notify_non_interrupting(format!(
                    "Nie zaktualizowano schowka Windows po przeniesieniu. {error}"
                )),
            }
        }
        if clipboard.source_remote.is_none() {
            self.forget_recent_files_after_clipboard_move(&committed);
            committed
        } else {
            HashSet::new()
        }
    }

    fn current_single_target(&self, panel_index: usize) -> Result<PathBuf, String> {
        let mut targets = self.target_paths(panel_index)?;
        match (targets.next(), targets.next()) {
            (Some(single), None) => Ok(single.clone()),
            (None, _) => Err("brak elementów".to_string()),
            _ => Err("ta funkcja działa dla jednego elementu".to_string()),
        }
    }

    // Windows also shows properties of a drive: its size and free space.
    fn properties_target(&self, panel_index: usize) -> Result<PathBuf, String> {
        match self.panels[panel_index].selected_entry() {
            Some(PanelEntry { kind: EntryKind::Drive, path: Some(path), .. }) => Ok(path.clone()),
            _ => self.current_single_target(panel_index),
        }
    }

    fn remote_location_for_panel(&self, panel_index: usize) -> Option<RemoteLocation> {
        match &self.panels[panel_index].location {
            PanelLocation::Remote(remote) => Some(remote.clone()),
            _ => None,
        }
    }

    fn clear_internal_clipboard(&mut self) {
        if let Some(root) = self
            .clipboard
            .take()
            .and_then(|clipboard| clipboard.staging_dir)
        {
            let _ = fs::remove_dir_all(root);
        }
    }

    unsafe fn stage_remote_targets_for_clipboard(
        &mut self,
        remote: &RemoteLocation,
        targets: &[PathBuf],
    ) -> io::Result<Option<RemoteClipboardStaging>> {
        let Some(transfer_preparation::TransferSources {
            counts,
            items: target_summaries,
            sftp_fallback,
        }) = self.prepare_transfer_sources(targets, Some(remote)) else {
            return Ok(None);
        };

        let mut retry_remote = None;
        loop {
            let staging = RemoteClipboardStaging::new(targets)?;
            let worker_remote = remote.clone();
            let worker_retry = retry_remote.clone();
            let worker_fallback = sftp_fallback.clone();
            let worker_staged = staging.paths.clone();
            let worker_summaries = target_summaries.clone();
            let failed_remote = Arc::new(Mutex::new(None));
            let worker_failed_remote = failed_remote.clone();
            let outcome = run_progress_dialog(
                self.hwnd,
                "Przygotowanie schowka",
                build_progress_lines(
                    "przygotowanie schowka",
                    "Przygotowanie kopiowanych elementów.",
                    None,
                    Some(&staging.directory),
                    ItemCounts::default(),
                    counts,
                    Duration::ZERO,
                ),
                Some(&self.nvda),
                ProgressDialogOptions::file_transfer(),
                move |progress_hwnd, sender, cancel_flag, conflict_receiver| {
                    let mut progress = ProgressReporter::new(
                        sender,
                        progress_hwnd,
                        cancel_flag,
                        "przygotowanie schowka",
                        counts,
                        conflict_receiver,
                    );
                    for ((target, summary, needed_fallback), destination) in
                        worker_summaries.iter().zip(worker_staged.iter())
                    {
                        let source = worker_retry.as_ref()
                            .or_else(|| if *needed_fallback { worker_fallback.as_ref() } else { None })
                            .unwrap_or(&worker_remote);
                        let result = if progress.is_canceled() {
                            Ok(OperationResult::Canceled)
                        } else {
                            copy_remote_to_local_with_sftp_fallback(
                                source,
                                None,
                                target,
                                destination,
                                *summary,
                                &mut progress,
                            )
                        };
                        let result = if progress.is_canceled() {
                            Ok(OperationResult::Canceled)
                        } else {
                            result
                        };
                        match result {
                            Ok(OperationResult::Done) => {}
                            Ok(_) => {
                                progress.finish(
                                    "Przygotowanie schowka anulowane.",
                                    String::new(),
                                    WorkerOutcome::Canceled,
                                );
                                return;
                            }
                            Err(error) => {
                                *worker_failed_remote.lock().unwrap_or_else(std::sync::PoisonError::into_inner) =
                                    Some(source.clone());
                                progress.finish(
                                    &format!("Błąd: {error}"),
                                    format!("przygotowanie schowka zakończone błędem: {error}"),
                                    WorkerOutcome::Error(error.to_string()),
                                );
                                return;
                            }
                        }
                    }
                    progress.finish(
                        "Przygotowanie schowka ukończone.",
                        String::new(),
                        WorkerOutcome::Success,
                    );
                },
            )?;

            match outcome {
                WorkerOutcome::Success => return Ok(Some(staging)),
                WorkerOutcome::Canceled => return Ok(None),
                WorkerOutcome::Error(message) => {
                    drop(staging);
                    let failed = failed_remote.lock().unwrap_or_else(std::sync::PoisonError::into_inner).take();
                    if let Some(candidate) = failed.as_ref().and_then(|failed| self.next_sftp_retry_remote(failed, &message)) {
                        retry_remote = Some(candidate);
                        continue;
                    }
                    return Err(io::Error::other(message));
                }
            }
        }
    }

    unsafe fn transfer_targets(
        &mut self,
        source_panel_index: Option<usize>,
        destination: transfer_destinations::Destination,
        source_remote: Option<RemoteLocation>,
        targets: Vec<PathBuf>,
        move_mode: bool,
        show_prompt: bool,
    ) -> HashSet<PathBuf> {
        let mut cloud_folder = None;
        let (destination_panel_index, destination_remote, destination_dir) = match destination {
            transfer_destinations::Destination::Panel(index) if matches!(self.panels[index].location, PanelLocation::Partition(_)) => {
                if move_mode || source_remote.is_some() {
                    self.notify("Użyj Ctrl+C i Ctrl+V. Czytnik partycji nie usuwa źródeł.");
                } else {
                    self.copy_into_partition(index, targets);
                }
                return HashSet::new();
            }
            transfer_destinations::Destination::Panel(index) => {
                let remote = self.remote_location_for_panel(index);
                let directory = if let Some(remote) = &remote {
                    remote.path.clone()
                } else if let Some(path) = self.panels[index].current_dir_owned() {
                    path
                } else {
                    self.notify("Panel docelowy musi być katalogiem");
                    return HashSet::new();
                };
                (Some(index), remote, directory)
            }
            transfer_destinations::Destination::Folder(path) => {
                (self.panel_showing_transfer_folder(&path), None, path)
            }
            transfer_destinations::Destination::CloudFolder(folder) => {
                let path = folder.path.clone();
                cloud_folder = Some(folder);
                (self.panel_showing_transfer_folder(&path), None, path)
            }
            transfer_destinations::Destination::Remote(remote) => {
                let path = remote.path.clone();
                (None, Some(*remote), path)
            }
        };
        let mut destination_sftp_fallback: Option<RemoteLocation> = None;
        let destination_label = if let Some(remote) = &destination_remote {
            format!(
                "{}{}",
                remote.resource.effective_display_name(),
                remote_display_suffix(&remote.path)
            )
        } else {
            destination_dir.display().to_string()
        };

        let Some(transfer_preparation::TransferSources {
            counts,
            items: target_summaries,
            sftp_fallback: mut source_sftp_fallback,
        }) = self.prepare_transfer_sources(&targets, source_remote.as_ref()) else {
            return HashSet::new();
        };

        if show_prompt {
            let mut lines = vec![
                format!(
                    "Operacja: {}",
                    if move_mode { "przenoszenie" } else { "kopiowanie" }
                ),
                format!("Elementy: {}", source_panel_index.map_or_else(
                    || summarize_targets(&targets), |index| self.operation_selection(index, &targets))),
            ];
            if let Some(panel_index) = source_panel_index {
                lines.push(format!("Źródło: {}", self.panels[panel_index].location_label()));
            }
            lines.extend([
                format!("Cel: {destination_label}"),
                format!("Obiekty: {}", counts_description(counts)),
                format!("Rozmiar: {}", format_bytes(counts.bytes)),
            ]);
            if move_mode && cloud_folder.is_some() {
                lines.push("Po przeniesieniu synchronizację wykona aplikacja chmury.".into());
            }
            let accepted = show_transfer_prompt(
                self.hwnd,
                &transfer_confirmation(move_mode, &targets, &destination_label),
                lines,
                Some(&self.nvda),
            );
            if !accepted {
                self.notify("anulowano");
                return HashSet::new();
            }
        }

        let operation_directory = if let Some(folder) = cloud_folder {
            match run_read_only_worker(self.hwnd, "Sprawdzanie folderu chmury", vec![destination_label.clone()], &self.nvda, move |_| folder.resolve()) {
                Ok(Some(Ok(path))) => path,
                Ok(None) => return HashSet::new(),
                Ok(Some(Err(error))) | Err(error) => {
                    self.report_error(format!("Nie można użyć folderu chmury. {error}"));
                    return HashSet::new();
                }
            }
        } else {
            destination_dir.clone()
        };
        if source_remote.is_none() && destination_remote.is_none() {
            if !self.check_local_transfer_targets(&targets, &operation_directory) {
                return HashSet::new();
            }
        } else if let (Some(source), Some(destination)) = (&source_remote, &destination_remote)
            && source.resource.stable_key() == destination.resource.stable_key()
        {
            for (target, summary, _) in &target_summaries {
                let Some(name) = target.file_name() else { continue; };
                let path = remote_child_path(&destination_dir, &name.to_string_lossy());
                if path == *target || (summary.directories != 0 && destination_dir.starts_with(target)) {
                    self.notify("Folder docelowy wskazuje plik źródłowy albo znajduje się wewnątrz folderu źródłowego");
                    return HashSet::new();
                }
            }
        }

        if destination_remote.is_none()
            && !self.confirm_free_space(&target_summaries, &operation_directory, move_mode && source_remote.is_none())
        {
            return HashSet::new();
        }

        let move_on_same_server = move_mode
            && source_remote
                .as_ref()
                .zip(destination_remote.as_ref())
                .is_some_and(|(source, destination)| {
                    source.resource.stable_key() == destination.resource.stable_key()
                });
        let copy_then_remove = move_mode
            && !move_on_same_server
            && (source_remote.is_some() || destination_remote.is_some());
        let settled = Arc::new(Mutex::new(HashMap::<PathBuf, bool>::new()));
        let undo_records = Arc::new(Mutex::new(Vec::new()));
        let local_moves = Arc::new(Mutex::new(Vec::new()));
        let partial_destination = Arc::new(Mutex::new(None::<PathBuf>));
        let failed_items = Arc::new(Mutex::new(Vec::<(PathBuf, String)>::new()));
        let merges = Arc::new(Mutex::new(transfer_merge::MergeState::default()));
        let conflict_answers = transfer_merge::SharedAnswers::default();
        let failed_reversible_replacement = Arc::new(AtomicBool::new(false));
        // The message contains names of files, so it cannot tell why the operation stopped.
        let access_refused = Arc::new(AtomicBool::new(false));
        let initial_lines = vec![
            "Sprawdzam foldery źródłowe i docelowe.".to_owned(),
            format!("Do {}: {}", if move_mode { "przeniesienia" } else { "skopiowania" }, counts_description(counts)),
            format!("Cel: {destination_label}"),
        ];
        let progress_options = ProgressDialogOptions::file_transfer();
        let (outcome, result_shown) = loop {
            let progress_source_remote = source_remote.clone();
            let progress_destination_remote = destination_remote.clone();
            let progress_source_sftp_fallback = source_sftp_fallback.clone();
            let progress_destination_sftp_fallback = destination_sftp_fallback.clone();
            let progress_targets = target_summaries.clone();
            let progress_destination = operation_directory.clone();
            let progress_displayed_parent = destination_dir.clone();
            let progress_settled = settled.clone();
            let progress_undo = undo_records.clone();
            let progress_local_moves = local_moves.clone();
            let progress_partial_destination = partial_destination.clone();
            let progress_failed_items = failed_items.clone();
            let progress_merges = merges.clone();
            let progress_answers = conflict_answers.clone();
            let progress_failed_replacement = failed_reversible_replacement.clone();
            let progress_access_refused = access_refused.clone();
            access_refused.store(false, Ordering::Relaxed);
            let assigned = self.settings.assigned_cloud_folders.clone();
            let outcome = match run_progress_dialog(
                self.hwnd,
                if move_mode {
                    "Przenoszenie plików"
                } else {
                    "Kopiowanie plików"
                },
                initial_lines.clone(),
                Some(&self.nvda),
                progress_options,
                move |progress_hwnd, sender, cancel_flag, conflict_receiver| {
                    let mut progress = ProgressReporter::new(
                        sender,
                        progress_hwnd,
                        cancel_flag,
                        if move_mode {
                            "przenoszenie"
                        } else {
                            "kopiowanie"
                        },
                        counts,
                        conflict_receiver,
                    );
                    progress.report_saved_counts = true;
                    progress_failed_items.lock().unwrap_or_else(std::sync::PoisonError::into_inner).clear();
                    progress.problems = progress_merges.lock().unwrap_or_else(std::sync::PoisonError::into_inner).restart();
                    progress.conflict_answers = progress_answers;
                    // Request real cloud attributes on this worker only. This
                    // also keeps the origin, conflict and final snapshot consistent.
                    let _cloud_metadata = transfer_io::cloud_move::visible_metadata();
                    if progress_source_remote.is_none() && progress_destination_remote.is_none() {
                        progress.transfer_roots = cloud_folders::Snapshot::discover(&assigned);
                    }

                    for (target, summary, source_needs_fallback) in &progress_targets {
                        if progress.is_canceled() {
                            progress.finish("Operacja anulowana.", String::new(), WorkerOutcome::Canceled);
                            return;
                        }
                        if let Some(saved) = progress_settled.lock().unwrap_or_else(std::sync::PoisonError::into_inner).get(target).copied() {
                            let partial = progress_merges.lock().unwrap_or_else(std::sync::PoisonError::into_inner).partial.contains(target);
                            if !saved && !partial {
                                progress.publication.skipped.add(*summary);
                            }
                            progress.add_counts(*summary, "Wznawiam pracę na pozostałych pozycjach.", None, None);
                            continue;
                        }
                        let Some(file_name) = target.file_name() else {
                            continue;
                        };
                        let destination = if progress_destination_remote.is_none() && progress_source_remote.is_some() {
                            match transfer_io::local_child(&progress_destination, &file_name.to_string_lossy()) {
                                Ok(path) => path,
                                Err(error) => {
                                    let message = format!("Nie można zapisać nazwy elementu z serwera. {error}");
                                    progress.finish(&message, message.clone(), WorkerOutcome::Error(message.clone()));
                                    return;
                                }
                            }
                        } else {
                            progress_destination.join(file_name)
                        };
                        let destination_remote = progress_destination_remote.as_ref();
                        let source_fallback = progress_source_sftp_fallback.as_ref();
                        let destination_fallback = progress_destination_sftp_fallback.as_ref();
                        let source_remote = if *source_needs_fallback {
                            source_fallback.or(progress_source_remote.as_ref())
                        } else {
                            progress_source_remote.as_ref()
                        };
                        progress.failed = None;
                        let local = source_remote.is_none() && destination_remote.is_none();
                        // Runs once for the selected item or for each entry of a joined folder.
                        let mut transfer_item = |target: &Path, destination: &Path, summary: ItemCounts, progress: &mut ProgressReporter| -> io::Result<OperationResult> {
                            progress.replacement_requires_bin = false;
                            // A copy that passes through a working file has no local original to describe.
                            progress.local_transfer_source = source_remote.is_none().then(|| target.to_path_buf());
                            let previous_numbered_copies = progress.numbered_copies.len();
                            let verification_remote = source_fallback.or(source_remote);
                            let source_before = if copy_then_remove {
                                progress.update(
                                    "Sprawdzanie stanu źródła przed przeniesieniem.",
                                    Some(target),
                                    Some(destination),
                                );
                                Some(match verification_remote {
                                    Some(remote) => transfer_io::MoveSourceSnapshot::capture_remote(
                                        remote, target, &mut progress.connections,
                                    )?,
                                    None => transfer_io::MoveSourceSnapshot::capture(None, target)?,
                                })
                            } else {
                                None
                            };
                            let result = match (source_remote, destination_remote) {
                                (None, None) if move_mode => {
                                    let mut undo = None;
                                    let result = move_item(target, destination, summary, progress, Some(&mut undo));
                                    if let Some(step) = undo {
                                        progress_undo.lock().unwrap_or_else(std::sync::PoisonError::into_inner).push(step);
                                    }
                                    result
                                }
                                (None, None) => {
                                    let displayed_parent = destination.parent()
                                        .and_then(|parent| parent.strip_prefix(&progress_destination).ok())
                                        .filter(|inside| !inside.as_os_str().is_empty())
                                        .map_or_else(|| progress_displayed_parent.clone(), |inside| progress_displayed_parent.join(inside));
                                    let (result, undo) = copy_item(target, destination, &displayed_parent, summary, progress)?;
                                    if let Some(step) = undo {
                                        progress_undo.lock().unwrap_or_else(std::sync::PoisonError::into_inner).push(step);
                                    }
                                    Ok(result)
                                }
                                (None, Some(remote)) => copy_local_to_remote_with_sftp_fallback(
                                    remote,
                                    destination_fallback,
                                    target,
                                    destination,
                                    summary,
                                    progress,
                                ),
                                (Some(remote), None) => copy_remote_to_local_with_sftp_fallback(
                                    remote,
                                    source_fallback,
                                    target,
                                    destination,
                                    summary,
                                    progress,
                                ),
                                (Some(source), Some(target_server)) if move_on_same_server => {
                                    let remote = if target_server.uses_sftp_sudo() {
                                        target_server
                                    } else {
                                        source
                                    };
                                    let mut undo = None;
                                    let result = move_remote_with_sftp_fallback(
                                        remote,
                                        source_fallback.or(destination_fallback),
                                        target,
                                        destination,
                                        summary,
                                        progress,
                                        &mut undo,
                                    );
                                    if let Some(step) = undo {
                                        progress_undo.lock().unwrap_or_else(std::sync::PoisonError::into_inner).push(step);
                                    }
                                    result
                                }
                                (Some(source), Some(target_server)) => copy_remote_to_remote_with_sftp_fallback(
                                    source,
                                    target_server,
                                    source_fallback,
                                    destination_fallback,
                                    target,
                                    destination,
                                    summary,
                                    progress,
                                ),
                            }?;
                            if let Some(before) = source_before.as_ref().filter(|_| result == OperationResult::Done) {
                                let saved = progress.copied_destination(destination, previous_numbered_copies);
                                if let Some(remote) = verification_remote {
                                    if let Some(tree) = before.sudo_tree() {
                                        if let Err(error) = verify_network_move_source(
                                            remote, before, target, &saved, progress,
                                        ) {
                                            progress.partial_move_destination = Some(saved);
                                            return Err(error);
                                        }
                                        sftp_sudo_transfer::remove_copied_source(remote, target, &saved, tree, progress)?;
                                    } else {
                                        finish_remote_move_from_copy(remote, target, &saved, before, progress)?;
                                    }
                                } else {
                                    finish_local_move_from_copy(target, &saved, before, progress)?;
                                }
                            }
                            if result == OperationResult::Done && move_mode && local {
                                let saved = progress.copied_destination(destination, previous_numbered_copies);
                                progress_local_moves.lock().unwrap_or_else(std::sync::PoisonError::into_inner)
                                    .push((target.to_path_buf(), saved));
                            }
                            Ok(result)
                        };
                        let result = transfer_merge::Job {
                            source: source_remote.map_or(transfer_merge::Place::Local,
                                |remote| transfer_merge::Place::Remote(remote, source_fallback)),
                            destination: destination_remote.map_or(transfer_merge::Place::Local,
                                |remote| transfer_merge::Place::Remote(remote, destination_fallback)),
                            move_mode,
                            state: &progress_merges,
                        }.run(target, &destination, *summary, &mut progress, &mut transfer_item);
                        // Nothing of a busy item was saved, so the other items can still follow.
                        let busy = progress_targets.len() > 1 && progress.partial_move_destination.is_none()
                            && result.as_ref().is_err_and(transfer_io::cloud_move::is_busy);
                        let failed = progress.failed.take();
                        let result = result.map_err(|error| {
                            let text = error.to_string();
                            let refused = is_sftp_retry_error(&error);
                            progress_access_refused.store(refused && !busy, Ordering::Relaxed);
                            // The sudo retry recognizes the beginning of the server error.
                            let text = if local || !refused {
                                failed_items::describe(target, failed.as_deref(), &error)
                            } else {
                                format!("{}. Dotyczy: {}", text.trim_end_matches('.'), failed_items::label(target, failed.as_deref()))
                            };
                            io::Error::new(error.kind(), text)
                        });
                        if busy && let Err(error) = &result {
                            progress.problems.push(error.to_string());
                            progress_failed_items.lock().unwrap_or_else(std::sync::PoisonError::into_inner)
                                .push((target.clone(), error.to_string()));
                            continue;
                        }
                        if result.is_err() && progress.replacement_requires_bin {
                            progress_failed_replacement.store(true, Ordering::Relaxed);
                        }
                        if let Some(path) = progress.partial_move_destination.take() {
                            *progress_partial_destination
                                .lock()
                                .unwrap_or_else(std::sync::PoisonError::into_inner) = Some(path);
                        }
                        use transfer_merge::{Joined, Outcome};
                        match result {
                            Ok(Outcome::Single(OperationResult::Done) | Outcome::Joined(Joined::Complete)) => {
                                progress_settled.lock().unwrap_or_else(std::sync::PoisonError::into_inner).insert(target.clone(), true);
                            }
                            // The copy is as complete as the user wanted. A moved folder stays with the skipped entries.
                            Ok(Outcome::Joined(joined @ (Joined::Skipped | Joined::Failed))) => {
                                let done = joined == Joined::Skipped && !move_mode;
                                progress_settled.lock().unwrap_or_else(std::sync::PoisonError::into_inner).insert(target.clone(), done);
                                if !done {
                                    progress_merges.lock().unwrap_or_else(std::sync::PoisonError::into_inner).partial.insert(target.clone());
                                }
                            }
                            Ok(Outcome::Single(OperationResult::Skipped)) => {
                                progress_settled.lock().unwrap_or_else(std::sync::PoisonError::into_inner).insert(target.clone(), false);
                                progress.publication.skipped.add(*summary);
                                progress.add_counts(
                                    *summary,
                                    "Element pominięto.",
                                    Some(target),
                                    Some(&destination),
                                );
                            }
                            Ok(Outcome::Single(OperationResult::Canceled) | Outcome::Joined(Joined::Canceled)) => {
                                progress.finish(
                                    "Operacja anulowana.",
                                    String::new(),
                                    WorkerOutcome::Canceled,
                                );
                                return;
                            }
                            Err(error) if progress_partial_destination.lock().unwrap_or_else(std::sync::PoisonError::into_inner).is_some() => {
                                let message = error.to_string();
                                progress.finish(&message, message.clone(), WorkerOutcome::Error(message.clone()));
                                return;
                            }
                            Err(error) => {
                                progress.finish(
                                    &format!("Błąd: {error}"),
                                    format!("operacja zakończona błędem: {error}"),
                                    WorkerOutcome::Error(error.to_string()),
                                );
                                return;
                            }
                        }
                    }

                    if !progress.problems.is_empty() {
                        let summary = failed_items::summary(&progress.problems);
                        progress.finish(
                            if move_mode { "Przenoszenie ukończone częściowo." } else { "Kopiowanie ukończone częściowo." },
                            String::new(),
                            WorkerOutcome::Error(summary),
                        );
                        return;
                    }
                    progress.finish(
                        if move_mode {
                            "Przenoszenie ukończone."
                        } else {
                            "Kopiowanie ukończone."
                        },
                        String::new(),
                        WorkerOutcome::Success,
                    );
                },
            ) {
                Ok(outcome) => outcome,
                Err(error) => break (WorkerOutcome::Error(error.to_string()), false),
            };

            let closes_for_retry = progress_options.closes_for_sftp_retry(&outcome);
            let mut retry_remote = false;
            if closes_for_retry
                && access_refused.load(Ordering::Relaxed)
                && let WorkerOutcome::Error(message) = &outcome
            {
                if is_sftp_source_retry_message(message) {
                    if let Some(remote) = source_sftp_fallback.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        source_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                    if !retry_remote
                        && let Some(remote) = source_remote.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        source_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                } else if is_sftp_destination_retry_message(message) {
                    if let Some(remote) = destination_sftp_fallback.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        destination_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                    if !retry_remote
                        && let Some(remote) = destination_remote.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        destination_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                } else {
                    if let Some(remote) = source_sftp_fallback.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        source_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                    if !retry_remote
                        && source_sftp_fallback.is_some()
                        && let Some(remote) = destination_remote.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        destination_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                    if !retry_remote
                        && let Some(remote) = destination_sftp_fallback.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        destination_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                    if !retry_remote
                        && let Some(remote) = source_remote.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        source_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                    if !retry_remote
                        && let Some(remote) = destination_remote.clone()
                        && let Some(candidate) = self.next_sftp_retry_remote(&remote, message)
                    {
                        destination_sftp_fallback = Some(candidate);
                        retry_remote = true;
                    }
                }
            }
            if retry_remote {
                continue;
            }
            break (outcome, !closes_for_retry);
        };

        let mut settled = settled.lock().unwrap_or_else(std::sync::PoisonError::into_inner);
        let mut merges = std::mem::take(&mut *merges.lock().unwrap_or_else(std::sync::PoisonError::into_inner));
        let partial_destination = partial_destination.lock().unwrap_or_else(std::sync::PoisonError::into_inner).take();
        let mut committed: HashSet<_> = settled.iter().filter(|(_, done)| **done).map(|(path, _)| path.clone()).collect();
        let mut local_moves = std::mem::take(&mut *local_moves.lock().unwrap_or_else(std::sync::PoisonError::into_inner));
        let failed_items = std::mem::take(&mut *failed_items.lock().unwrap_or_else(std::sync::PoisonError::into_inner));
        let problems: Vec<_> = failed_items.iter().map(|(_, problem)| problem.clone())
            .chain(merges.problems.values().cloned()).collect();
        if source_remote.is_none() && destination_remote.is_none() {
            local_moves.append(&mut merges.emptied);
        }
        let mut renamed_copies = Vec::new();
        let canceled = outcome == WorkerOutcome::Canceled;
        let finished = match outcome {
            WorkerOutcome::Success => true,
            WorkerOutcome::Canceled => false,
            WorkerOutcome::Error(message)
                if partial_destination.is_none()
                    && !failed_reversible_replacement.load(Ordering::Relaxed)
                    && source_remote.is_none()
                    && destination_remote.is_none()
                    && access_refused.load(Ordering::Relaxed)
                    && is_permission_denied_message(&message) =>
            {
                let remaining: Vec<_> = targets.iter()
                    .filter(|path| !settled.contains_key(*path) && failed_items.iter().all(|(failed, _)| failed != *path))
                    .cloned().collect();
                if !self.confirm_elevated_operation(
                    if move_mode {
                        "przenoszenie"
                    } else {
                        "kopiowanie"
                    },
                    vec![
                        format!("Pozostałe elementy: {}", summarize_targets(&remaining)),
                        format!("Cel: {destination_label}"),
                        format!("Obiekty: {}", counts_description(counts)),
                    ],
                ) {
                    self.notify("anulowano");
                    false
                } else {
                    match self.finish_transfer_elevated(&remaining, &operation_directory, move_mode, &merges, &conflict_answers) {
                        Ok(Some(elevated)) => {
                            for (target, plan) in &elevated.targets {
                                match plan {
                                    elevated_transfer::Plan::Complete => { committed.insert(target.clone()); }
                                    elevated_transfer::Plan::Skipped => { settled.insert(target.clone(), false); }
                                    _ => { merges.partial.insert(target.clone()); }
                                }
                            }
                            renamed_copies = elevated.renamed_copies;
                            // These entries have no undo records.
                            merges.units += elevated.done.len();
                            merges.settled.extend(elevated.done.iter().map(|(source, _)| (source.clone(), true)));
                            merges.approved.extend(targets.iter()
                                .filter(|target| elevated.done.iter().any(|(source, _)| source != *target && source.starts_with(target))).cloned());
                            if move_mode {
                                local_moves.extend(elevated.done);
                            }
                            match elevated.error {
                                Some(error) => { self.report_error(error); false }
                                None => {
                                    if !problems.is_empty() {
                                        self.report_error(failed_items::summary(&problems));
                                    }
                                    true
                                }
                            }
                        }
                        Ok(None) => {
                            self.notify("anulowano");
                            false
                        }
                        Err(error) => {
                            self.report_error(error);
                            false
                        }
                    }
                }
            }
            WorkerOutcome::Error(message) => {
                if result_shown {
                    self.set_status(format!("błąd: {message}"));
                } else if partial_destination.is_some() {
                    self.notify_non_interrupting(message);
                } else {
                    self.report_error(message);
                }
                false
            }
        };
        let skipped = settled.iter().filter(|(path, done)| !**done && !merges.partial.contains(*path)).count();
        drop(settled);
        let entries = std::mem::take(&mut *undo_records.lock().unwrap_or_else(std::sync::PoisonError::into_inner));
        let undo_kind = if move_mode { file_undo::Kind::Move } else { file_undo::Kind::Copy };
        // Each entry of a joined folder has its own undo record.
        let recorded = committed.iter().filter(|path| !merges.approved.contains(*path)).count() + merges.units;
        let joined_move = move_mode && !merges.approved.is_empty() && merges.units > 0;
        let undoable = !joined_move && entries.len() == recorded;
        if joined_move {
            self.file_undo.record_joined_move();
        } else {
            self.file_undo.record(undo_kind, entries, recorded);
        }
        transfer_merge::keep_outermost_moves(&mut local_moves);
        let mut moved_paths = file_undo::Changes::default();
        for (from, to) in &local_moves {
            moved_paths.record_move(from, to);
        }
        let reloaded = self.retarget_local_panels(&moved_paths);
        self.update_local_file_references(&local_moves, undoable);

        let accounted = targets.iter().filter(|path| merges.partial.contains(*path)).count();
        let summary = partial_transfer_summary(move_mode, canceled, committed.len(), skipped, failed_items.len(), targets.len() - accounted);
        let renamed = (!renamed_copies.is_empty()).then(|| format!("Zapisano jako {}", renamed_copies.join(", ")));
        let notes: Vec<_> = summary.into_iter().chain(merges.note(move_mode, &committed)).chain(renamed).collect();
        let summary = (!notes.is_empty()).then(|| notes.join(". "));
        if committed.is_empty() {
            // A joined folder can be changed on both sides even when it was not finished.
            if merges.units > 0 {
                for index in [source_panel_index.filter(|_| move_mode), destination_panel_index].into_iter().flatten() {
                    if !reloaded[index]
                        && let Err(error) = self.refresh_panel_after_mutation(index, None)
                    {
                        self.report_error(error);
                    }
                }
            }
            if let Some(path) = partial_destination
                && let Some(panel_index) = destination_panel_index
                && let Err(error) = self.refresh_panel_after_mutation(panel_index, Some(path))
            {
                self.report_error(error);
            }
            if let Some(summary) = summary {
                self.notify_result(summary);
            }
            return committed;
        }

        if let Some(source_panel_index) = source_panel_index {
            let panel = &mut self.panels[source_panel_index];
            let search = panel.is_search_active();
            panel.marked.retain(|path| {
                !committed.contains(path) && !(search && path.ancestors().skip(1).any(|p| committed.contains(p)))
            });
        }

        if let Some(source_panel_index) = source_panel_index
            && Some(source_panel_index) != destination_panel_index
            && !reloaded[source_panel_index]
        {
            let preferred = if move_mode {
                self.panels[source_panel_index].preferred_path_after_removal(&committed)
            } else {
                None
            };
            let added = if destination_remote.is_some() { Vec::new() } else {
                committed.iter().filter_map(|path| path.file_name())
                    .map(|name| destination_dir.join(name)).collect::<Vec<_>>()
            };
            if let Err(error) = self.refresh_known_items(source_panel_index, preferred, &added) {
                self.report_error(error);
            }
        }
        if move_mode && source_panel_index.is_none() && source_remote.is_none() {
            for (index, already_loaded) in reloaded.into_iter().enumerate() {
                if already_loaded || Some(index) == destination_panel_index { continue; }
                let panel = &mut self.panels[index];
                if !committed.iter().any(|path| panel.includes_local_path(path)) {
                    continue;
                }
                panel.marked.retain(|path| !committed.contains(path));
                let preferred = panel.selected_entry().and_then(|entry| entry.path.clone())
                    .filter(|path| !committed.contains(path));
                if let Err(error) = self.refresh_panel_after_mutation(index, preferred) {
                    self.report_error(error);
                }
            }
        }
        if let Some(destination_panel_index) = destination_panel_index {
            let focus_target = partial_destination.or_else(|| local_moves.iter().find(|(source, _)| targets.contains(source))
                .and_then(|(_, destination)| destination.file_name()).map(|name| destination_dir.join(name)))
                .or_else(|| targets.iter()
                .filter(|path| committed.contains(*path))
                .find_map(|target| target.file_name().map(|name| destination_dir.join(name))));
            if !reloaded[destination_panel_index]
                && let Err(error) = self.refresh_panel_after_mutation(destination_panel_index, focus_target)
            {
                self.report_error(error);
            }
        }
        if finished {
            self.remember_transfer_directory(&destination_dir, destination_remote.as_ref());
            if show_prompt && targets.len() > 1 && committed.len() == targets.len() {
                let verb = if move_mode { "Przeniesiono" } else { "Skopiowano" };
                self.notify_result(format!("{verb}. {}", pluralized_elements(committed.len())));
            }
        }
        if let Some(summary) = summary {
            self.notify_result(summary);
        }
        committed
    }

    /// Asks about the remaining conflicts and finishes the transfer in the elevated process.
    /// Returns None when the user cancels.
    unsafe fn finish_transfer_elevated(
        &mut self,
        targets: &[PathBuf],
        directory: &Path,
        move_mode: bool,
        merges: &transfer_merge::MergeState,
        answers: &transfer_merge::SharedAnswers,
    ) -> io::Result<Option<elevated_transfer::Finished>> {
        let pairs: Vec<_> = targets.iter().filter_map(|target| Some((target.clone(), directory.join(target.file_name()?)))).collect();
        let state = merges.clone();
        // Joined folders can hold thousands of files, so they are read outside the window thread.
        let found = match run_read_only_worker(self.hwnd, "Sprawdzanie pozostałych pozycji",
            vec![directory.display().to_string()], &self.nvda,
            move |canceled| pairs.iter().map(|(source, destination)| elevated_transfer::scan(source, destination, &state, canceled))
                .collect::<io::Result<Vec<_>>>())?
        {
            Some(found) => found?,
            None => return Ok(None),
        };
        let mut items = Vec::new();
        let mut plans = Vec::new();
        let (owner, nvda) = (self.hwnd, &self.nvda);
        let mut ask = |source: &Path, destination: &Path, backup| {
            let given = answers.lock().unwrap_or_else(std::sync::PoisonError::into_inner).already_given(destination, backup);
            if let Some(choice) = given {
                return choice;
            }
            let details = transfer_io::cloud_move::details(Some(source), destination);
            let (choice, for_all) = choose_transfer_conflict(owner, destination, true, backup, details, Some(nvda));
            if for_all {
                answers.lock().unwrap_or_else(std::sync::PoisonError::into_inner).remember_for_all(ConflictPolicy { choice, backup });
            }
            choice
        };
        for entry in &found {
            let target = &entry.source;
            let first = items.len();
            let plan = elevated_transfer::plan(entry, merges.approved.contains(target), move_mode, &mut ask, &mut items)?;
            if plan == elevated_transfer::Plan::Canceled {
                return Ok(None);
            }
            plans.push((target.clone(), plan, first..items.len()));
        }
        if items.is_empty() {
            return Ok(Some(elevated_transfer::Finished::new(plans, &items, Vec::new(), None)));
        }
        match run_elevated_local_request(ElevatedLocalOperation::CopyMove { items: items.clone(), move_mode }) {
            Ok(mut response) => {
                let done = response.as_mut().map(|response| std::mem::take(&mut response.transferred)).unwrap_or_default();
                Ok(Some(elevated_transfer::Finished::new(plans, &items, done, elevated_result(response).err())))
            }
            Err(error) if is_uac_canceled_error(&error) => Ok(None),
            Err(error) => Err(error),
        }
    }

    unsafe fn refresh_favorite_panels(&mut self) {
        for panel_index in 0..2 {
            if matches!(
                self.panels[panel_index].location,
                PanelLocation::FavoriteDirectories | PanelLocation::FavoriteFiles
            ) {
                let _ = self.refresh_panel_after_mutation(panel_index, None);
            }
        }
    }

    unsafe fn refresh_network_panels(&mut self) {
        for panel_index in 0..2 {
            if matches!(
                self.panels[panel_index].location,
                PanelLocation::NetworkResources | PanelLocation::Remote(_)
            ) {
                let _ = self.refresh_panel_after_mutation(panel_index, None);
            }
        }
    }

    unsafe fn add_network_resource(&mut self, mut resource: NetworkResource) {
        let key = resource.stable_key();
        if self
            .settings
            .network_resources
            .iter()
            .any(|existing| existing.stable_key() == key)
        {
            self.notify("połączenie sieciowe już istnieje");
            return;
        }
        resource.ensure_profile_id();
        self.settings.network_resources.push(resource.clone());
        self.settings.network_resources.sort_by(|left, right| {
            left.effective_display_name()
                .to_lowercase()
                .cmp(&right.effective_display_name().to_lowercase())
        });
        self.save_settings_or_report();
        self.refresh_network_panels();
        self.notify(format!(
            "dodano połączenie sieciowe {}",
            resource.effective_display_name()
        ));
    }

    fn remembered_sftp_root_password(&self, resource: &NetworkResource) -> Option<String> {
        self.settings
            .network_resources
            .iter()
            .find(|existing| existing.stable_key() == resource.stable_key())
            .map(|existing| existing.root_password.clone())
            .filter(|password| !password.is_empty())
            .or_else(|| {
                (!resource.root_password.is_empty()).then(|| resource.root_password.clone())
            })
    }

    fn remembered_sftp_sudo_password(&self, resource: &NetworkResource) -> Option<String> {
        self.settings
            .network_resources
            .iter()
            .find(|existing| existing.stable_key() == resource.stable_key())
            .map(|existing| existing.sudo_password.clone())
            .filter(|password| !password.is_empty())
            .or_else(|| {
                (!resource.sudo_password.is_empty()).then(|| resource.sudo_password.clone())
            })
    }

    unsafe fn remember_sftp_root_password(&mut self, resource: &NetworkResource, password: &str) {
        let key = resource.stable_key();
        for existing in &mut self.settings.network_resources {
            if existing.stable_key() == key {
                existing.root_password = password.to_string();
            }
        }
        for panel in &mut self.panels {
            if let PanelLocation::Remote(remote) = &mut panel.location
                && remote.resource.stable_key() == key
            {
                remote.resource.root_password = password.to_string();
                remote.original_resource.root_password = password.to_string();
            }
        }
        self.save_settings_or_report();
    }

    unsafe fn remember_sftp_sudo_password(&mut self, resource: &NetworkResource, password: &str) {
        let key = resource.stable_key();
        for existing in &mut self.settings.network_resources {
            if existing.stable_key() == key {
                existing.sudo_password = password.to_string();
            }
        }
        for panel in &mut self.panels {
            if let PanelLocation::Remote(remote) = &mut panel.location
                && remote.resource.stable_key() == key
            {
                remote.resource.sudo_password = password.to_string();
                remote.original_resource.sudo_password = password.to_string();
            }
        }
        self.save_settings_or_report();
    }

    unsafe fn clear_sftp_root_password(&mut self, resource: &NetworkResource) {
        let key = resource.stable_key();
        let mut changed = false;
        for existing in &mut self.settings.network_resources {
            if existing.stable_key() == key && !existing.root_password.is_empty() {
                existing.root_password.clear();
                changed = true;
            }
        }
        for panel in &mut self.panels {
            if let PanelLocation::Remote(remote) = &mut panel.location
                && remote.resource.stable_key() == key
                && !remote.resource.root_password.is_empty()
            {
                remote.resource.root_password.clear();
                remote.original_resource.root_password.clear();
            }
        }
        if changed {
            self.save_settings_or_report();
        }
    }

    unsafe fn clear_sftp_sudo_password(&mut self, resource: &NetworkResource) {
        let key = resource.stable_key();
        let mut changed = false;
        for existing in &mut self.settings.network_resources {
            if existing.stable_key() == key && !existing.sudo_password.is_empty() {
                existing.sudo_password.clear();
                changed = true;
            }
        }
        for panel in &mut self.panels {
            if let PanelLocation::Remote(remote) = &mut panel.location
                && remote.resource.stable_key() == key
                && !remote.resource.sudo_password.is_empty()
            {
                remote.resource.sudo_password.clear();
                remote.original_resource.sudo_password.clear();
            }
        }
        if changed {
            self.save_settings_or_report();
        }
    }

    unsafe fn resolve_sftp_root_resource(
        &mut self,
        resource: &NetworkResource,
        force_prompt: bool,
    ) -> Option<NetworkResource> {
        if resource.protocol != NetworkProtocol::Sftp {
            return None;
        }

        let password = if !force_prompt {
            if let Some(password) = self.remembered_sftp_root_password(resource) {
                password
            } else {
                let password = show_password_dialog(
                    self.hwnd,
                    "Uprawnienia root SFTP",
                    "Hasło roota:",
                    Some(&self.nvda),
                    None,
                )?;
                let trimmed = password.trim().to_string();
                if trimmed.is_empty() {
                    self.notify("hasło roota nie może być puste");
                    return None;
                }
                let remember = show_choice_prompt(
                    self.hwnd,
                    "Zapamiętać hasło roota",
                    vec![
                        "Czy zapamiętać hasło roota dla tego połączenia SFTP?".to_string(),
                        resource.summary_line(),
                    ],
                    vec![
                        DialogButton {
                            id: ID_DIALOG_YES,
                            label: "Tak",
                            is_default: true,
                        },
                        DialogButton {
                            id: ID_DIALOG_NO,
                            label: "Nie",
                            is_default: false,
                        },
                    ],
                    Some(&self.nvda),
                ) == ID_DIALOG_YES;
                if remember {
                    self.remember_sftp_root_password(resource, &trimmed);
                }
                trimmed
            }
        } else {
            self.clear_sftp_root_password(resource);
            let password = show_password_dialog(
                self.hwnd,
                "Uprawnienia root SFTP",
                "Hasło roota:",
                Some(&self.nvda),
                Some("Serwer nie przyjął hasła roota. Podaj je ponownie."),
            )?;
            let trimmed = password.trim().to_string();
            if trimmed.is_empty() {
                self.notify("hasło roota nie może być puste");
                return None;
            }
            let remember = show_choice_prompt(
                self.hwnd,
                "Zapamiętać hasło roota",
                vec![
                    "Czy zapamiętać nowe hasło roota dla tego połączenia SFTP?".to_string(),
                    resource.summary_line(),
                ],
                vec![
                    DialogButton {
                        id: ID_DIALOG_YES,
                        label: "Tak",
                        is_default: true,
                    },
                    DialogButton {
                        id: ID_DIALOG_NO,
                        label: "Nie",
                        is_default: false,
                    },
                ],
                Some(&self.nvda),
            ) == ID_DIALOG_YES;
            if remember {
                self.remember_sftp_root_password(resource, &trimmed);
            }
            trimmed
        };

        let mut elevated = resource.clone();
        elevated.username = "root".to_string();
        elevated.password = password.clone();
        elevated.root_password = password;
        elevated.anonymous = false;
        elevated.ssh_key.clear();
        Some(elevated)
    }

    unsafe fn resolve_sftp_sudo_resource(
        &mut self,
        resource: &NetworkResource,
        force_prompt: bool,
        root_refused: bool,
    ) -> Option<NetworkResource> {
        if resource.protocol != NetworkProtocol::Sftp
            || resource.username.trim().is_empty()
            || resource.username.eq_ignore_ascii_case("root")
        {
            return None;
        }

        let password = if !force_prompt {
            if let Some(password) = self.remembered_sftp_sudo_password(resource) {
                password
            } else {
                let accepted = show_choice_prompt(
                    self.hwnd,
                    "Uprawnienia sudo SFTP",
                    vec![
                        if root_refused {
                            "Logowanie jako root nie powiodło się.".to_string()
                        } else {
                            format!("Użytkownik {} nie ma uprawnień do tej operacji.", resource.username.trim())
                        },
                        format!(
                            "Czy spróbować wykonać operację przez sudo dla użytkownika {}?",
                            resource.username.trim()
                        ),
                        resource.summary_line(),
                    ],
                    vec![
                        DialogButton {
                            id: ID_DIALOG_YES,
                            label: "Tak",
                            is_default: true,
                        },
                        DialogButton {
                            id: ID_DIALOG_NO,
                            label: "Nie",
                            is_default: false,
                        },
                    ],
                    Some(&self.nvda),
                ) == ID_DIALOG_YES;
                if !accepted {
                    return None;
                }
                let password = show_password_dialog(
                    self.hwnd,
                    "Uprawnienia sudo SFTP",
                    "Hasło sudo:",
                    Some(&self.nvda),
                    None,
                )?;
                let trimmed = password.trim().to_string();
                if trimmed.is_empty() {
                    self.notify("hasło sudo nie może być puste");
                    return None;
                }
                let remember = show_choice_prompt(
                    self.hwnd,
                    "Zapamiętać hasło sudo",
                    vec![
                        "Czy zapamiętać hasło sudo dla tego połączenia SFTP?".to_string(),
                        resource.summary_line(),
                    ],
                    vec![
                        DialogButton {
                            id: ID_DIALOG_YES,
                            label: "Tak",
                            is_default: true,
                        },
                        DialogButton {
                            id: ID_DIALOG_NO,
                            label: "Nie",
                            is_default: false,
                        },
                    ],
                    Some(&self.nvda),
                ) == ID_DIALOG_YES;
                if remember {
                    self.remember_sftp_sudo_password(resource, &trimmed);
                }
                trimmed
            }
        } else {
            self.clear_sftp_sudo_password(resource);
            let password = show_password_dialog(
                self.hwnd,
                "Uprawnienia sudo SFTP",
                "Hasło sudo:",
                Some(&self.nvda),
                Some("Serwer nie przyjął hasła sudo albo nie wykonał polecenia. Podaj hasło ponownie."),
            )?;
            let trimmed = password.trim().to_string();
            if trimmed.is_empty() {
                self.notify("hasło sudo nie może być puste");
                return None;
            }
            let remember = show_choice_prompt(
                self.hwnd,
                "Zapamiętać hasło sudo",
                vec![
                    "Czy zapamiętać nowe hasło sudo dla tego połączenia SFTP?".to_string(),
                    resource.summary_line(),
                ],
                vec![
                    DialogButton {
                        id: ID_DIALOG_YES,
                        label: "Tak",
                        is_default: true,
                    },
                    DialogButton {
                        id: ID_DIALOG_NO,
                        label: "Nie",
                        is_default: false,
                    },
                ],
                Some(&self.nvda),
            ) == ID_DIALOG_YES;
            if remember {
                self.remember_sftp_sudo_password(resource, &trimmed);
            }
            trimmed
        };

        let mut elevated = resource.clone();
        elevated.sudo_password = password;
        Some(elevated)
    }

    unsafe fn promote_sftp_remote_for_retry(
        &mut self,
        remote: &mut Option<RemoteLocation>,
        force_prompt: bool,
    ) -> bool {
        let Some(current) = remote.clone() else {
            return false;
        };
        if current.resource.protocol != NetworkProtocol::Sftp {
            return false;
        }
        if current.resource.username.eq_ignore_ascii_case("root") && !force_prompt {
            return false;
        }
        let Some(resource) = self.resolve_sftp_root_resource(&current.resource, force_prompt)
        else {
            return false;
        };
        *remote = Some(RemoteLocation {
            resource,
            original_resource: current.original_resource.clone(),
            path: current.path,
            sftp_privilege_mode: SftpPrivilegeMode::Root,
        });
        true
    }

    unsafe fn prepare_sftp_sudo_retry(
        &mut self,
        remote: &RemoteLocation,
        force_prompt: bool,
        root_refused: bool,
    ) -> Option<RemoteLocation> {
        let resource = self.resolve_sftp_sudo_resource(&remote.original_resource, force_prompt, root_refused)?;
        Some(RemoteLocation {
            resource,
            original_resource: remote.original_resource.clone(),
            path: remote.path.clone(),
            sftp_privilege_mode: SftpPrivilegeMode::Sudo,
        })
    }

    unsafe fn next_sftp_retry_remote(
        &mut self,
        current: &RemoteLocation,
        error_message: &str,
    ) -> Option<RemoteLocation> {
        if current.resource.protocol != NetworkProtocol::Sftp
            || !is_sftp_retry_message(error_message)
        {
            return None;
        }

        if current.uses_sftp_sudo() {
            return is_sudo_auth_failure_message(error_message)
                .then(|| self.prepare_sftp_sudo_retry(current, true, false))
                .flatten();
        }

        if current.uses_sftp_root() || current.resource.username.eq_ignore_ascii_case("root") {
            if is_auth_failure_message(error_message) {
                let mut root_retry = Some(current.clone());
                if self.promote_sftp_remote_for_retry(&mut root_retry, true) {
                    return root_retry;
                }
                return self.prepare_sftp_sudo_retry(current, false, true);
            }
            return None;
        }

        if is_auth_failure_message(error_message) {
            return None;
        }

        if !current.resource.username.trim().is_empty()
            && !current.resource.username.eq_ignore_ascii_case("root")
        {
            if let Some(sudo_retry) = self.prepare_sftp_sudo_retry(current, false, false) {
                return Some(sudo_retry);
            }
        }

        let mut root_retry = Some(current.clone());
        if self.promote_sftp_remote_for_retry(&mut root_retry, false) {
            return root_retry;
        }
        None
    }

    unsafe fn confirm_elevated_operation(
        &mut self,
        operation_label: &str,
        details: Vec<String>,
    ) -> bool {
        let mut lines = vec![
            "Próbujesz wykonać operację wymagającą uprawnień administratora.".to_string(),
            format!("Operacja: {operation_label}"),
        ];
        lines.extend(details.into_iter().filter(|line| !line.trim().is_empty()));
        lines.push("Czy chcesz przyznać uprawnienia tej operacji?".to_string());
        show_choice_prompt(
            self.hwnd,
            "Uprawnienia administratora",
            lines,
            vec![
                DialogButton {
                    id: ID_DIALOG_OK,
                    label: "Uzyskaj uprawnienia",
                    is_default: true,
                },
                DialogButton {
                    id: ID_DIALOG_CANCEL,
                    label: "Anuluj",
                    is_default: false,
                },
            ],
            Some(&self.nvda),
        ) == ID_DIALOG_OK
    }

    fn selected_network_resource(&self, panel_index: usize) -> Option<NetworkResource> {
        self.panels[panel_index]
            .selected_entry()
            .and_then(|entry| entry.network_resource.as_deref().cloned())
    }

    unsafe fn update_open_remote_resources(
        &mut self,
        old_key: &str,
        replacement: Option<&NetworkResource>,
    ) {
        for panel in &mut self.panels {
            if let PanelLocation::Remote(remote) = &mut panel.location
                && remote.resource.stable_key() == old_key
            {
                if let Some(resource) = replacement {
                    remote.resource = resource.clone();
                } else {
                    panel.location = PanelLocation::NetworkResources;
                }
            }
        }
    }

    fn network_keys_except(&self, edited: Option<&str>) -> Vec<String> {
        self.settings.network_resources.iter()
            .map(NetworkResource::stable_key)
            .filter(|key| Some(key.as_str()) != edited)
            .collect()
    }

    unsafe fn edit_selected_network_resource(&mut self, panel_index: usize) {
        let Some(existing) = self.selected_network_resource(panel_index) else {
            self.notify("wybierz zapisane połączenie sieciowe");
            return;
        };
        let old_key = existing.stable_key();
        self.set_status(EDIT_NETWORK_CONNECTION_LABEL);
        let Some(updated) =
            show_network_connection_dialog(self.hwnd, EDIT_NETWORK_CONNECTION_LABEL, "Zapisz",
                Some(existing.clone()), self.network_keys_except(Some(&old_key)))
        else {
            self.notify("anulowano");
            return;
        };
        let new_key = updated.stable_key();
        if new_key != old_key
            && self
                .settings
                .network_resources
                .iter()
                .any(|resource| resource.stable_key() == new_key)
        {
            self.notify("połączenie sieciowe już istnieje");
            return;
        }
        if let Some(resource) = self
            .settings
            .network_resources
            .iter_mut()
            .find(|resource| resource.stable_key() == old_key)
        {
            *resource = updated.clone();
        }
        self.settings.network_resources.sort_by(|left, right| {
            left.effective_display_name()
                .to_lowercase()
                .cmp(&right.effective_display_name().to_lowercase())
        });
        self.update_open_remote_resources(&old_key, Some(&updated));
        self.save_settings_or_report();
        self.refresh_network_panels();
        self.notify(format!(
            "zapisano połączenie sieciowe {}",
            updated.effective_display_name()
        ));
    }

    unsafe fn remove_selected_network_resource(&mut self, panel_index: usize) {
        let Some(resource) = self.selected_network_resource(panel_index) else {
            self.notify("wybierz zapisane połączenie sieciowe");
            return;
        };
        let accepted = show_operation_prompt(
            self.hwnd,
            "Usuń połączenie sieciowe",
            vec![
                "Czy usunąć zapisane połączenie sieciowe?".to_string(),
                resource.summary_line(),
            ],
            Some(&self.nvda),
        );
        if !accepted {
            self.notify("anulowano");
            return;
        }
        let old_key = resource.stable_key();
        self.settings
            .network_resources
            .retain(|entry| entry.stable_key() != old_key);
        self.update_open_remote_resources(&old_key, None);
        self.save_settings_or_report();
        self.refresh_network_panels();
        self.notify(format!(
            "usunięto połączenie sieciowe {}",
            resource.effective_display_name()
        ));
    }

    unsafe fn show_network_resource_dialog(&mut self, initial: Option<NetworkResource>) {
        self.set_status(ADD_NETWORK_CONNECTION_LABEL);
        if let Some(resource) = show_network_connection_dialog(self.hwnd, ADD_NETWORK_CONNECTION_LABEL, "Dodaj",
            initial, self.network_keys_except(None))
        {
            self.add_network_resource(resource);
        } else {
            self.notify("anulowano");
        }
    }

    unsafe fn discover_network_servers(&mut self) {
        self.notify("trwa wyszukiwanie serwerów w sieci lokalnej");
        let shared_scan = Arc::new(Mutex::new(None::<DiscoveryScanResult>));
        let worker_scan = shared_scan.clone();
        let cache_snapshot = self.discovery_cache.clone();
        let initial_lines = build_discovery_progress_lines(
            "Przygotowanie skanowania.",
            None,
            0,
            0,
            0,
            0,
            Duration::ZERO,
        );
        let outcome = match run_progress_dialog(
            self.hwnd,
            "Wyszukiwanie serwerów w sieci lokalnej",
            initial_lines,
            Some(&self.nvda),
            ProgressDialogOptions::default(),
            move |progress_hwnd, sender, cancel_flag, _conflict_receiver| {
                let mut send_lines = |lines: Vec<String>| {
                    let _ = sender.send(ProgressEvent::Update(lines));
                    unsafe {
                        PostMessageW(progress_hwnd, WM_PROGRESS_EVENT, 0, 0);
                    }
                };
                match discover_local_servers_with_progress(
                    cancel_flag.clone(),
                    cache_snapshot,
                    &mut send_lines,
                ) {
                    Ok(scan) => {
                        let found = scan.servers.len();
                        if let Ok(mut shared) = worker_scan.lock() {
                            *shared = Some(scan.clone());
                        }
                        let _ = sender.send(ProgressEvent::Finished {
                            lines: build_discovery_progress_lines(
                                if found == 0 {
                                    "Nie znaleziono serwerów w sieci lokalnej."
                                } else {
                                    "Wyszukiwanie ukończone."
                                },
                                None,
                                scan.processed_hosts,
                                scan.total_hosts,
                                found,
                                scan.cache_hits,
                                scan.elapsed,
                            ),
                            speech: if found == 0 {
                                "nie znaleziono serwerów w sieci lokalnej".to_string()
                            } else {
                                format!("znaleziono {}", pluralized_elements(found))
                            },
                            outcome: WorkerOutcome::Success,
                        });
                        unsafe {
                            PostMessageW(progress_hwnd, WM_PROGRESS_EVENT, 0, 0);
                        }
                    }
                    Err(error)
                        if error.kind() == io::ErrorKind::Interrupted
                            || cancel_flag.load(Ordering::Relaxed) =>
                    {
                        let _ = sender.send(ProgressEvent::Finished {
                            lines: build_discovery_progress_lines(
                                "Wyszukiwanie anulowane.",
                                None,
                                0,
                                0,
                                0,
                                0,
                                Duration::ZERO,
                            ),
                            speech: "anulowano".to_string(),
                            outcome: WorkerOutcome::Canceled,
                        });
                        unsafe {
                            PostMessageW(progress_hwnd, WM_PROGRESS_EVENT, 0, 0);
                        }
                    }
                    Err(error) => {
                        let _ = sender.send(ProgressEvent::Finished {
                            lines: vec![
                                "Operacja: wyszukiwanie serwerów".to_string(),
                                format!("Błąd: {error}"),
                            ],
                            speech: format!("wyszukiwanie zakończone błędem: {error}"),
                            outcome: WorkerOutcome::Error(error.to_string()),
                        });
                        unsafe {
                            PostMessageW(progress_hwnd, WM_PROGRESS_EVENT, 0, 0);
                        }
                    }
                }
            },
        ) {
            Ok(outcome) => outcome,
            Err(error) => {
                self.report_error(error);
                return;
            }
        };

        match outcome {
            WorkerOutcome::Success => {
                let Some(scan) = shared_scan.lock().ok().and_then(|scan| scan.clone()) else {
                    self.notify("nie znaleziono danych skanowania");
                    return;
                };
                self.discovery_cache.update_from_scan(&scan);
                self.save_settings_or_report();
                let servers = scan.servers;
                if servers.is_empty() {
                    self.notify("nie znaleziono serwerów w sieci lokalnej");
                    show_info_prompt(
                        self.hwnd,
                        "Wyszukiwanie serwerów",
                        vec!["Nie znaleziono serwerów w sieci lokalnej.".to_string()],
                        Some(&self.nvda),
                    );
                    return;
                }
                self.notify(format!("znaleziono {}", pluralized_elements(servers.len())));
                if let Some(server) = show_discovery_dialog(self.hwnd, servers, Some(&self.nvda)) {
                    self.show_network_resource_dialog(Some(server.to_resource_template()));
                } else {
                    self.notify("anulowano");
                }
            }
            WorkerOutcome::Canceled => self.notify("anulowano"),
            WorkerOutcome::Error(message) => self.report_error(message),
        }
    }

    unsafe fn open_remote_file_in_background(
        &mut self,
        remote: RemoteLocation,
        path: PathBuf,
        entry_name: String,
        client: Option<RemoteClient>,
    ) {
        if remote_edit::supports(&remote.resource, &path) {
            self.open_webdav_edit(remote.resource, path);
            return;
        }
        if let Some(stream_target) = remote_media_stream_target(&remote.resource, &path) {
            match open_with_system_target(&stream_target) {
                Ok(()) => {
                    self.notify_non_interrupting(format!("otwieram strumień {}", entry_name));
                    return;
                }
                Err(_) => {}
            }
        }
        let Some(copy) = self.prepare_remote_application_copy(remote, &path, None, client) else {
            return;
        };
        match open_with_system(&copy) {
            Ok(()) => self.notify_non_interrupting(format!("otwieram {entry_name}")),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn prepare_remote_application_copy(
        &mut self,
        mut remote: RemoteLocation,
        path: &Path,
        destination: Option<PathBuf>,
        mut client: Option<RemoteClient>,
    ) -> Option<PathBuf> {
        let entry_name = display_name(path);
        let temporary = destination.is_none();
        let target = match destination.map_or_else(
            || unique_temp_file_path(
                "AmigaFmNativeRemote",
                &format!("{}_{}", remote.resource.effective_display_name(), entry_name),
            ),
            Ok,
        ) {
            Ok(path) => path,
            Err(error) => {
                self.report_error(error);
                return None;
            }
        };
        loop {
            let remote_for_worker = remote.clone();
            let client_for_worker = client.take();
            let path_for_worker = path.to_path_buf();
            let target_for_worker = target.clone();
            let worker_entry_name = entry_name.clone();
            let initial_lines = vec![
                "Operacja: pobieranie".to_string(),
                "Przygotowanie pobierania pliku.".to_string(),
                format!("Źródło: {}", path.display()),
                "Dane: ustalanie rozmiaru".to_string(),
            ];
            let outcome = match run_progress_dialog(
                self.hwnd,
                "Pobieranie pliku z zasobu",
                initial_lines,
                Some(&self.nvda),
                ProgressDialogOptions {
                    auto_close_on_success: true,
                    auto_close_on_retryable_error: true,
                    ..ProgressDialogOptions::default()
                },
                move |progress_hwnd, sender, cancel_flag, conflict_receiver| {
                    let mut progress = ProgressReporter::new(
                        sender,
                        progress_hwnd,
                        cancel_flag.clone(),
                        "pobieranie",
                        ItemCounts::default(),
                        conflict_receiver,
                    );
                    let result = transfer_io::stage_converted_file(
                        &target_for_worker, false, &cancel_flag, |staged| {
                            download_remote_application_payload(
                                &remote_for_worker, client_for_worker, &path_for_worker, staged,
                                &target_for_worker, &cancel_flag, &mut progress,
                            )
                        },
                    );
                    match result {
                        Ok(_) => {
                            progress.finish(
                                "Pobieranie ukończone.",
                                format!("pobrano {}", worker_entry_name),
                                WorkerOutcome::Success,
                            );
                        }
                        Err(error) if is_canceled_io_error(&error) || progress.is_canceled() => {
                            progress.finish(
                                "Pobieranie anulowane.",
                                "anulowano".to_string(),
                                WorkerOutcome::Canceled,
                            );
                        }
                        Err(error) => {
                            progress.finish(
                                &format!("Błąd: {error}"),
                                format!("pobieranie zakończone błędem: {error}"),
                                WorkerOutcome::Error(error.to_string()),
                            );
                        }
                    }
                },
            ) {
                Ok(outcome) => outcome,
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
            };

            match outcome {
                WorkerOutcome::Success => {
                    if temporary {
                        temp_cleanup::remove_when_closed(&target);
                    }
                    return Some(target);
                }
                WorkerOutcome::Canceled => {
                    self.notify("anulowano");
                    return None;
                }
                WorkerOutcome::Error(message)
                    if is_sftp_retry_message(&message)
                        && remote.resource.protocol == NetworkProtocol::Sftp =>
                {
                    if let Some(candidate) = self.next_sftp_retry_remote(&remote, &message) {
                        remote = candidate;
                        continue;
                    }
                    self.notify("anulowano");
                    return None;
                }
                WorkerOutcome::Error(message) => {
                    self.report_error(message);
                    return None;
                }
            }
        }
    }

    unsafe fn open_webdav_edit(&mut self, resource: NetworkResource, path: PathBuf) {
        let name = display_name(&path);
        if let Some(Err(error)) = self.open_webdav_edit_with(resource, path, open_with_system) {
            self.report_error(format!("Nie można otworzyć kopii roboczej pliku {name}. {error}"));
        }
    }

    unsafe fn open_webdav_edit_with(
        &mut self,
        resource: NetworkResource,
        path: PathBuf,
        launch: impl FnOnce(&Path) -> io::Result<()>,
    ) -> Option<io::Result<()>> {
        let key = match remote_edit::key(&resource, &path) {
            Ok(key) => key,
            Err(error) => {
                self.report_error(error);
                return None;
            }
        };
        // The user can delete a working copy. Then the document is downloaded again.
        if let Some(copy) = self.remote_edits.local_copy(&key)
            && transfer_io::LocalPathState::regular_file(copy).is_ok_and(|state| state.is_some())
        {
            return self.settle_webdav_copy(&key, &resource, &display_name(&path)).map(|copy| launch(&copy));
        }

        // An existing copy is only read here. The comparison with the server comes later.
        let saved = remote_edit::is_saved(&key, &path);
        let name = display_name(&path);
        let result = Arc::new(Mutex::new(None));
        let worker_result = result.clone();
        let worker_key = key.clone();
        let worker_resource = resource.clone();
        let outcome = run_progress_dialog(
            self.hwnd,
            "Otwieranie dokumentu WebDAV",
            vec![format!("Przygotowywanie kopii roboczej pliku {}.", display_name(&path))],
            Some(&self.nvda),
            ProgressDialogOptions {
                auto_close_on_success: true,
                defer_open: saved,
                ..ProgressDialogOptions::default()
            },
            move |hwnd, sender, cancel, conflict| {
                let mut progress = ProgressReporter::new(
                    sender, hwnd, cancel, "otwieranie dokumentu WebDAV", ItemCounts::default(), conflict,
                );
                let prepared = remote_edit::prepare(worker_resource, &path, &worker_key, &mut progress);
                if progress.is_canceled() {
                    progress.finish("Anulowano.", "anulowano".to_owned(), WorkerOutcome::Canceled);
                } else {
                    match prepared {
                        Ok(edit) => {
                            *worker_result.lock().expect("working copy result") = Some(edit);
                            progress.finish(
                                "Kopia robocza jest gotowa.",
                                if saved { String::new() } else { "kopia robocza jest gotowa".to_owned() },
                                WorkerOutcome::Success,
                            );
                        }
                        Err(error) => {
                            let message = error.to_string();
                            progress.finish(&message, message.clone(), WorkerOutcome::Error(message.clone()));
                        }
                    }
                }
            },
        );
        match outcome {
            Ok(WorkerOutcome::Success) => {
                let Some(edit) = result.lock().ok().and_then(|mut slot| slot.take()) else {
                    self.report_error("Nie można otworzyć kopii roboczej");
                    return None;
                };
                let (document, fresh) = (edit.document.clone(), edit.fresh);
                match self.remote_edits.start(key.clone(), edit, self.hwnd as usize, WM_REMOTE_EDIT_EVENT) {
                    Ok(()) if fresh => {}
                    Ok(()) => {
                        return self.settle_webdav_copy(&key, &resource, &name).map(|copy| launch(&copy));
                    }
                    Err(error) => self.report_error(format!(
                        "Zmiany pozostaną w kopii roboczej {}. {error}",
                        document.display()
                    )),
                }
                return Some(launch(&document));
            }
            Ok(WorkerOutcome::Canceled) => self.notify("anulowano"),
            Ok(WorkerOutcome::Error(message)) => self.set_status(message),
            Err(error) => self.report_error(error),
        }
        None
    }

    unsafe fn prepare_archive_copy(
        &mut self,
        archive: &Path,
        item: &Path,
        size: Option<u64>,
        destination: Option<PathBuf>,
    ) -> Option<PathBuf> {
        let name = archive_entry_name(item);
        if let Err(message) = file_apps::validate_filename(&name) {
            self.notify(message);
            return None;
        }
        let (target, temporary_dir) = match destination {
            Some(target) => (target, None),
            None => match unique_temp_file_path("AmigaFmNativeArchive", "open") {
                Ok(folder) => (folder.join(&name), Some(folder)),
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
            },
        };
        let worker_archive = archive.to_path_buf();
        let worker_item = item.to_path_buf();
        let worker_target = target.clone();
        let result = run_simple_worker_dialog(
            self.hwnd,
            "Wypakowywanie kopii z archiwum",
            vec![format!("Archiwum: {}", archive.display()), format!("Plik: {name}")],
            Some(&self.nvda),
            move |cancel| {
                if let Some(folder) = &temporary_dir {
                    fs::create_dir(folder)?;
                }
                let result = extract_archive_copy(&worker_archive, &worker_item, size, &worker_target, cancel);
                if let Some(folder) = temporary_dir {
                    if result.is_ok() {
                        temp_cleanup::remove_when_closed(&worker_target);
                    } else {
                        let _ = fs::remove_dir(folder);
                    }
                }
                result
            },
            None,
        );
        match result {
            Ok(WorkerOutcome::Success) => Some(target),
            Ok(WorkerOutcome::Canceled) => None,
            Ok(WorkerOutcome::Error(message)) => {
                self.set_status(message);
                None
            }
            Err(error) => {
                self.report_error(error);
                None
            }
        }
    }

    unsafe fn extract_selected_archive_items(&mut self, panel_index: usize, mode: ExtractMode) {
        let destination = match self.archive_extract_destination(panel_index, mode) {
            Ok(path) => path,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        let jobs = match self.archive_extract_jobs(panel_index, mode, &destination) {
            Ok(jobs) => jobs,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        if jobs.is_empty() {
            self.notify("brak archiwów do wypakowania");
            return;
        }
        let mut destinations = vec![destination];
        if self.unpacks_beside_found_archives(panel_index, mode) {
            destinations = jobs.iter().filter_map(|job| job.archive_path.parent()).map(Path::to_path_buf).collect();
            destinations.sort();
            destinations.dedup();
        }
        let destination_label = match destinations.as_slice() {
            [single] => single.display().to_string(),
            _ => "obok każdego archiwum".to_string(),
        };
        let mut counts = ItemCounts::default();
        let mut job_summaries = Vec::new();
        for job in &jobs {
            let listing = match self.panels[panel_index].archive_listing.current(&job.archive_path) {
                Some(listing) => Ok(listing),
                None => parse_archive_list(&job.archive_path).map(Arc::new),
            };
            match listing.map(|listing| archive_extract_counts(&listing, &job.items)) {
                Ok(summary) => {
                    counts.add(summary);
                    job_summaries.push((job.clone(), summary));
                }
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            }
        }
        let lines = vec![
            format!("Archiwa: {}", pluralized_elements(jobs.len())),
            format!("Cel: {destination_label}"),
            format!("Obiekty: {}", counts_description(counts)),
            format!("Rozmiar: {}", format_bytes(counts.bytes)),
        ];
        let accepted = if matches!(mode, ExtractMode::OtherPanel) {
            let sources: Vec<_> = jobs.iter().flat_map(|job| {
                if job.items.is_empty() { std::slice::from_ref(&job.archive_path) } else { job.items.as_slice() }
            }).cloned().collect();
            show_transfer_prompt(
                self.hwnd,
                &format!("Wypakuj {} do {destination_label}", confirmation_items(&sources)),
                lines,
                Some(&self.nvda),
            )
        } else {
            show_operation_prompt(self.hwnd, "Wypakowywanie", lines, Some(&self.nvda))
        };
        if !accepted {
            self.notify("anulowano");
            return;
        }
        let initial_lines = build_progress_lines(
            "wypakowywanie",
            "Przygotowanie operacji.",
            None,
            destinations.first().map(PathBuf::as_path),
            ItemCounts::default(),
            counts,
            Duration::default(),
        );
        let (tally_sender, tally_receiver) = mpsc::channel();
        let outcome = match run_progress_dialog(
            self.hwnd,
            "Wypakowywanie",
            initial_lines,
            Some(&self.nvda),
            ProgressDialogOptions::archive_task(),
            move |progress_hwnd, sender, cancel_flag, conflict_receiver| {
                let mut progress = ProgressReporter::new(
                    sender,
                    progress_hwnd,
                    cancel_flag,
                    "wypakowywanie",
                    counts,
                    conflict_receiver,
                );
                let mut processed = ItemCounts::default();
                let mut tally = transfer_io::ExtractionTally::default();
                let result = job_summaries.into_iter().try_for_each(|(job, summary)| {
                    if progress.is_canceled() {
                        return Err(io::Error::new(
                            io::ErrorKind::Interrupted,
                            "Anulowano wypakowywanie",
                        ));
                    }
                    progress.set_processed(
                        processed,
                        "Trwa wypakowywanie archiwum.",
                        Some(&job.archive_path),
                        Some(&job.destination),
                    );
                    extract_archive_items_to_dir_progress(
                        &job,
                        processed,
                        summary,
                        &mut progress,
                        &mut tally,
                    )?;
                    processed.add(summary);
                    progress.set_processed(
                        processed,
                        "Archiwum wypakowane.",
                        Some(&job.archive_path),
                        Some(&job.destination),
                    );
                    Ok(())
                });
                let _ = tally_sender.send(tally);
                let (message, outcome) = match result {
                    Ok(()) => (
                        archive_extraction_summary("Wypakowywanie ukończone.", tally),
                        WorkerOutcome::Success,
                    ),
                    Err(error) if is_canceled_io_error(&error) => (
                        archive_extraction_summary("Wypakowywanie anulowane.", tally),
                        WorkerOutcome::Canceled,
                    ),
                    Err(error) => {
                        let message = archive_extraction_summary(
                            &format!("Wypakowywanie zakończyło się błędem. {error}."),
                            tally,
                        );
                        (message.clone(), WorkerOutcome::Error(message))
                    }
                };
                let speech = if matches!(outcome, WorkerOutcome::Error(_)) {
                    message.trim_end_matches('.').to_owned()
                } else {
                    String::new()
                };
                progress.finish(&message, speech, outcome);
            },
        ) {
            Ok(outcome) => outcome,
            Err(error) => {
                self.report_error(error);
                return;
            }
        };
        let tally = tally_receiver.try_recv().unwrap_or_default();
        if tally.saved > 0 {
            for index in 0..self.panels.len() {
                if self.panels[index].current_dir().is_some_and(|folder| destinations.iter().any(|path| path == folder)) {
                    let _ = self.refresh_panel_after_mutation(index, None);
                }
            }
        }
        match outcome {
            WorkerOutcome::Success => self.notify_result(archive_extraction_summary(
                "Wypakowywanie ukończone.",
                tally,
            )),
            WorkerOutcome::Canceled => self.notify_result(archive_extraction_summary(
                "Wypakowywanie anulowane.",
                tally,
            )),
            WorkerOutcome::Error(message) => self.set_status(message),
        }
    }

    fn archive_extract_destination(
        &self,
        panel_index: usize,
        mode: ExtractMode,
    ) -> Result<PathBuf, String> {
        match mode {
            ExtractMode::OtherPanel => self.panels[1 - panel_index]
                .current_dir_owned()
                .ok_or_else(|| "drugi panel musi wskazywać lokalny katalog".to_string()),
            ExtractMode::Here | ExtractMode::NamedFolder => {
                match &self.panels[panel_index].location {
                    PanelLocation::Filesystem(path) => Ok(path.clone()),
                    PanelLocation::Archive(archive) => archive
                        .archive_path
                        .parent()
                        .map(Path::to_path_buf)
                        .ok_or_else(|| "nie można ustalić katalogu archiwum".to_string()),
                    _ => Err("wypakowywanie działa dla lokalnych archiwów".to_string()),
                }
            }
        }
    }

    // Search results come from many folders, so the panel has no common one.
    fn unpacks_beside_found_archives(&self, panel_index: usize, mode: ExtractMode) -> bool {
        self.panels[panel_index].is_search_active() && !matches!(mode, ExtractMode::OtherPanel)
    }

    fn has_archive_to_extract(&self, panel_index: usize) -> bool {
        match &self.panels[panel_index].location {
            PanelLocation::Archive(_) => self.has_targets(panel_index),
            PanelLocation::Filesystem(_) => self.target_paths(panel_index)
                .is_ok_and(|mut paths| paths.any(|path| is_archive_file_path(path))),
            _ => false,
        }
    }

    fn archive_extract_jobs(
        &self,
        panel_index: usize,
        mode: ExtractMode,
        base_destination: &Path,
    ) -> Result<Vec<ArchiveExtractJob>, String> {
        match &self.panels[panel_index].location {
            PanelLocation::Archive(archive) => {
                let targets = self.current_targets(panel_index)?;
                let destination = if matches!(mode, ExtractMode::NamedFolder) {
                    base_destination.join(archive_output_folder_name(&archive.archive_path))
                } else {
                    base_destination.to_path_buf()
                };
                Ok(vec![ArchiveExtractJob {
                    archive_path: archive.archive_path.clone(),
                    items: targets,
                    destination,
                }])
            }
            PanelLocation::Filesystem(_) => {
                let targets = self.current_targets(panel_index)?;
                let mut jobs = Vec::new();
                for target in targets {
                    if !is_archive_file_path(&target) {
                        continue;
                    }
                    let base = if self.unpacks_beside_found_archives(panel_index, mode) {
                        target.parent().unwrap_or(base_destination)
                    } else {
                        base_destination
                    };
                    let destination = if matches!(mode, ExtractMode::NamedFolder) {
                        base.join(archive_output_folder_name(&target))
                    } else {
                        base.to_path_buf()
                    };
                    jobs.push(ArchiveExtractJob {
                        archive_path: target,
                        items: Vec::new(),
                        destination,
                    });
                }
                Ok(jobs)
            }
            _ => Err("wypakowywanie działa dla lokalnych archiwów".to_string()),
        }
    }

    unsafe fn create_archive_from_selection(&mut self, panel_index: usize) {
        if !matches!(
            self.panels[panel_index].location,
            PanelLocation::Filesystem(_)
        ) {
            self.notify("tworzenie archiwum działa dla lokalnych elementów");
            return;
        }
        let targets = match self.current_targets(panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        let Some(base_dir) = self.panels[panel_index].current_dir_owned() else {
            self.notify("panel musi wskazywać lokalny katalog");
            return;
        };
        let default_name = default_archive_name(&targets);
        let single_file_source = matches!(targets.as_slice(), [path] if path.is_file());
        let Some(options) = show_archive_create_dialog(
            self.hwnd,
            &base_dir,
            &default_name,
            single_file_source,
            Some(&self.nvda),
        ) else {
            self.notify("anulowano");
            return;
        };
        let output_path = archive_output_path(&base_dir, &options);
        let Some(source_counts) = self.count_local_items("Sprawdzanie pozycji do archiwum", &targets) else {
            return;
        };
        let progress_total = archive_create_progress_total(source_counts, options.format);
        let accepted = show_operation_prompt(
            self.hwnd,
            "Tworzenie archiwum",
            vec![
                format!("Elementy: {}", summarize_targets(&targets)),
                format!("Plik: {}", output_path.display()),
                format!("Typ: {}", options.format.label()),
                format!("Obiekty: {}", counts_description(source_counts)),
                format!("Rozmiar: {}", format_bytes(source_counts.bytes)),
            ],
            Some(&self.nvda),
        );
        if !accepted {
            self.notify("anulowano");
            return;
        }
        let worker_targets = targets.clone();
        let worker_options = options.clone();
        let worker_output = output_path.clone();
        let initial_lines = build_progress_lines(
            "tworzenie archiwum",
            "Przygotowanie operacji.",
            None,
            Some(&output_path),
            ItemCounts::default(),
            progress_total,
            Duration::default(),
        );
        let outcome = match run_progress_dialog(
            self.hwnd,
            "Tworzenie archiwum",
            initial_lines,
            Some(&self.nvda),
            ProgressDialogOptions::archive_task(),
            move |progress_hwnd, sender, cancel_flag, conflict_receiver| {
                let mut progress = ProgressReporter::new(
                    sender,
                    progress_hwnd,
                    cancel_flag,
                    "tworzenie archiwum",
                    progress_total,
                    conflict_receiver,
                );
                if progress.is_canceled() {
                    progress.finish(
                        "Tworzenie archiwum anulowane.",
                        String::new(),
                        WorkerOutcome::Canceled,
                    );
                    return;
                }
                match create_archive_with_7z_progress(
                    &worker_output,
                    &worker_targets,
                    &worker_options,
                    source_counts,
                    &mut progress,
                ) {
                    Ok(()) => {
                        progress.set_processed(
                            progress_total,
                            "Tworzenie archiwum ukończone.",
                            None,
                            Some(&worker_output),
                        );
                        progress.finish(
                            "Tworzenie archiwum ukończone.",
                            String::new(),
                            WorkerOutcome::Success,
                        );
                    }
                    Err(error) if is_canceled_io_error(&error) => {
                        progress.finish(
                            "Tworzenie archiwum anulowane.",
                            String::new(),
                            WorkerOutcome::Canceled,
                        );
                    }
                    Err(error) => {
                        progress.finish(
                            &format!("Błąd: {error}"),
                            format!("tworzenie archiwum zakończone błędem: {error}"),
                            WorkerOutcome::Error(error.to_string()),
                        );
                    }
                }
            },
        ) {
            Ok(outcome) => outcome,
            Err(error) => {
                self.report_error(error);
                return;
            }
        };
        match outcome {
            WorkerOutcome::Success => {
                if let Some(directory) = output_path.parent() {
                    for index in 0..self.panels.len() {
                        if self.panels[index].current_dir().is_some_and(|shown| transfer_destinations::same_path(shown, directory)) {
                            let _ = self.refresh_panel_after_mutation(index, Some(output_path.clone()));
                        }
                    }
                }
                self.notify_result("tworzenie archiwum ukończone");
            }
            WorkerOutcome::Canceled => self.notify("anulowano"),
            WorkerOutcome::Error(message) => self.set_status(message),
        }
    }

    fn has_split_archive_parts(&self, panel_index: usize) -> bool {
        let panel = &self.panels[panel_index];
        panel.current_dir().is_some()
            && self.target_paths(panel_index).is_ok_and(are_split_archive_parts)
            && !panel.visible_entries().any(|entry| entry.kind != EntryKind::File
                && entry.path.as_ref().is_some_and(|path| panel.marked.contains(path)))
    }

    unsafe fn join_split_archive_from_selection(&mut self, panel_index: usize) {
        if !matches!(
            self.panels[panel_index].location,
            PanelLocation::Filesystem(_)
        ) {
            self.notify("łączenie części działa dla lokalnych plików");
            return;
        }
        let mut targets = match self.current_targets(panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        if !self.has_split_archive_parts(panel_index) {
            self.notify("Zaznacz co najmniej dwie części jednego archiwum, na przykład .001 i .002");
            return;
        }
        targets.sort_by_key(|path| split_part_number(path));
        let Some(base_dir) = targets[0].parent().map(Path::to_path_buf) else {
            self.notify("panel musi wskazywać lokalny katalog");
            return;
        };
        let mut initial_name = joined_archive_default_name(&targets[0]);
        let output = loop {
            let Some(name) = show_input_dialog_with_labels(
                self.hwnd,
                InputDialogLabels {
                    title: JOIN_SPLIT_ARCHIVE_LABEL,
                    field: "Nazwa pliku wynikowego:",
                    instructions: Some("Wpisz wolną nazwę dla połączonego archiwum."),
                    accept: "&Połącz",
                    cancel: "&Anuluj",
                },
                &initial_name,
                Some(&self.nvda),
            ) else {
                self.notify("anulowano");
                return;
            };
            let output = base_dir.join(name.trim());
            match transfer_io::path_exists(&output) {
                Ok(false) => break output,
                Ok(true) => show_info_prompt(
                    self.hwnd,
                    "Zajęta nazwa archiwum",
                    vec![
                        "Plik wynikowy już istnieje. Wybierz inną nazwę.".to_string(),
                        output.display().to_string(),
                    ],
                    Some(&self.nvda),
                ),
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            }
            initial_name = name;
        };
        let worker_output = output.clone();
        let outcome = run_simple_worker_dialog(
            self.hwnd,
            "Łączenie archiwum",
            vec![
                "Operacja: łączenie części".to_string(),
                format!("Plik wynikowy: {}", output.display()),
            ],
            Some(&self.nvda),
            move |cancel| join_split_files(&targets, &worker_output, cancel),
            None,
        );
        match outcome {
            Ok(WorkerOutcome::Success) => {
                let _ = self.refresh_and_keep(panel_index, Some(&output));
                self.notify_result("łączenie archiwum ukończone");
            }
            Ok(WorkerOutcome::Canceled) => self.notify("anulowano"),
            Ok(WorkerOutcome::Error(message)) => self.set_status(message),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn choose_checksum_output(
        &self,
        mut output: PathBuf,
        targets: &[PathBuf],
    ) -> io::Result<Option<(PathBuf, Option<transfer_io::LocalPathState>)>> {
        while transfer_io::path_exists(&output)? {
            let existing = transfer_io::LocalPathState::regular_file(&output)?;
            let allow_replace = existing.is_some()
                && matches!(checksum_output_in_sources(&output, targets), Ok(false));
            let mut lines = vec!["Plik sum kontrolnych już istnieje.".to_string(), output.display().to_string()];
            let mut buttons = vec![DialogButton {
                id: ID_DIALOG_KEEP_BOTH,
                label: "Zapisz pod &inną nazwą",
                is_default: false,
            }];
            if allow_replace {
                buttons.push(DialogButton {
                    id: ID_DIALOG_REPLACE,
                    label: "&Zastąp",
                    is_default: false,
                });
            } else {
                lines.push("Wybierz inną nazwę, aby zachować istniejącą pozycję lub dane wejściowe.".to_string());
            }
            buttons.push(DialogButton {
                id: ID_DIALOG_CANCEL,
                label: "&Anuluj",
                is_default: true,
            });
            match show_choice_prompt(
                self.hwnd,
                "Zajęta nazwa pliku sum kontrolnych",
                lines,
                buttons,
                Some(&self.nvda),
            ) {
                ID_DIALOG_REPLACE => return Ok(Some((output, existing))),
                ID_DIALOG_KEEP_BOTH => {}
                _ => return Ok(None),
            }

            let mut name = format!("{} (2).sha256", output.file_stem().unwrap_or_default().to_string_lossy());
            loop {
                let Some(input) = show_input_dialog_with_labels(
                    self.hwnd,
                    InputDialogLabels {
                        title: CHECKSUM_CREATE_LABEL,
                        field: "Nazwa pliku sum kontrolnych:",
                        instructions: Some("Wpisz nazwę pliku w tym samym folderze. Rozszerzenie SHA-256 zostanie dodane w razie potrzeby."),
                        accept: "&Zapisz",
                        cancel: "&Anuluj",
                    },
                    &name,
                    Some(&self.nvda),
                ) else {
                    return Ok(None);
                };
                name = input;
                match file_apps::validate_filename(&name) {
                    Ok(()) => {
                        output.set_file_name(&name);
                        if !is_sha256_checksum_path(&output) {
                            output.set_file_name(format!("{name}.sha256"));
                        }
                        break;
                    }
                    Err(reason) => show_info_prompt(
                        self.hwnd,
                        "Sprawdź nazwę pliku sum kontrolnych",
                        vec![reason.to_string()],
                        Some(&self.nvda),
                    ),
                }
            }
        }
        Ok(Some((output, None)))
    }

    unsafe fn create_checksum_for_selection(&mut self, panel_index: usize) {
        if !matches!(
            self.panels[panel_index].location,
            PanelLocation::Filesystem(_)
        ) {
            self.notify("sumy kontrolne działają dla lokalnych plików");
            return;
        }
        let targets = match self.current_targets(panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        let Some(base_dir) = self.panels[panel_index].current_dir_owned() else {
            self.notify("panel musi wskazywać lokalny katalog");
            return;
        };
        let default_output = checksum_output_path(&base_dir, &targets);
        let (output, replace) = match self.choose_checksum_output(default_output, &targets) {
            Ok(Some(choice)) => choice,
            Ok(None) => {
                self.notify("anulowano");
                return;
            }
            Err(error) => {
                self.report_error(error);
                return;
            }
        };
        let worker_output = output.clone();
        let outcome = run_simple_worker_dialog(
            self.hwnd,
            "Tworzenie sum kontrolnych",
            vec![
                "Operacja: SHA-256".to_string(),
                format!("Plik: {}", output.display()),
            ],
            Some(&self.nvda),
            move |cancel| create_sha256_file(&targets, &worker_output, replace, cancel),
            None,
        );
        match outcome {
            Ok(WorkerOutcome::Success) => {
                let _ = self.refresh_and_keep(panel_index, Some(&output));
                self.notify_result("Suma kontrolna została utworzona");
            }
            Ok(WorkerOutcome::Canceled) => self.notify("anulowano"),
            Ok(WorkerOutcome::Error(message)) => self.set_status(message),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn verify_checksum_for_selection(&mut self, panel_index: usize) {
        if !matches!(
            self.panels[panel_index].location,
            PanelLocation::Filesystem(_)
        ) {
            self.notify("sprawdzanie sum działa dla lokalnych plików");
            return;
        }
        let checksum_file = match self.current_single_target(panel_index) {
            Ok(path) => path,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        let checksum_file = match resolve_checksum_file_for_target(&checksum_file) {
            Ok(path) => path,
            Err(error) => {
                self.report_error(error);
                return;
            }
        };
        let worker_file = checksum_file.clone();
        let verify_report = Arc::new(Mutex::new(None::<ChecksumVerifyReport>));
        let worker_report = verify_report.clone();
        let outcome = run_simple_worker_dialog(
            self.hwnd,
            "Sprawdzanie sum kontrolnych",
            vec![
                "Operacja: sprawdzanie SHA-256".to_string(),
                format!("Plik: {}", checksum_file.display()),
            ],
            Some(&self.nvda),
            move |cancel| {
                let report = verify_sha256_file(&worker_file, cancel)?;
                if let Ok(mut slot) = worker_report.lock() {
                    *slot = Some(report);
                }
                Ok(())
            },
            None,
        );
        match outcome {
            Ok(WorkerOutcome::Success) => {
                let message = verify_report
                    .lock()
                    .ok()
                    .and_then(|slot| slot.clone())
                    .map(|report| report.success_message())
                    .unwrap_or_else(|| "Suma kontrolna jest poprawna".to_string());
                self.notify_non_interrupting(message);
            }
            Ok(WorkerOutcome::Canceled) => self.notify("anulowano"),
            Ok(WorkerOutcome::Error(message)) => self.set_status(message),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn show_properties_for_selected(&mut self, panel_index: usize) {
        if self.remote_location_for_panel(panel_index).is_some() {
            self.notify("właściwości są dostępne tylko dla lokalnych elementów");
            return;
        }
        match self.properties_target(panel_index) {
            Ok(path) => match open_properties_sheet(self.hwnd, &path, None) {
                Ok(()) => self.notify(format!("właściwości {}", display_name(&path))),
                Err(error) => self.report_error(error),
            },
            Err(message) => self.notify(message),
        }
    }

    unsafe fn show_permissions_for_selected(&mut self, panel_index: usize) {
        if let Some(remote) = self.remote_location_for_panel(panel_index) {
            if remote.resource.protocol == NetworkProtocol::Sftp {
                self.show_sftp_permissions_for_selected(panel_index, remote);
            } else {
                self.notify("zmiana uprawnień jest dostępna dla lokalnych elementów i SFTP");
            }
            return;
        }
        match self.current_single_target(panel_index) {
            Ok(path) => match open_properties_sheet(self.hwnd, &path, Some("Security")) {
                Ok(()) => self.notify(format!("uprawnienia {}", display_name(&path))),
                Err(error) => self.report_error(error),
            },
            Err(message) => self.notify(message),
        }
    }

    unsafe fn show_sftp_permissions_for_selected(
        &mut self,
        panel_index: usize,
        remote: RemoteLocation,
    ) {
        let targets = match self.current_targets(panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };

        let change = match show_sftp_permissions_dialog(
            self.hwnd,
            vec![
                "Ustaw tryb uprawnień cyframi albo polami wyboru.".to_string(),
                "Pola wyboru ustawiają komplet praw. Niezaznaczone prawa zostaną odebrane.".to_string(),
                "Program nie zna bieżących praw. Pusty tryb zostawia je bez zmian.".to_string(),
                "Właściciel i grupa są opcjonalne.".to_string(),
                format!("Elementy: {}", summarize_targets(&targets)),
            ],
        ) {
            Some(change) => change,
            None => {
                self.notify("anulowano");
                return;
            }
        };

        let mut active_remote = remote;
        loop {
            let worker_remote = active_remote.clone();
            let worker_targets = targets.clone();
            let worker_change = change.clone();
            let total = ItemCounts {
                files: worker_targets.len(),
                directories: 0,
                bytes: 0,
            };
            let initial_lines = build_progress_lines(
                "uprawnienia",
                "Przygotowanie zmiany uprawnień.",
                None,
                None,
                ItemCounts::default(),
                total,
                Duration::default(),
            );
            let outcome = match run_progress_dialog(
                self.hwnd,
                "Zmiana uprawnień SFTP",
                initial_lines,
                Some(&self.nvda),
                ProgressDialogOptions {
                    auto_close_on_success: true,
                    auto_close_on_retryable_error: true,
                    ..ProgressDialogOptions::default()
                },
                move |progress_hwnd, sender, cancel_flag, conflict_receiver| {
                    let mut progress = ProgressReporter::new(
                        sender,
                        progress_hwnd,
                        cancel_flag,
                        "uprawnienia",
                        total,
                        conflict_receiver,
                    );
                    for target in &worker_targets {
                        if progress.is_canceled() {
                            progress.finish(
                                "Zmiana uprawnień anulowana.",
                                "zmiana uprawnień anulowana".to_string(),
                                WorkerOutcome::Canceled,
                            );
                            return;
                        }
                        progress.update("Zmieniam uprawnienia.", Some(target), None);
                        match apply_sftp_permissions_to_target(
                            &worker_remote,
                            target,
                            &worker_change,
                        ) {
                            Ok(()) => progress.add_counts(
                                ItemCounts {
                                    files: 1,
                                    directories: 0,
                                    bytes: 0,
                                },
                                "Zmieniono uprawnienia.",
                                Some(target),
                                None,
                            ),
                            Err(error) => {
                                progress.finish(
                                    &format!("Błąd: {error}"),
                                    format!("zmiana uprawnień zakończona błędem: {error}"),
                                    WorkerOutcome::Error(error.to_string()),
                                );
                                return;
                            }
                        }
                    }
                    progress.finish(
                        "Zmiana uprawnień ukończona.",
                        "zmiana uprawnień ukończona".to_string(),
                        WorkerOutcome::Success,
                    );
                },
            ) {
                Ok(outcome) => outcome,
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            };

            match outcome {
                WorkerOutcome::Success => {
                    if let Err(error) = self.refresh_and_keep(panel_index, None) {
                        self.report_error(error);
                    } else {
                        self.notify_non_interrupting("zmiana uprawnień ukończona".to_string());
                    }
                    return;
                }
                WorkerOutcome::Canceled => {
                    self.notify("anulowano");
                    return;
                }
                WorkerOutcome::Error(message) => {
                    if let Some(candidate) = self.next_sftp_retry_remote(&active_remote, &message) {
                        active_remote = candidate;
                        continue;
                    }
                    self.report_error(message);
                    return;
                }
            }
        }
    }

    unsafe fn show_shell_context_for_selected(&mut self, panel_index: usize, mut mode: ShellMenuMode) {
        if let Some(targets) = self.system_context_targets(panel_index) {
            loop {
                match show_shell_context_menu(self.hwnd, self.panels[panel_index].list_hwnd, &targets, mode) {
                    Ok(ShellMenuSelection::NoLinks(provider)) => {
                        self.notify_non_interrupting("Otwieram pełne polecenia dostawcy dostępne w klasycznym menu Windows.");
                        mode = ShellMenuMode::Provider(provider);
                        continue;
                    }
                    Ok(ShellMenuSelection::ProviderMenu(provider)) => {
                        mode = ShellMenuMode::Provider(provider);
                        continue;
                    }
                    Ok(ShellMenuSelection::Rename) => {
                        if let [target] = targets.as_slice() {
                            self.rename_local_path(panel_index, target, &display_name(target));
                        } else {
                            self.notify("Wskaż jeden plik lub folder do zmiany nazwy");
                        }
                    }
                    Ok(ShellMenuSelection::Invoked) if matches!(mode, ShellMenuMode::Links(_)) => {
                        if GetForegroundWindow() == self.hwnd {
                            self.focus_panel(panel_index, false);
                        }
                        return;
                    }
                    Ok(ShellMenuSelection::Invoked) => {
                        let _ = self.refresh_all();
                    }
                    Ok(ShellMenuSelection::Canceled) => {}
                    Err(error) => {
                        self.report_error(error);
                        return;
                    }
                }
                self.focus_panel(panel_index, false);
                return;
            }
        }
    }

    unsafe fn rename_selected(&mut self, panel_index: usize) {
        if let PanelLocation::Archive(archive) = self.panels[panel_index].location.clone() {
            self.rename_in_archive(panel_index, archive);
            return;
        }
        if let Some(remote) = self.remote_location_for_panel(panel_index) {
            self.rename_selected_remote(panel_index, &remote);
            return;
        }
        let Some(entry) = self.panels[panel_index].selected_entry().cloned() else {
            self.notify("brak elementów");
            return;
        };
        if !entry.is_operable() {
            self.notify("zmiana nazwy wymaga pliku lub katalogu");
            return;
        }
        let Some(target) = entry.path else {
            return;
        };
        self.rename_local_path(panel_index, &target, &entry.name);
    }

    unsafe fn rename_local_path(&mut self, panel_index: usize, target: &Path, name: &str) {
        let Some(destination) = self.rename_path_with_dialog(target, name, None) else { return; };
        let cleared = self.clear_filter_hiding_rename(panel_index, target, &destination);
        if self.follow_panel_rename(panel_index, target, &destination) {
            self.notify_named_item(format!("zmieniono nazwę na {}", display_name(&destination)), cleared);
        }
    }

    unsafe fn follow_panel_rename(&mut self, panel_index: usize, target: &Path, destination: &Path) -> bool {
        if self.panels[panel_index].marked.remove(target) {
            self.panels[panel_index].marked.insert(destination.to_path_buf());
        }
        if self.panels[panel_index].is_search_active() {
            for entry in &mut self.panels[panel_index].entries {
                if let Some(path) = entry.path.as_deref().and_then(|path| file_undo::relocated_path(path, target, destination)) {
                    entry.name = display_name(&path);
                    entry.path = Some(path);
                }
            }
        }
        if let Err(error) = self.refresh_known_items(panel_index, Some(destination.to_path_buf()), &[]) {
            self.report_error(error);
            return false;
        }
        self.keep_refreshed_panel(panel_index);
        true
    }

    unsafe fn rename_path_with_dialog(
        &mut self, target: &Path, name: &str, expected: Option<&transfer_io::LocalPathState>,
    ) -> Option<PathBuf> {
        let Some(new_name) = show_rename_dialog(self.hwnd, name, Some(&self.nvda)) else {
            self.notify("anulowano");
            return None;
        };
        let trimmed = new_name.trim();
        if trimmed.is_empty() {
            self.notify("nazwa nie może być pusta");
            return None;
        }
        if let Err(message) = file_apps::validate_filename(trimmed) {
            self.report_error(message);
            return None;
        }

        let Some(parent) = target.parent() else {
            self.notify("nie można zmienić nazwy");
            return None;
        };
        let destination = parent.join(trimmed);
        if target == destination {
            self.notify("Nazwa pozostała bez zmian");
            return None;
        }
        let verify = |app: &mut Self| {
            if expected.is_some_and(|expected| transfer_io::LocalPathState::read(target).as_ref().ok() != Some(expected)) {
                app.notify("Plik źródłowy został zmieniony lub zniknął. Odśwież wyniki i spróbuj ponownie.");
                return false;
            }
            true
        };
        if !verify(self) {
            return None;
        }
        let undo_origin = file_undo::Origin::capture(target, ItemCounts::default());
        let result = match transfer_io::rename_new(target, &destination) {
            Err(error) if is_permission_denied_error(&error) => {
                if !self.confirm_elevated_operation(
                    "zmiana nazwy",
                    vec![
                        format!("Element: {}", display_name(target)),
                        format!("Nowa nazwa: {}", display_name(&destination)),
                    ],
                ) {
                    self.notify("anulowano");
                    return None;
                }
                if !verify(self) {
                    return None;
                }
                run_elevated_local_operation(ElevatedLocalOperation::Rename {
                    source: target.to_path_buf(),
                    destination: destination.clone(),
                })
            }
            result => result,
        };
        match result {
            Ok(()) => {
                let entry = undo_origin.and_then(|origin| origin.renamed(&destination));
                let undoable = entry.is_some();
                self.file_undo.record(file_undo::Kind::Rename, entry.into_iter().map(file_undo::UndoStep::Relocate).collect(), 1);
                let mut changes = file_undo::Changes::default();
                changes.record_move(target, &destination);
                self.retarget_local_panels(&changes);
                self.update_local_file_references(&[(target.to_owned(), destination.clone())], undoable);
                Some(destination)
            }
            Err(error) => {
                if is_uac_canceled_error(&error) {
                    self.notify("anulowano");
                } else if error.kind() == io::ErrorKind::AlreadyExists {
                    self.report_error(NAME_TAKEN);
                } else {
                    self.report_error(error);
                }
                None
            }
        }
    }

    unsafe fn rename_selected_remote(&mut self, panel_index: usize, remote: &RemoteLocation) {
        let Some(entry) = self.panels[panel_index].selected_entry().cloned() else {
            self.notify("brak elementów");
            return;
        };
        if !entry.is_operable() {
            self.notify("zmiana nazwy wymaga pliku lub katalogu");
            return;
        }
        let Some(target) = entry.path else {
            self.notify("nie można zmienić nazwy");
            return;
        };

        let Some(new_name) = show_rename_dialog(self.hwnd, &entry.name, Some(&self.nvda)) else {
            self.notify("anulowano");
            return;
        };
        let trimmed = new_name.trim();
        if trimmed.is_empty() {
            self.notify("nazwa nie może być pusta");
            return;
        }
        if matches!(trimmed, "." | "..") || trimmed.contains(['/', '\\', '\0']) {
            self.notify("podaj nazwę pozycji bez ścieżki");
            return;
        }
        let Some(parent) = target.parent() else {
            self.notify("nie można zmienić nazwy");
            return;
        };
        let destination = parent.join(trimmed);
        if target == destination {
            self.notify("Nazwa pozostała bez zmian");
            return;
        }
        if remote.resource.protocol == NetworkProtocol::WebDav && entry.kind == EntryKind::File {
            self.rename_webdav_file(panel_index, &remote.resource, &target, &destination);
            return;
        }
        let mut remote = Some(remote.clone());
        let result = loop {
            let current = remote.clone().expect("remote location available");
            let (server, from, to) = (current.clone(), target.clone(), destination.clone());
            match run_server_worker(
                self.hwnd, "Zmiana nazwy na serwerze", vec![display_name(&target)], &self.nvda,
                move |cancel| remote_rename(&server, &from, &to, cancel),
            ) {
                Ok(()) => break Ok(()),
                Err(error) if is_sftp_retry_error(&error) => {
                    if let Some(candidate) =
                        self.next_sftp_retry_remote(&current, &error.to_string())
                    {
                        remote = Some(candidate);
                        continue;
                    }
                    break Err(error);
                }
                Err(error) => break Err(error),
            }
        };
        match result {
            Ok(()) => {
                self.file_undo.record(file_undo::Kind::Rename, Vec::new(), 1);
                if self.panels[panel_index].marked.remove(&target) {
                    self.panels[panel_index].marked.insert(destination.clone());
                }
                let cleared = self.clear_filter_hiding(panel_index, trimmed, entry.kind);
                if let Err(error) = self.refresh_and_keep(panel_index, Some(destination.as_path()))
                {
                    self.report_error(error);
                } else {
                    self.notify_named_item(format!("zmieniono nazwę na {}", trimmed), cleared);
                }
            }
            Err(error) if is_canceled_io_error(&error) => self.notify("anulowano"),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn rename_webdav_file(&mut self, panel_index: usize, server: &NetworkResource, source: &Path, destination: &Path) {
        let relocation = Arc::new(Mutex::new(None));
        let saved = relocation.clone();
        let (resource, from, to) = (server.clone(), source.to_path_buf(), destination.to_path_buf());
        let outcome = run_simple_worker_dialog(self.hwnd, "Zmiana nazwy na serwerze", vec![display_name(source)], Some(&self.nvda),
            move |canceled| {
                let session = HttpSession::new(resource.clone())?;
                let receipt = file_undo::WebDavRelocation::apply(&session, &resource, &from, &to, canceled)?;
                *saved.lock().unwrap_or_else(std::sync::PoisonError::into_inner) = receipt;
                Ok(())
            }, None);
        match outcome {
            Ok(WorkerOutcome::Success) => {
                let entry = relocation.lock().unwrap_or_else(std::sync::PoisonError::into_inner).take();
                self.file_undo.record(file_undo::Kind::Rename, entry.into_iter().collect(), 1);
                let cleared = self.clear_filter_hiding(panel_index, &display_name(destination), EntryKind::File);
                self.refresh_webdav_after_rename(server, source, destination);
                self.notify_named_item(format!("Zmieniono nazwę na {}", display_name(destination)), cleared);
            }
            Err(error) => self.report_error(error),
            _ => {}
        }
    }

    unsafe fn create_folder(&mut self, panel_index: usize) {
        if let Some(remote) = self.remote_location_for_panel(panel_index) {
            self.create_folder_remote(panel_index, &remote);
            return;
        }
        if let PanelLocation::Archive(archive) = &self.panels[panel_index].location {
            self.create_folder_in_archive(panel_index, archive.clone());
            return;
        }
        let Some(base_dir) = self.panels[panel_index].current_dir_owned() else {
            self.notify("nowy katalog można utworzyć tylko w widoku katalogu");
            return;
        };

        let Some(name) = show_input_dialog_with_labels(
            self.hwnd, NEW_FOLDER_DIALOG, "", Some(&self.nvda),
        ) else {
            self.notify("anulowano");
            return;
        };
        let trimmed = name.trim();
        if trimmed.is_empty() {
            self.notify("nazwa katalogu nie może być pusta");
            return;
        }

        let path = base_dir.join(trimmed);
        let creation = if file_apps::validate_filename(trimmed).is_ok() {
            file_creation::create(&path, file_creation::Item::Folder)
        } else {
            fs::create_dir(&path).map(|()| None)
        };
        let undo = match creation {
            Ok(undo) => undo,
            Err(error) if is_permission_denied_error(&error) => {
                if !self.confirm_elevated_operation(
                    "tworzenie katalogu",
                    vec![format!("Katalog: {}", display_name(&path))],
                ) {
                    self.notify("anulowano");
                    return;
                }
                match run_elevated_local_operation(ElevatedLocalOperation::CreateDir {
                    path: path.clone(),
                }) {
                    Ok(()) => None,
                    Err(error) if is_uac_canceled_error(&error) => return self.notify("anulowano"),
                    Err(error) => return self.report_error(error),
                }
            }
            Err(error) if error.kind() == io::ErrorKind::AlreadyExists => return self.report_error(NAME_TAKEN),
            Err(error) => return self.report_error(error),
        };
        self.file_undo.record(file_undo::Kind::CreateFolder, undo.into_iter().collect(), 1);
        let cleared = self.clear_filter_hiding(panel_index, &display_name(&path), EntryKind::Directory);
        if let Err(error) = self.refresh_and_keep(panel_index, Some(&path)) {
            self.report_error(error);
        } else {
            self.notify_named_item(format!("utworzono katalog {}", display_name(&path)), cleared);
        }
    }

    unsafe fn create_folder_remote(&mut self, panel_index: usize, remote: &RemoteLocation) {
        let Some(base_dir) = self.panels[panel_index].current_remote_dir_owned() else {
            self.notify("nowy katalog można utworzyć tylko w katalogu");
            return;
        };

        let Some(name) = show_input_dialog_with_labels(
            self.hwnd, NEW_FOLDER_DIALOG, "", Some(&self.nvda),
        ) else {
            self.notify("anulowano");
            return;
        };
        let trimmed = name.trim();
        if trimmed.is_empty() {
            self.notify("nazwa katalogu nie może być pusta");
            return;
        }

        let path = base_dir.join(trimmed);
        let mut remote = Some(remote.clone());
        let result = loop {
            let current = remote.clone().expect("remote location available");
            let (server, folder) = (current.clone(), path.clone());
            match run_server_worker(
                self.hwnd, "Tworzenie katalogu na serwerze", vec![display_name(&path)], &self.nvda,
                move |cancel| remote_create_dir(&server, &folder, cancel),
            ) {
                Ok(()) => break Ok(()),
                Err(error) if is_sftp_retry_error(&error) => {
                    if let Some(candidate) =
                        self.next_sftp_retry_remote(&current, &error.to_string())
                    {
                        remote = Some(candidate);
                        continue;
                    }
                    break Err(error);
                }
                Err(error) => break Err(error),
            }
        };
        match result {
            Ok(()) => {
                let cleared = self.clear_filter_hiding(panel_index, trimmed, EntryKind::Directory);
                if let Err(error) = self.refresh_and_keep(panel_index, Some(path.as_path())) {
                    self.report_error(error);
                } else {
                    self.notify_named_item(format!("utworzono katalog {}", trimmed), cleared);
                }
            }
            Err(error) if is_canceled_io_error(&error) => self.notify("anulowano"),
            Err(error) => self.report_error(error),
        }
    }

    fn recycle_selection_available(&self, panel_index: usize) -> bool {
        matches!(
            &self.panels[panel_index].location,
            PanelLocation::Filesystem(_)
        ) && self
            .target_paths(panel_index)
            .is_ok_and(|paths| recycle_bin::available_recently(paths))
    }

    unsafe fn refresh_after_deletion(
        &mut self,
        panel_index: usize,
        deleted: &HashSet<PathBuf>,
    ) -> io::Result<()> {
        let passive = 1 - panel_index;
        let same_folder = match (&self.panels[panel_index].location, &self.panels[passive].location) {
            (PanelLocation::Filesystem(left), PanelLocation::Filesystem(right)) =>
                left == right || deleted.iter().any(|path| self.panels[passive].includes_local_path(path)),
            (PanelLocation::Remote(left), PanelLocation::Remote(right)) => {
                left.path == right.path && left.resource.stable_key() == right.resource.stable_key()
            }
            _ => false,
        };
        for index in [panel_index, passive].into_iter().take(if same_folder { 2 } else { 1 }) {
            let panel = &mut self.panels[index];
            panel.marked.retain(|path| !deleted.contains(path));
            let preferred = panel.preferred_path_after_removal(deleted);
            self.refresh_known_items(index, preferred, &[])?;
        }
        self.focus_panel(panel_index, false);
        Ok(())
    }

    unsafe fn apply_permanent_deletion(&mut self, panel_index: usize, result: &PermanentDeletion) -> io::Result<()> {
        self.file_undo.record_permanent_deletion(result.changed, result.uncertain);
        if result.changed || result.uncertain || !result.removed.is_empty() {
            self.refresh_after_deletion(panel_index, &result.removed)?;
        }
        Ok(())
    }

    unsafe fn recycle_selection(&mut self, panel_index: usize) {
        let paths = match self.recursive_targets(panel_index) {
            Ok(paths) => paths,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        if self.view_options.confirm_recycle {
            let mut lines = vec![
                "Operacja: przenoszenie do Kosza Windows".to_string(),
                format!("Elementy: {}", self.operation_selection(panel_index, &paths)),
                format!("Liczba pozycji: {}", paths.len()),
            ];
            if self.media_preview.as_ref().is_some_and(|p| p.uses_recycle_target(&paths)) {
                lines.push("Po potwierdzeniu podgląd wybranego nagrania zostanie zamknięty.".to_owned());
            }
            if !show_operation_prompt(self.hwnd, "Przenieś do Kosza Windows", lines, Some(&self.nvda)) {
                self.notify("anulowano");
                return;
            }
        }
        if !recycle_bin::available(&paths) {
            self.notify("Kosz Windows jest niedostępny dla tego wyboru");
            return;
        }
        if let Some(preview) = &mut self.media_preview {
            preview.stop_for_recycle(&paths);
        }

        let mut totals = ItemCounts::default();
        let entries = paths
            .into_iter()
            .map(|path| {
                let directory = fs::symlink_metadata(&path).is_ok_and(|metadata| metadata.is_dir());
                let counts = ItemCounts {
                    files: usize::from(!directory),
                    directories: usize::from(directory),
                    bytes: 0,
                };
                totals.add(counts);
                (path, counts)
            })
            .collect::<Vec<_>>();
        let settled = Arc::new(Mutex::new(Vec::new()));
        let recycled = settled.clone();
        let outcome = run_progress_dialog(
            self.hwnd,
            "Przenoszenie do Kosza Windows",
            build_progress_lines(
                "przenoszenie do Kosza",
                "Przygotowanie operacji.",
                None,
                None,
                ItemCounts::default(),
                totals,
                Duration::ZERO,
            ),
            Some(&self.nvda),
            ProgressDialogOptions {
                auto_close_on_success: true,
                defer_open: !self.view_options.confirm_recycle,
                details_on_request: true,
                ..Default::default()
            },
            move |progress_hwnd, sender, cancel_flag, conflict_receiver| {
                let mut progress = ProgressReporter::new(
                    sender,
                    progress_hwnd,
                    cancel_flag,
                    "przenoszenie do Kosza",
                    totals,
                    conflict_receiver,
                );
                let result = (|| {
                    let recycle = recycle_bin::RecycleBin::open().map_err(|error| {
                        io::Error::other(format!("Nie udało się otworzyć Kosza Windows. {error}"))
                    })?;
                    for (path, counts) in entries {
                        if progress.is_canceled() {
                            return Ok(OperationResult::Canceled);
                        }
                        progress.update("Przenoszenie do Kosza Windows.", Some(&path), None);
                        let origin = file_undo::Origin::capture(&path, counts);
                        let recycled_path = match recycle.recycle_selected(&path, origin.as_ref(), &progress.cancel_flag) {
                            Ok(moved) => moved,
                            Err(error) if error.kind() == io::ErrorKind::Interrupted && progress.is_canceled() => {
                                return Ok(OperationResult::Canceled);
                            }
                            Err(error) => return Err(io::Error::other(format!(
                                "Nie udało się przenieść {} do Kosza Windows. {error}",
                                display_name(&path)
                            ))),
                        };
                        let undo = origin.and_then(|origin| origin.recycled(recycled_path?));
                        progress.add_counts(counts, "Pozycja w Koszu Windows.", Some(&path), None);
                        recycled
                            .lock()
                            .unwrap_or_else(std::sync::PoisonError::into_inner)
                            .push((path, undo));
                    }
                    Ok::<_, io::Error>(OperationResult::Done)
                })();
                match result {
                    Ok(OperationResult::Canceled | OperationResult::Skipped) => progress.finish(
                        "Przenoszenie do Kosza anulowane.",
                        // The caller also knows how much has been recycled.
                        String::new(),
                        WorkerOutcome::Canceled,
                    ),
                    Ok(OperationResult::Done) => progress.finish(
                        "Przeniesiono do Kosza Windows.",
                        String::new(),
                        WorkerOutcome::Success,
                    ),
                    Err(error) => {
                        let error = error.to_string();
                        let status = format!("Przenoszenie do Kosza przerwane. {error}");
                        let speech = if progress.processed.files > 0 || progress.processed.directories > 0 {
                            format!("Część pozycji przeniesiono do Kosza Windows. {error}")
                        } else {
                            error.clone()
                        };
                        progress.finish(&status, speech, WorkerOutcome::Error(error));
                    }
                }
            },
        );
        let completed = std::mem::take(&mut *settled.lock().unwrap_or_else(std::sync::PoisonError::into_inner));
        let completed_count = completed.len();
        if completed_count > 0 {
            let (deleted, undo): (HashSet<_>, Vec<_>) = completed.into_iter().unzip();
            self.file_undo.record(file_undo::Kind::Recycle, undo.into_iter().flatten().collect(), completed_count);
            if let Err(error) = self.refresh_after_deletion(panel_index, &deleted) {
                self.report_error(error);
            }
        }
        match outcome {
            Ok(WorkerOutcome::Success) if completed_count > 1 => {
                self.notify_result(format!("Przeniesiono do Kosza Windows. {}", pluralized_elements(completed_count)));
            }
            Ok(WorkerOutcome::Success) => self.notify_extra_result("Przeniesiono do Kosza Windows"),
            Ok(WorkerOutcome::Canceled) if completed_count > 0 => {
                self.notify_result("Anulowano. Część pozycji przeniesiono do Kosza Windows");
            }
            Ok(WorkerOutcome::Canceled) => self.notify("anulowano"),
            Ok(WorkerOutcome::Error(message)) if completed_count > 0 => {
                self.set_status(format!("Część pozycji przeniesiono do Kosza Windows. {message}"));
            }
            Ok(WorkerOutcome::Error(message)) => self.set_status(message),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn delete_selected(&mut self, panel_index: usize) {
        if let Some(remote) = self.remote_location_for_panel(panel_index) {
            self.delete_selected_remote(panel_index, &remote);
            return;
        }
        if let PanelLocation::Archive(archive) = self.panels[panel_index].location.clone() {
            self.delete_selected_archive(panel_index, archive);
            return;
        }
        let targets = match self.recursive_targets(panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };

        let selection = self.operation_selection(panel_index, &targets);
        let Some(counts) = self.count_local_items("Sprawdzanie pozycji do usunięcia", &targets) else {
            return;
        };

        let accepted = !self.view_options.confirm_permanent_delete || confirm_permanent_deletion(
            self.hwnd,
            "Usuń trwale",
            vec![
                format!("Elementy: {selection}"),
                format!("Obiekty: {}", counts_description(counts)),
                format!("Rozmiar: {}", format_bytes(counts.bytes)),
            ],
            Some(&self.nvda),
        );
        if !accepted {
            self.notify("anulowano");
            return;
        }

        let initial_lines = build_progress_lines(
            "usuwanie",
            "Przygotowanie operacji.",
            None,
            None,
            ItemCounts::default(),
            counts,
            Duration::default(),
        );
        let progress_targets = targets.clone();
        let deletion = Arc::new(Mutex::new(PermanentDeletion::default()));
        let completed = Arc::clone(&deletion);
        let outcome = run_progress_dialog(
            self.hwnd,
            "Postęp usuwania",
            initial_lines,
            Some(&self.nvda),
            ProgressDialogOptions { auto_close_on_success: true, ..Default::default() },
            move |progress_hwnd, sender, cancel_flag, conflict_receiver| {
                let mut progress = ProgressReporter::new(
                    sender,
                    progress_hwnd,
                    cancel_flag,
                    "trwałe usuwanie",
                    counts,
                    conflict_receiver,
                );
                let mut deleted = PermanentDeletion::default();
                let mut outcome = WorkerOutcome::Success;
                for target in &progress_targets {
                    match delete_local_path(target, &mut Some(&mut progress), &mut deleted) {
                        Ok(OperationResult::Done) => { deleted.removed.insert(target.clone()); }
                        Ok(OperationResult::Skipped) => {}
                        Ok(OperationResult::Canceled) => {
                            outcome = WorkerOutcome::Canceled;
                            break;
                        }
                        Err(error) => {
                            let problem = failed_items::describe(target, deleted.failed.as_deref(), &error);
                            if progress_targets.len() > 1 && transfer_io::cloud_move::is_busy(&error) {
                                progress.problems.push(problem.clone());
                                deleted.busy.push((target.clone(), problem));
                                continue;
                            }
                            deleted.access_refused = is_permission_denied_error(&error);
                            outcome = WorkerOutcome::Error(problem);
                            break;
                        }
                    }
                }
                let (status, speech) = match &outcome {
                    WorkerOutcome::Success if !progress.problems.is_empty() => {
                        outcome = WorkerOutcome::Error(failed_items::summary(&progress.problems));
                        ("Usuwanie ukończone częściowo.".to_owned(),
                            if deleted.changed { "Część pozycji usunięto trwale".to_owned() } else { String::new() })
                    }
                    WorkerOutcome::Success => ("Usuwanie ukończone.".to_owned(), String::new()),
                    WorkerOutcome::Canceled => ("Usuwanie anulowane.".to_owned(), String::new()),
                    WorkerOutcome::Error(error) if deleted.changed => {
                        let message = format!("Część pozycji usunięto trwale. {error}");
                        (message.clone(), message)
                    }
                    WorkerOutcome::Error(error) => (format!("Błąd: {error}"), error.clone()),
                };
                *completed.lock().unwrap_or_else(std::sync::PoisonError::into_inner) = deleted;
                progress.finish(&status, speech, outcome);
            },
        );
        let mut deleted = std::mem::take(&mut *deletion.lock().unwrap_or_else(std::sync::PoisonError::into_inner));

        let finished = match outcome {
            Ok(WorkerOutcome::Success) => Some(Ok(true)),
            Ok(WorkerOutcome::Canceled) => Some(Ok(false)),
            Ok(WorkerOutcome::Error(_)) if deleted.access_refused => {
                let pending = targets.iter().filter(|target| {
                    !deleted.removed.contains(*target) && deleted.busy.iter().all(|(busy, _)| busy != *target)
                }).cloned().collect();
                Some(self.retry_permanent_local_deletion(pending, &mut deleted))
            }
            Ok(WorkerOutcome::Error(message)) => {
                self.set_status(message);
                None
            }
            Err(error) => Some(Err(error)),
        };
        if let Err(error) = self.apply_permanent_deletion(panel_index, &deleted) {
            self.report_error(error);
            return;
        }
        match finished {
            Some(Ok(true)) if !deleted.busy.is_empty() => {
                let problems: Vec<_> = deleted.busy.iter().map(|(_, problem)| problem.clone()).collect();
                self.report_error(failed_items::summary(&problems));
            }
            Some(Ok(true)) => {
                if let Err(error) = targets.iter().try_for_each(|target| validate_path_removed(target)) {
                    self.report_error(error);
                } else if targets.len() > 1 && deleted.removed.len() == targets.len() {
                    self.notify_result(format!("Usunięto trwale. {}", pluralized_elements(deleted.removed.len())));
                } else {
                    self.notify_extra_result("Usunięto trwale");
                }
            }
            Some(Ok(false)) if deleted.changed => self.notify_result("Anulowano. Część pozycji usunięto trwale"),
            Some(Ok(false)) => self.notify("anulowano"),
            Some(Err(error)) => self.report_error(error),
            None => {}
        }
    }

    unsafe fn retry_permanent_local_deletion(
        &mut self,
        pending: Vec<PathBuf>,
        deleted: &mut PermanentDeletion,
    ) -> io::Result<bool> {
        if pending.is_empty() || !self.confirm_elevated_operation(
            "usuwanie",
            vec![format!("Pozostałe elementy: {}", summarize_targets(&pending))],
        ) {
            return Ok(false);
        }
        let outcome = run_elevated_local_request(ElevatedLocalOperation::DeleteTargets { targets: pending.clone() });
        match outcome {
            Ok(Some(mut response)) => {
                let completed = std::mem::take(&mut response.deletion);
                deleted.changed |= completed.changed;
                deleted.uncertain |= completed.uncertain;
                deleted.removed.extend(completed.removed);
                elevated_result(Some(response)).map(|()| true)
            }
            Ok(None) => {
                deleted.uncertain = true;
                deleted.removed.extend(pending.into_iter().filter(|path| matches!(transfer_io::path_exists(path), Ok(false))));
                elevated_result(None).map(|()| true)
            }
            Err(error) if is_uac_canceled_error(&error) => Ok(false),
            Err(error) => Err(error),
        }
    }

    unsafe fn delete_selected_remote(&mut self, panel_index: usize, remote: &RemoteLocation) {
        let targets = match self.current_targets(panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };

        let mut counts = ItemCounts::default();
        let mut items = Vec::with_capacity(targets.len());
        for target in &targets {
            let kind = self.panels[panel_index]
                .entries
                .iter()
                .find(|entry| entry.path.as_deref() == Some(target.as_path()))
                .map(|entry| entry.kind);
            match kind {
                Some(EntryKind::Directory) => counts.directories += 1,
                Some(EntryKind::File) => counts.files += 1,
                _ => {}
            }
            items.push((target.clone(), kind));
        }

        let accepted = !self.view_options.confirm_permanent_delete || confirm_permanent_deletion(
            self.hwnd,
            "Usuń trwale z serwera",
            vec![
                format!("Elementy: {}", summarize_targets(&targets)),
                format!("Obiekty: {}", counts_description(counts)),
            ],
            Some(&self.nvda),
        );
        if !accepted {
            self.notify("anulowano");
            return;
        }

        let mut sftp_fallback: Option<RemoteLocation> = None;
        let deletion = Arc::new(Mutex::new(PermanentDeletion::default()));
        let result = loop {
            let (server, fallback, items) = (remote.clone(), sftp_fallback.clone(), items.clone());
            let completed = Arc::clone(&deletion);
            match run_server_worker(
                self.hwnd,
                "Usuwanie z serwera",
                vec![format!("Elementy: {}", summarize_targets(&targets))],
                &self.nvda,
                move |cancel| remote_delete_targets_with_sftp_fallback(
                    &server,
                    fallback.as_ref(),
                    &items,
                    &mut completed.lock().unwrap_or_else(std::sync::PoisonError::into_inner),
                    cancel,
                ),
            ) {
                Ok(()) => break Ok(()),
                Err(error) if is_sftp_retry_error(&error) => {
                    let candidate = if let Some(fallback) = sftp_fallback.clone() {
                        self.next_sftp_retry_remote(&fallback, &error.to_string())
                    } else {
                        self.next_sftp_retry_remote(remote, &error.to_string())
                    };
                    if let Some(candidate) = candidate {
                        sftp_fallback = Some(candidate);
                        continue;
                    }
                    break Err(error);
                }
                Err(error) => break Err(error),
            }
        };
        let deleted = std::mem::take(&mut *deletion.lock().unwrap_or_else(std::sync::PoisonError::into_inner));
        if let Err(error) = self.apply_permanent_deletion(panel_index, &deleted) {
            self.report_error(error);
            return;
        }
        match result {
            Ok(()) => self.notify_extra_result("Usunięto z serwera"),
            Err(error) if is_canceled_io_error(&error) && deleted.changed => {
                self.notify_result("Anulowano. Część pozycji usunięto z serwera");
            }
            // A command stopped halfway does not say what it has removed.
            Err(error) if is_canceled_io_error(&error) && deleted.uncertain => {
                self.notify_result("Anulowano. Część pozycji mogła zostać usunięta z serwera");
            }
            Err(error) if is_canceled_io_error(&error) => self.notify("anulowano"),
            Err(error) if deleted.changed => self.report_error(format!("Część pozycji usunięto z serwera. {error}")),
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn copy_or_move_selected(&mut self, panel_index: usize, move_mode: bool) {
        if matches!(self.panels[panel_index].location, PanelLocation::Archive(_)) {
            if move_mode {
                self.move_selected_from_archive(panel_index);
            } else {
                self.extract_selected_archive_items(panel_index, ExtractMode::OtherPanel);
            }
            return;
        }
        if let PanelLocation::Archive(archive) = self.panels[1 - panel_index].location.clone()
            && matches!(
                self.panels[panel_index].location,
                PanelLocation::Filesystem(_)
            )
        {
            self.add_selected_to_archive(panel_index, 1 - panel_index, archive, move_mode);
            return;
        }
        let targets = match self.recursive_targets(panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        let passive_index = 1 - panel_index;
        self.transfer_targets(
            Some(panel_index),
            transfer_destinations::Destination::Panel(passive_index),
            self.remote_location_for_panel(panel_index),
            targets,
            move_mode,
            true,
        );
    }

    unsafe fn add_selected_to_archive(
        &mut self,
        source_panel_index: usize,
        archive_panel_index: usize,
        archive: ArchiveLocation,
        move_mode: bool,
    ) {
        let targets = match self.recursive_targets(source_panel_index) {
            Ok(targets) => targets,
            Err(message) => {
                self.notify(message);
                return;
            }
        };
        let Some(base_dir) = self.panels[source_panel_index].current_dir_owned() else {
            self.notify("źródłem musi być lokalny katalog");
            return;
        };
        let destination = format!(
            "{}{}",
            archive.archive_path.display(),
            archive_internal_display_path(&archive.inside_path),
        );
        let accepted = show_transfer_prompt(
            self.hwnd,
            &transfer_confirmation(move_mode, &targets, &destination),
            vec![
                format!("Elementy: {}", summarize_targets(&targets)),
                format!("Archiwum: {destination}"),
            ],
            Some(&self.nvda),
        );
        if !accepted {
            self.notify("anulowano");
            return;
        }
        let report = Arc::new(Mutex::new(archive_incoming::Outcome::default()));
        let worker_report = report.clone();
        let outcome = run_progress_dialog(
            self.hwnd,
            "Dodawanie do archiwum",
            vec![format!("Archiwum: {destination}")],
            Some(&self.nvda),
            ProgressDialogOptions::file_transfer(),
            move |window, sender, canceled, conflicts| {
                let mut progress = ProgressReporter::new(sender, window, canceled, "dodawanie do archiwum",
                    ItemCounts::default(), conflicts);
                match archive_incoming::add_to_existing(&archive, &targets, &base_dir, move_mode, &progress.cancel_flag) {
                    Ok(result) => {
                        *worker_report.lock().unwrap_or_else(std::sync::PoisonError::into_inner) = result;
                        progress.finish("Archiwum zapisano", String::new(), WorkerOutcome::Success);
                    }
                    Err(error) if is_canceled_io_error(&error) => {
                        progress.finish("Anulowano dodawanie do archiwum", String::new(), WorkerOutcome::Canceled);
                    }
                    Err(error) => {
                        let message = format!("Nie zapisano archiwum. {error}");
                        progress.finish(&message, message.clone(), WorkerOutcome::Error(message.clone()));
                    }
                }
            },
        );
        match outcome {
            Ok(WorkerOutcome::Success) => {
                let result = std::mem::take(&mut *report.lock().unwrap_or_else(std::sync::PoisonError::into_inner));
                if let Err(error) = self.refresh_panel_after_mutation(archive_panel_index, None) {
                    self.report_error(error);
                }
                if !result.moved.is_empty() {
                    let source = &mut self.panels[source_panel_index];
                    source.marked.retain(|path| !result.moved.contains(path));
                    let preferred = source.preferred_path_after_removal(&result.moved);
                    if let Err(error) = self.refresh_panel_after_mutation(source_panel_index, preferred) {
                        self.report_error(error);
                    }
                }
                let count = result.history.len();
                let kind = if count > 1 { file_undo::Kind::MoveIntoArchive } else { file_undo::Kind::CopyIntoArchive };
                self.file_undo.record(kind, result.history, count);
                if !result.kept.is_empty() {
                    let mut lines = vec!["Archiwum zapisano. Zachowano poniższe źródła.".to_string()];
                    lines.extend(result.kept);
                    show_info_prompt(self.hwnd, "Wynik przenoszenia do archiwum", lines, Some(&self.nvda));
                }
            }
            Ok(WorkerOutcome::Canceled) => self.notify("anulowano"),
            Ok(_) => {}
            Err(error) => self.report_error(error),
        }
    }

    fn terminal_command(&self, panel_index: usize) -> Option<Command> {
        let panel = &self.panels[panel_index];
        let entry = panel.selected_entry()?;
        if !matches!(entry.kind, EntryKind::Directory | EntryKind::Drive) {
            return None;
        }
        let path = entry.link_target.as_deref().or(entry.path.as_deref())?;
        let system = PathBuf::from(std::env::var_os("SystemRoot")?).join("System32");
        let mut command = match &panel.location {
            PanelLocation::Filesystem(_)
            | PanelLocation::FavoriteDirectories
            | PanelLocation::Drives => {
                let mut cmd = Command::new(system.join(r"WindowsPowerShell\v1.0\powershell.exe"));
                cmd.args(["-NoLogo", "-NoProfile", "-NoExit"])
                    .current_dir(path);
                cmd
            }
            PanelLocation::Remote(remote) if remote.resource.protocol == NetworkProtocol::Sftp => {
                let resource = &remote.resource;
                let (host, port) = parse_host_and_port(&resource.host, 22);
                let mut cmd = Command::new(system.join(r"OpenSSH\ssh.exe"));
                cmd.args(["-t", "-p", &port.to_string()]);
                if !resource.username.is_empty() {
                    cmd.arg("-l").arg(&resource.username);
                }
                if !resource.ssh_key.is_empty() {
                    cmd.arg("-i").arg(&resource.ssh_key);
                }
                cmd.arg("--").arg(host).arg(format!(
                    "cd {} && exec \"${{SHELL:-/bin/sh}}\" -i",
                    shell_quote_posix(&remote_shell_path(path))
                ));
                cmd
            }
            _ => return None,
        };
        command.creation_flags(windows_sys::Win32::System::Threading::CREATE_NEW_CONSOLE);
        Some(command)
    }

    unsafe fn handle_command(&mut self, wparam: WPARAM, lparam: LPARAM) {
        let code = hiword(wparam as u32);
        let id = loword(wparam as u32) as i32;

        if lparam != 0 {
            if id == IDC_FILTER_LEFT || id == IDC_FILTER_RIGHT {
                use windows_sys::Win32::UI::WindowsAndMessaging::{EN_CHANGE, EN_SETFOCUS};
                let panel_index = (id - IDC_FILTER_LEFT) as usize;
                if code == EN_CHANGE as u16 { self.update_panel_filter_text(panel_index); }
                if code == EN_SETFOCUS as u16 { self.begin_filter_session(panel_index); }
                return;
            }
            if id == IDC_LEFT_LIST || id == IDC_RIGHT_LIST {
                let panel_index = if id == IDC_LEFT_LIST { 0 } else { 1 };
                match code {
                    x if x == LBN_SETFOCUS as u16 => {
                        self.panels[panel_index].name_jump.reset();
                        self.activate_panel(panel_index, true);
                        self.update_media_preview_for_focus();
                    }
                    x if x == LBN_SELCHANGE as u16 => {
                        self.panels[panel_index].name_jump.reset();
                        self.sync_selection_from_control(panel_index);
                        self.activate_panel(panel_index, false);
                        self.announce_navigation_selection(panel_index);
                    }
                    x if x == LBN_DBLCLK as u16 => {
                        self.sync_selection_from_control(panel_index);
                        self.handle_panel_action(panel_index, PanelAction::Open);
                    }
                    _ => {}
                }
            }
            return;
        }

        if let Some(action) = panel_commands::action_for_menu_id(id as u16) {
            self.handle_panel_action(self.active_panel, action);
            return;
        }
        self.commit_name_jump(self.active_panel, false);
        if !self.menu_command_available(self.active_panel, id as u16) {
            self.notify("Polecenie nie jest dostępne w tym widoku");
            return;
        }
        if let Some((by, descending)) = SortBy::from_direction_menu_id(id as u16) {
            self.apply_panel_sort(PanelSort { by, descending, ..self.view_options.sort });
            return;
        }

        match id as u16 {
            IDM_ADMIN_APP => {
                if !admin_launch::elevated() {
                    let result = admin_launch::launch_app(self.hwnd, None);
                    self.report_launch(result);
                }
            }
            IDM_ADMIN_PROGRAM => {
                if let Some(path) = self.admin_program(self.active_panel) {
                    let result = admin_launch::run_program(self.hwnd, path);
                    self.report_launch(result);
                }
            }
            IDM_EXPORT_SETTINGS => self.export_settings(),
            IDM_IMPORT_SETTINGS => self.import_settings(),
            IDM_TERMINAL => {
                if let Some(mut cmd) = self.terminal_command(self.active_panel) {
                    if let Err(error) = cmd.spawn() {
                        self.report_error(format!("Nie udało się otworzyć terminala: {error}"));
                    }
                }
            }
            IDM_UNMARK_ALL => self.handle_panel_action(self.active_panel, PanelAction::UnmarkAll),
            IDM_INVERT_MARKS => {
                self.handle_panel_action(self.active_panel, PanelAction::InvertMarks)
            }
            IDM_MARK_EXTENSION => {
                self.handle_panel_action(self.active_panel, PanelAction::MarkByExtension)
            }
            IDM_MARK_NAME => self.handle_panel_action(self.active_panel, PanelAction::MarkByName),
            IDM_SAVE_SEARCH => self.save_panel_search(self.active_panel),
            IDM_SEARCH_DETAILS => self.show_search_details(self.active_panel),
            IDM_SAVED_SEARCHES => {
                self.show_saved_searches(self.active_panel);
            }
            IDM_WEBDAV_COPIES => self.show_webdav_copies(self.active_panel),
            IDM_ADD_TO_FAVORITES => self.add_panel_selection_to_favorites(self.active_panel),
            IDM_ADD_CURRENT_FOLDER => self.add_current_folder_to_favorites(self.active_panel),
            IDM_FAVORITE_OPEN_DIRECTLY => self.toggle_numbered_file_open(),
            IDM_DOWNLOAD_LINK => self.download_link(self.active_panel),
            IDM_DOWNLOAD_MEDIA => self.find_media(self.active_panel),
            IDM_ADD_NETWORK_CONNECTION => self.show_network_resource_dialog(None),
            IDM_DISCOVER_NETWORK_SERVERS => self.discover_network_servers(),
            IDM_EDIT_NETWORK_CONNECTION => self.edit_selected_network_resource(self.active_panel),
            IDM_REMOVE_NETWORK_CONNECTION => {
                self.remove_selected_network_resource(self.active_panel)
            }
            IDM_PERMISSIONS => self.show_permissions_for_selected(self.active_panel),
            IDM_EXTRACT_HERE => {
                self.extract_selected_archive_items(self.active_panel, ExtractMode::Here)
            }
            IDM_EXTRACT_TO_FOLDER => {
                self.extract_selected_archive_items(self.active_panel, ExtractMode::NamedFolder)
            }
            IDM_JOIN_SPLIT_ARCHIVE => self.join_split_archive_from_selection(self.active_panel),
            IDM_CHECKSUM_CREATE => self.create_checksum_for_selection(self.active_panel),
            IDM_CHECKSUM_VERIFY => self.verify_checksum_for_selection(self.active_panel),
            IDM_FOLDERS_FIRST => self.apply_panel_sort(PanelSort {
                folders_first: !self.view_options.sort.folders_first,
                ..self.view_options.sort
            }),
            IDM_VIEW_SIZE => {
                self.view_options.show_size = !self.view_options.show_size;
                self.save_settings_or_report();
                self.refresh_toggled_view("Pokaż rozmiar elementu", self.view_options.show_size);
            }
            IDM_VIEW_TYPE => {
                self.view_options.show_type = !self.view_options.show_type;
                self.save_settings_or_report();
                self.refresh_toggled_view("Pokaż typ elementu", self.view_options.show_type);
            }
            IDM_VIEW_CREATED => {
                self.view_options.show_created = !self.view_options.show_created;
                self.save_settings_or_report();
                self.refresh_toggled_view("Pokaż datę utworzenia", self.view_options.show_created);
            }
            IDM_VIEW_MODIFIED => {
                self.view_options.show_modified = !self.view_options.show_modified;
                self.save_settings_or_report();
                self.refresh_toggled_view("Pokaż datę modyfikacji", self.view_options.show_modified);
            }
            IDM_QUIT => {
                if confirm_exit(self.hwnd) {
                    DestroyWindow(self.hwnd);
                }
            }
            IDM_ABOUT => {
                show_info_prompt(
                    self.hwnd,
                    "O programie",
                    vec![
                        APP_DISPLAY_NAME.to_string(),
                        format!("Wersja {}", env!("CARGO_PKG_VERSION")),
                        "Lekki menadżer plików Win32 z obsługą NVDA napisany w rust.".to_string(),
                    ],
                    Some(&self.nvda),
                );
                self.notify("o programie");
            }
            _ => {}
        }
    }

    unsafe fn cleanup(&mut self) {
        for panel in &self.panels {
            panel.load_cancel.cancel();
        }
        if let Some(preview) = &mut self.media_preview {
            preview.shutdown();
        }
        self.media_preview = None;
        self.windows_share = None;
        let _ = self.save_settings();
        if !self.font.is_null() {
            DeleteObject(self.font as _);
            self.font = null_mut();
        }
        if !self.background_brush.is_null() {
            DeleteObject(self.background_brush as _);
            self.background_brush = null_mut();
        }
    }
}

fn main() {
    if std::env::args_os().nth(1).is_some_and(|s| s == "--stream-player") {
        if let Err(error) = stream_player::run() {
            unsafe { MessageBoxW(null_mut(), wide(&error.to_string()).as_ptr(), wide("Odtwarzacz strumieni").as_ptr(), MB_OK | MB_ICONERROR); }
        }
        return;
    }
    if let Some(code) = pdf_import::worker_entry() {
        std::process::exit(code);
    }
    if let Some(code) = maybe_handle_elevated_local_request() {
        std::process::exit(code);
    }
    if let Err(error) = run() {
        unsafe {
            MessageBoxW(
                null_mut(),
                wide(&error).as_ptr(),
                wide("Amiga FM").as_ptr(),
                MB_OK | MB_ICONERROR,
            );
        }
    }
}

fn run() -> Result<(), String> {
    unsafe {
        let app_id = wide("pl.turek.AmigaFM");
        let app_id_result = SetCurrentProcessExplicitAppUserModelID(app_id.as_ptr());
        if app_id_result < 0 {
            return Err(format!(
                "nie udało się ustawić identyfikatora aplikacji: 0x{app_id_result:08X}"
            ));
        }

        let mut common_controls = INITCOMMONCONTROLSEX {
            dwSize: std::mem::size_of::<INITCOMMONCONTROLSEX>() as u32,
            dwICC: ICC_STANDARD_CLASSES | windows_sys::Win32::UI::Controls::ICC_BAR_CLASSES,
        };
        InitCommonControlsEx(&mut common_controls);

        register_class(MAIN_CLASS, Some(main_window_proc))?;
        command_picker::register()?;
        document_window::register()?;
        document_conversion::register()?;
        media_window::register()?;
        preferences::register()?;
        register_class(INPUT_DIALOG_CLASS, Some(input_dialog_proc))?;
        register_class(SEARCH_DIALOG_CLASS, Some(search_dialog_proc))?;
        register_class(NETWORK_DIALOG_CLASS, Some(network_dialog_proc))?;
        register_class(DISCOVERY_DIALOG_CLASS, Some(discovery_dialog_proc))?;
        register_class(
            OPERATION_PROMPT_DIALOG_CLASS,
            Some(operation_prompt_dialog_proc),
        )?;
        register_class(PROGRESS_DIALOG_CLASS, Some(progress_dialog_proc))?;
        register_class(
            ARCHIVE_CREATE_DIALOG_CLASS,
            Some(archive_create_dialog_proc),
        )?;
        register_class(
            SFTP_PERMISSIONS_DIALOG_CLASS,
            Some(sftp_permissions_dialog_proc),
        )?;

        let app = Box::new(AppState::new().map_err(|error| error.to_string())?);
        let app_ptr = Box::into_raw(app);
        let instance = GetModuleHandleW(null());

        let hwnd = CreateWindowExW(
            0,
            wide(MAIN_CLASS).as_ptr(),
            wide(APP_DISPLAY_NAME).as_ptr(),
            WS_OVERLAPPEDWINDOW | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
            CW_USEDEFAULT,
            CW_USEDEFAULT,
            1100,
            700,
            null_mut(),
            null_mut(),
            instance,
            app_ptr as _,
        );

        if hwnd.is_null() {
            let _ = Box::from_raw(app_ptr);
            return Err(last_error_message("nie udało się utworzyć okna"));
        }

        SetWindowTextW(hwnd, wide(APP_DISPLAY_NAME).as_ptr());
        ShowWindow(hwnd, SW_MAXIMIZE);
        UpdateWindow(hwnd);
        if let Some(app) = app_state_mut(hwnd) {
            let args: Vec<_> = std::env::args_os().skip(1).collect();
            match args.as_slice() {
                [flag, folder] if flag == "--browse-folder" && Path::new(folder).is_absolute() =>
                    app.open_local_location(app.active_panel, folder.into(), None),
                [flag] if flag == "--partition-list" => app.show_partitions(app.active_panel),
                _ => (),
            }
        }
        if let Some(app) = app_state_mut(hwnd) {
            app.start_media_update(false);
        }
        temp_cleanup::start();
        if let Some(app) = app_state_mut(hwnd) && app.settings.check_updates_on_start {
            app.start_update_check(false);
        }

        let mut message: MSG = std::mem::zeroed();
        let mut pending_menu_key: Option<(u16, usize, PanelAction)> = None;
        let mut help_menu_key = None;
        let mut handled_alt = false;
        let mut zero_key = zero_key::ZeroKey::default();
        while GetMessageW(&mut message, null_mut(), 0, 0) > 0 {
            use windows_sys::Win32::UI::WindowsAndMessaging::{
                WM_KEYUP, WM_SYSKEYDOWN, WM_SYSKEYUP,
            };
            if zero_key.filter(hwnd, &mut message) {
                continue;
            }
            if message.wParam == WPARAM::from(VK_MENU) {
                if matches!(message.message, WM_SYSKEYDOWN | WM_KEYDOWN) {
                    handled_alt = false;
                } else if matches!(message.message, WM_SYSKEYUP | WM_KEYUP) && std::mem::take(&mut handled_alt) {
                    continue;
                }
            }
            let key = message.wParam as u16;
            if matches!(message.message, WM_KEYUP | WM_SYSKEYUP)
                && help_menu_key == Some(key)
            {
                help_menu_key = None;
                continue;
            }
            if matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN)
                && let Some(app) = app_state_mut(hwnd)
                && app.panels.iter().any(|panel| panel.list_hwnd == message.hwnd && GetFocus() == panel.list_hwnd)
                && app.handle_keyboard_help_key(message.wParam as u16, panel_key_modifiers(), message.lParam & (1 << 30) != 0)
            {
                if matches!(key, VK_F10 | VK_APPS) {
                    help_menu_key = Some(key);
                    pending_menu_key = None;
                }
                continue;
            }
            if matches!(message.message, WM_SYSKEYUP | WM_KEYUP)
                && let Some((pending_key, panel, action)) = pending_menu_key
                && key == pending_key
            {
                pending_menu_key = None;
                if let Some(app) = app_state_mut(hwnd)
                    && app.shortcut_panel(GetFocus()) == Some(panel)
                {
                    app.handle_panel_action(panel, action);
                }
                continue;
            }
            if pending_menu_key.is_some_and(|(pending_key, _, _)| key == pending_key)
                && matches!(message.message, WM_SYSKEYDOWN | WM_KEYDOWN)
            {
                continue;
            }
            if handle_panel_list_input(hwnd, &message) {
                continue;
            }
            let with_alt = matches!(message.message, WM_SYSKEYDOWN | WM_KEYDOWN) && panel_key_modifiers().alt;
            if handle_main_panel_shortcut(hwnd, &message, &mut pending_menu_key) {
                handled_alt |= with_alt;
                continue;
            }
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    Ok(())
}

unsafe fn handle_panel_list_input(main_hwnd: HWND, message: &MSG) -> bool {
    use windows_sys::Win32::UI::WindowsAndMessaging::{WM_LBUTTONDOWN, WM_RBUTTONDOWN};
    if !matches!(message.message, WM_CHAR | WM_LBUTTONDOWN | WM_RBUTTONDOWN) {
        return false;
    }
    let Some(app) = app_state_mut(main_hwnd) else { return false; };
    let Some(panel_index) = app.panels.iter().position(|panel| panel.list_hwnd == message.hwnd) else {
        return false;
    };
    if matches!(message.message, WM_LBUTTONDOWN | WM_RBUTTONDOWN) {
        app.panels[panel_index].name_jump.reset();
        return false;
    }
    let Some(ch) = char::from_u32(message.wParam as u32).filter(|ch| ch.is_alphanumeric()) else {
        return false;
    };
    if GetFocus() == message.hwnd && !app.keyboard_help {
        app.jump_by_name(panel_index, ch);
    }
    true
}

unsafe fn handle_main_panel_shortcut(
    main_hwnd: HWND,
    message: &MSG,
    pending_menu_key: &mut Option<(u16, usize, PanelAction)>,
) -> bool {
    use windows_sys::Win32::UI::{
        Input::KeyboardAndMouse::{VK_DOWN, VK_END, VK_HOME, VK_LEFT, VK_NEXT, VK_PRIOR, VK_RIGHT, VK_UP},
        WindowsAndMessaging::WM_SYSKEYDOWN,
    };
    if !matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN | WM_COPY_MSG | WM_CUT_MSG | WM_PASTE_MSG) {
        return false;
    }
    let Some(app) = app_state_mut(main_hwnd) else {
        return false;
    };
    let focused = GetFocus();
    if message.hwnd != main_hwnd && message.hwnd != focused {
        return false;
    }
    let modifiers = panel_key_modifiers();
    let key = message.wParam as u16;
    let binding = match message.message {
        WM_COPY_MSG => Some(PanelAction::ClipboardCopy),
        WM_CUT_MSG => Some(PanelAction::ClipboardCut),
        WM_PASTE_MSG => Some(PanelAction::ClipboardPaste),
        _ => app.shortcut_action(key, modifiers),
    };
    let panel_index = app.shortcut_panel(focused).or_else(|| {
        matches!(binding, Some(PanelAction::Preferences | PanelAction::RecentFiles | PanelAction::ChangedFiles | PanelAction::Search
            | PanelAction::FavoriteSlot(_) | PanelAction::AssignFavoriteSlot(_) | PanelAction::QuickFilters
            | PanelAction::QuickFilterSlot(_) | PanelAction::ClearPanelFilter | PanelAction::GoToCloud(_)))
            .then(|| app.panels.iter().position(|panel| panel.filter_hwnd == focused))
            .flatten()
    });
    let Some(panel_index) = panel_index else { return false; };
    let action = if matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN) {
        if focused == app.panels[panel_index].list_hwnd && (binding.is_some()
            || matches!(key, VK_UP | VK_DOWN | VK_LEFT | VK_RIGHT | VK_HOME | VK_END | VK_PRIOR | VK_NEXT))
        {
            app.commit_name_jump(panel_index, false);
        }
        if matches!(key, VK_LEFT | VK_RIGHT) && modifiers == Modifiers::NONE {
            app.sync_selection_from_control(panel_index);
        }
        app.contextual_binding(
            panel_index,
            shortcut_bindings::KeyChord::new(key, modifiers),
            binding,
        )
    } else {
        binding
    };
    let Some(action) = action else { return false; };
    if matches!(action, PanelAction::AssignFavoriteSlot(_) | PanelAction::QuickFilters | PanelAction::QuickFilterSlot(_))
        && focused == app.panels[panel_index].filter_hwnd
    {
        app.apply_pending_filter_text(panel_index);
    }
    if action == PanelAction::ExitSearch && app.action_unavailable(panel_index, action).is_some() {
        return false;
    }
    if matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN) && matches!(key, VK_F10 | VK_APPS) {
        if pending_menu_key.is_none() && message.lParam & (1 << 30) == 0 {
            *pending_menu_key = Some((key, panel_index, action));
        }
        return true;
    }
    let repeatable = matches!(action, PanelAction::SelectFirst | PanelAction::SelectLast | PanelAction::SelectPage(_)
        | PanelAction::ExtendSelection(_) | PanelAction::ExtendToEdge(_)
        | PanelAction::PreviousSameExtension | PanelAction::NextSameExtension | PanelAction::JumpMarked(_)
        | PanelAction::SwitchPanel);
    if repeatable || message.lParam & (1 << 30) == 0 {
        app.handle_panel_action(panel_index, action);
    }
    true
}

unsafe extern "system" fn main_window_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        windows_sys::Win32::UI::WindowsAndMessaging::WM_CONTEXTMENU if lparam as u32 == u32::MAX => {
            // The list keeps the focus until the dialog of a running operation appears.
            if windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled(hwnd) == 0 {
                return 0;
            }
            if let Some(app) = app_state_mut(hwnd)
                && let Some(panel) = app.shortcut_panel(GetFocus())
                && app.shortcut_panel(wparam as HWND) == Some(panel)
            {
                if !app.handle_keyboard_help_key(VK_APPS, Modifiers::NONE, false)
                    && let Some(action) = app.shortcut_action(VK_APPS, Modifiers::NONE)
                {
                    app.handle_panel_action(panel, action);
                }
                return 0;
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut AppState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            if let Some(app) = app_state_mut(hwnd) {
                match app.initialize_window(hwnd) {
                    Ok(()) => 0,
                    Err(error) => {
                        MessageBoxW(
                            hwnd,
                            wide(&error).as_ptr(),
                            wide("Błąd uruchamiania").as_ptr(),
                            MB_OK | MB_ICONERROR,
                        );
                        -1
                    }
                }
            } else {
                -1
            }
        }
        WM_SIZE => {
            if let Some(app) = app_state_mut(hwnd) {
                app.layout();
                for panel in &app.panels {
                    panel.load_cancel.window_shown();
                }
            }
            0
        }
        WM_SETFOCUS => {
            use windows_sys::Win32::UI::Input::KeyboardAndMouse::{IsWindowEnabled, SetActiveWindow};
            use windows_sys::Win32::UI::WindowsAndMessaging::{GetWindow, GW_ENABLEDPOPUP};
            if IsWindowEnabled(hwnd) == 0 {
                // GetLastActivePopup can be the disabled main window after switching away.
                let dialog = GetWindow(hwnd, GW_ENABLEDPOPUP);
                if !dialog.is_null() && dialog != hwnd && IsWindowVisible(dialog) != 0
                    && GetForegroundWindow() == hwnd
                {
                    SetActiveWindow(dialog);
                }
            } else if let Some(app) = app_state_mut(hwnd) {
                SetFocus(app.panels[app.active_panel].list_hwnd);
            }
            0
        }
        WM_COMMAND => {
            if let Some(app) = app_state_mut(hwnd) {
                app.handle_command(wparam, lparam);
            }
            0
        }
        windows_sys::Win32::UI::WindowsAndMessaging::WM_INITMENUPOPUP
            if hiword(lparam as u32) == 0 && !windows_actions::tracking_shell_menu() => {
            if let Some(app) = app_state_mut(hwnd) {
                app.refresh_cloud_folders_for_menu(wparam as HMENU);
                app.refresh_command_menu(wparam as HMENU);
            }
            0
        }
        WM_PANEL_ACTION => {
            // Modal loops dispatch posted messages too. A second queued panel
            // shortcut must not start another transfer behind the first dialog.
            if windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled(hwnd) == 0 {
                return 0;
            }
            if let Some(action) = PanelAction::from_wparam(wparam) {
                if let Some(app) = app_state_mut(hwnd) {
                    app.handle_panel_action(lparam as usize, action);
                }
            }
            0
        }
        WM_PANEL_LOAD_EVENT => {
            if let Some(app) = app_state_mut(hwnd) {
                app.process_panel_load_messages();
            }
            0
        }
        WM_MEDIA_PREVIEW_EVENT => {
            if let Some(app) = app_state_mut(hwnd) {
                app.process_media_preview_messages();
            }
            0
        }
        windows_sys::Win32::UI::WindowsAndMessaging::WM_TIMER if wparam == media_update::RESULT_TIMER => {
            if let Some(app) = app_state_mut(hwnd) {
                app.finish_media_update();
            }
            0
        }
        WM_UPDATE_EVENT => {
            if let Some(app) = app_state_mut(hwnd) {
                app.process_update_result();
            }
            0
        }
        WM_SHARE_PREPARED => {
            if let Some(app) = app_state_mut(hwnd) {
                app.process_share_preparation();
            }
            0
        }
        WM_OPEN_WITH_FINISHED => {
            if let Some(app) = app_state_mut(hwnd) {
                app.finish_windows_open_with();
            }
            0
        }
        WM_REMOTE_EDIT_EVENT => {
            if let Some(app) = app_state_mut(hwnd) {
                for message in app.remote_edits.messages() {
                    app.notify_non_interrupting(message);
                }
            }
            0
        }
        windows_sys::Win32::UI::WindowsAndMessaging::WM_TIMER if wparam == application_update::RESULT_TIMER => {
            if let Some(app) = app_state_mut(hwnd) {
                app.process_update_result();
            }
            0
        }
        WM_PANEL_NAME_JUMP => {
            let panel_index = lparam as usize;
            if let Some(app) = app_state_mut(hwnd)
                && let Some(panel) = app.panels.get(panel_index)
                && GetFocus() == panel.list_hwnd
                && !app.keyboard_help
                && let Some(ch) = char::from_u32(wparam as u32)
            {
                app.jump_by_name(panel_index, ch);
            }
            0
        }
        WM_FINISH_PANEL_FILTER => {
            let panel_index = lparam as usize;
            if let Some(app) = app_state_mut(hwnd) && panel_index < app.panels.len() {
                app.finish_panel_filter(panel_index, wparam != 0);
            }
            0
        }
        windows_sys::Win32::UI::WindowsAndMessaging::WM_TIMER
            if (panel_filter::FILTER_TIMER_START..panel_filter::FILTER_TIMER_START + 2).contains(&wparam) => {
            if let Some(app) = app_state_mut(hwnd) {
                app.announce_filter_after_typing(wparam - panel_filter::FILTER_TIMER_START);
            }
            0
        }
        WM_UPDATE_PANEL_FILTER => {
            if let Some(app) = app_state_mut(hwnd) && wparam < app.panels.len() {
                app.update_filter_after_typing(wparam);
            }
            0
        }
        windows_sys::Win32::UI::WindowsAndMessaging::WM_TIMER
            if (name_jump::TIMER_START..name_jump::TIMER_START + 2).contains(&wparam) => {
            if let Some(app) = app_state_mut(hwnd) {
                app.finish_name_jump(wparam - name_jump::TIMER_START);
            }
            0
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            if let Some(app) = app_state_mut(hwnd) {
                let hdc = wparam as HDC;
                SetTextColor(hdc, YELLOW);
                SetBkColor(hdc, BLACK);
                if msg == WM_CTLCOLORSTATIC {
                    SetBkMode(hdc, TRANSPARENT as i32);
                }
                return app.background_brush as LRESULT;
            }
            0
        }
        WM_CLOSE => {
            if confirm_exit(hwnd) {
                DestroyWindow(hwnd);
            }
            0
        }
        WM_DESTROY => {
            PostQuitMessage(0);
            0
        }
        WM_NCDESTROY => {
            let ptr = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as *mut AppState;
            if !ptr.is_null() {
                let mut app = Box::from_raw(ptr);
                app.cleanup();
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe extern "system" fn listbox_subclass_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
    subclass_id: usize,
    ref_data: usize,
) -> LRESULT {
    let panel_index = ref_data;
    let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);

    match msg {
        WM_GETDLGCODE => {
            let base = DefSubclassProc(hwnd, msg, wparam, lparam);
            return base | 0x0001 | 0x0002 | 0x0004 | 0x0080;
        }
        WM_COPY_MSG | WM_CUT_MSG | WM_PASTE_MSG => {
            let action = match msg {
                WM_COPY_MSG => PanelAction::ClipboardCopy,
                WM_CUT_MSG => PanelAction::ClipboardCut,
                WM_PASTE_MSG => PanelAction::ClipboardPaste,
                _ => unreachable!(),
            };
            PostMessageW(
                parent,
                WM_PANEL_ACTION,
                action.as_wparam(),
                panel_index as LPARAM,
            );
            return 0;
        }
        WM_CHAR => {
            if matches!(wparam, 0x03 | 0x18 | 0x16 | 0x20) {
                return 0;
            }
            if let Some(ch) = char::from_u32(wparam as u32)
                && ch.is_alphanumeric()
            {
                PostMessageW(parent, WM_PANEL_NAME_JUMP, ch as WPARAM, panel_index as LPARAM);
                return 0;
            }
        }
        WM_NCDESTROY => {
            RemoveWindowSubclass(hwnd, Some(listbox_subclass_proc), subclass_id);
        }
        _ => {}
    }

    DefSubclassProc(hwnd, msg, wparam, lparam)
}

unsafe extern "system" fn input_dialog_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut InputDialogState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            let Some(state) = input_dialog_state_mut(hwnd) else {
                return -1;
            };

            let font = GetStockObject(17) as HFONT;
            let prompt_height = dialog_list_height(state.prompt_lines.len());
            let prompt_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("LISTBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY as u32,
                12,
                14,
                360,
                prompt_height,
                hwnd,
                ID_DIALOG_INFO as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let label_hwnd = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label(&state.prompt)).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                12,
                22 + prompt_height,
                140,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let edit_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE | if state.password { ES_PASSWORD } else { 0 },
                158,
                18 + prompt_height,
                214,
                26,
                hwnd,
                ID_DIALOG_EDIT as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let accept_width = (state.accept_label.chars().count() as i32 * 8 + 24).max(84);
            let ok_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide(state.accept_label).as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
                280 - accept_width,
                58 + prompt_height,
                accept_width,
                28,
                hwnd,
                ID_DIALOG_OK as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let cancel_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide(state.cancel_label).as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                288,
                58 + prompt_height,
                84,
                28,
                hwnd,
                ID_DIALOG_CANCEL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );

            SendMessageW(prompt_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(label_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(edit_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(ok_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(cancel_hwnd, 0x0030, font as WPARAM, 1);
            // F2 starts in insertion mode. Tab and reactivation must not select
            // the edited name again. Other input dialogs retain select-all.
            if state.preserve_name {
                if read_window_text(edit_hwnd) != state.initial {
                    SetWindowTextW(edit_hwnd, wide(&state.initial).as_ptr());
                }
                SendMessageW(edit_hwnd, EM_SETSEL, 0, 0);
            }
            SetWindowSubclass(edit_hwnd, Some(edit_subclass_proc), 1, usize::from(state.preserve_name));
            SetWindowSubclass(ok_hwnd, Some(dialog_button_subclass_proc), 4, 0);
            SetWindowSubclass(cancel_hwnd, Some(dialog_button_subclass_proc), 5, 0);
            SetWindowSubclass(
                prompt_hwnd,
                Some(dialog_listbox_subclass_proc),
                2,
                pack_dialog_button_ids(ID_DIALOG_OK, ID_DIALOG_CANCEL),
            );
            populate_listbox_lines(prompt_hwnd, &state.prompt_lines);

            state.prompt_hwnd = prompt_hwnd;
            state.edit_hwnd = edit_hwnd;
            state.ok_hwnd = ok_hwnd;
            state.cancel_hwnd = cancel_hwnd;
            SetFocus(edit_hwnd);
            0
        }
        WM_DIALOG_NAVIGATE => {
            let Some(state) = input_dialog_state_mut(hwnd) else {
                return 0;
            };
            let order = [
                state.prompt_hwnd,
                state.edit_hwnd,
                state.ok_hwnd,
                state.cancel_hwnd,
            ];
            focus_in_order(&order, lparam as HWND, wparam != 0);
            0
        }
        WM_COMMAND => {
            let id = loword(wparam as u32) as i32;
            let code = hiword(wparam as u32);
            if id == ID_DIALOG_INFO && code == LBN_SELCHANGE as u16 {
                if let Some(state) = input_dialog_state_mut(hwnd) {
                    speak_dialog_list_selection(state.owner, lparam as HWND, &state.prompt_lines);
                    return 0;
                }
            }
            match id {
                ID_DIALOG_OK => {
                    if let Some(state) = input_dialog_state_mut(hwnd) {
                        state.result = Some(read_window_text(state.edit_hwnd));
                        state.accepted = true;
                        DestroyWindow(hwnd);
                    }
                    0
                }
                ID_DIALOG_CANCEL => {
                    if let Some(state) = input_dialog_state_mut(hwnd) {
                        state.result = None;
                        state.accepted = false;
                        DestroyWindow(hwnd);
                    }
                    0
                }
                _ => DefWindowProcW(hwnd, msg, wparam, lparam),
            }
        }
        WM_CLOSE => {
            if let Some(state) = input_dialog_state_mut(hwnd) {
                state.result = None;
                state.accepted = false;
            }
            DestroyWindow(hwnd);
            0
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            let hdc = wparam as HDC;
            SetTextColor(hdc, YELLOW);
            SetBkColor(hdc, BLACK);
            if msg == WM_CTLCOLORSTATIC {
                SetBkMode(hdc, TRANSPARENT as i32);
            }
            GetStockObject(4) as LRESULT
        }
        WM_DESTROY => {
            if let Some(state) = input_dialog_state_mut(hwnd) {
                state.done = true;
            }
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe extern "system" fn search_dialog_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut SearchDialogState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            let Some(state) = search_dialog_state_mut(hwnd) else {
                return -1;
            };

            let font = GetStockObject(17) as HFONT;
            let prompt_height = dialog_list_height(state.prompt_lines.len());
            let prompt_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("LISTBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY as u32,
                12,
                14,
                492,
                prompt_height,
                hwnd,
                ID_DIALOG_INFO as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let label_hwnd = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide("&Szukaj:").as_ptr(),
                WS_CHILD | WS_VISIBLE,
                12,
                22 + prompt_height,
                120,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let edit_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                136,
                18 + prompt_height,
                368,
                26,
                hwnd,
                ID_DIALOG_EDIT as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let local_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Szukaj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
                230,
                58 + prompt_height,
                90,
                28,
                hwnd,
                ID_DIALOG_SEARCH_LOCAL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let recursive_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Szukaj w &podkatalogach").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_AUTOCHECKBOX,
                12,
                58 + prompt_height,
                210,
                28,
                hwnd,
                ID_DIALOG_SEARCH_RECURSIVE as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let scope_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("&Zakres…").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                328,
                58 + prompt_height,
                88,
                28,
                hwnd,
                ID_DIALOG_SEARCH_SCOPE as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let cancel_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Anuluj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                424,
                58 + prompt_height,
                84,
                28,
                hwnd,
                ID_DIALOG_CANCEL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let [history_hwnd, saved_hwnd] = [
                (ID_DIALOG_SEARCH_HISTORY, "&Historia fraz…", 12, 118),
                (ID_DIALOG_SAVED_SEARCHES, "Zapisane &wyszukiwania…", 138, 200),
            ].map(|(id, label, left, width)| {
                let control = CreateWindowExW(
                    0,
                    wide("BUTTON").as_ptr(),
                    wide(label).as_ptr(),
                    WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                    left,
                    94 + prompt_height,
                    width,
                    28,
                    hwnd,
                    id as HMENU,
                    GetModuleHandleW(null()),
                    null_mut(),
                );
                SendMessageW(control, 0x0030, font as WPARAM, 1);
                SetWindowSubclass(control, Some(dialog_button_subclass_proc), id as usize, 0);
                control
            });

            SendMessageW(prompt_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(label_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(edit_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(local_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(recursive_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(scope_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(cancel_hwnd, 0x0030, font as WPARAM, 1);
            SetWindowSubclass(edit_hwnd, Some(search_edit_subclass_proc), 6, 0);
            SetWindowSubclass(local_hwnd, Some(dialog_button_subclass_proc), 7, 0);
            set_radio_checked(recursive_hwnd, state.recursive);
            SetWindowSubclass(scope_hwnd, Some(dialog_button_subclass_proc), 11, 0);
            SetWindowSubclass(cancel_hwnd, Some(dialog_button_subclass_proc), 9, 0);
            SetWindowSubclass(
                prompt_hwnd,
                Some(dialog_listbox_subclass_proc),
                10,
                pack_dialog_button_ids(ID_DIALOG_SEARCH_LOCAL, ID_DIALOG_CANCEL),
            );
            populate_listbox_lines(prompt_hwnd, &state.prompt_lines);

            state.prompt_hwnd = prompt_hwnd;
            state.edit_hwnd = edit_hwnd;
            state.local_hwnd = local_hwnd;
            state.recursive_hwnd = recursive_hwnd;
            state.scope_hwnd = scope_hwnd;
            state.history_hwnd = history_hwnd;
            state.saved_hwnd = saved_hwnd;
            state.cancel_hwnd = cancel_hwnd;
            SetFocus(edit_hwnd);
            SendMessageW(edit_hwnd, EM_SETSEL, 0, -1isize as LPARAM);
            0
        }
        WM_DIALOG_NAVIGATE => {
            let Some(state) = search_dialog_state_mut(hwnd) else {
                return 0;
            };
            state.move_focus(lparam as HWND, wparam != 0);
            0
        }
        WM_COMMAND => {
            let id = loword(wparam as u32) as i32;
            let code = hiword(wparam as u32);
            if id == ID_DIALOG_INFO && code == LBN_SELCHANGE as u16 {
                if let Some(state) = search_dialog_state_mut(hwnd) {
                    speak_dialog_list_selection(state.owner, lparam as HWND, &state.prompt_lines);
                    return 0;
                }
            }
            match id {
                ID_DIALOG_SEARCH_LOCAL | ID_DIALOG_SEARCH_SCOPE
                | ID_DIALOG_SEARCH_HISTORY | ID_DIALOG_SAVED_SEARCHES => {
                    if let Some(state) = search_dialog_state_mut(hwnd) {
                        let query = read_window_text(state.edit_hwnd);
                        state.recursive = is_button_checked(state.recursive_hwnd);
                        state.result = Some(match id {
                            ID_DIALOG_SEARCH_SCOPE => SearchDialogResult::ChangeScope(query),
                            ID_DIALOG_SEARCH_HISTORY => SearchDialogResult::ShowHistory(query),
                            ID_DIALOG_SAVED_SEARCHES => SearchDialogResult::ShowSavedSearches(query),
                            _ => SearchDialogResult::Search {
                                pattern: query,
                                recursive: state.recursive,
                            },
                        });
                        DestroyWindow(hwnd);
                    }
                    0
                }
                ID_DIALOG_CANCEL => {
                    DestroyWindow(hwnd);
                    0
                }
                _ => DefWindowProcW(hwnd, msg, wparam, lparam),
            }
        }
        WM_CLOSE => {
            DestroyWindow(hwnd);
            0
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            let hdc = wparam as HDC;
            SetTextColor(hdc, YELLOW);
            SetBkColor(hdc, BLACK);
            if msg == WM_CTLCOLORSTATIC {
                SetBkMode(hdc, TRANSPARENT as i32);
            }
            GetStockObject(4) as LRESULT
        }
        WM_DESTROY => {
            if let Some(state) = search_dialog_state_mut(hwnd) {
                state.done = true;
            }
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe extern "system" fn network_dialog_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut NetworkDialogState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            let Some(state) = network_dialog_state_mut(hwnd) else {
                return -1;
            };
            let font = GetStockObject(17) as HFONT;
            let prompt_height = dialog_list_height(state.prompt_lines.len());
            let prompt_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("LISTBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY as u32,
                12,
                12,
                520,
                prompt_height,
                hwnd,
                ID_DIALOG_INFO as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            SendMessageW(prompt_hwnd, 0x0030, font as WPARAM, 1);
            populate_listbox_lines(prompt_hwnd, &state.prompt_lines);
            SetWindowSubclass(
                prompt_hwnd,
                Some(dialog_listbox_subclass_proc),
                21,
                pack_dialog_button_ids(ID_DIALOG_OK, ID_DIALOG_CANCEL),
            );

            let field_left = 12;
            let label_width = 170;
            let edit_left = 190;
            let edit_width = 342;
            let mut row = 22 + prompt_height;
            let row_height = 30;

            let protocol_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Typ zasobu:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let protocol_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("COMBOBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD
                    | WS_VISIBLE
                    | WS_TABSTOP
                    | WS_VSCROLL
                    | WS_GROUP_STYLE
                    | CBS_DROPDOWNLIST as u32,
                edit_left,
                row,
                edit_width,
                150,
                hwnd,
                ID_NET_PROTOCOL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            for protocol in NetworkProtocol::ALL {
                SendMessageW(
                    protocol_hwnd,
                    CB_ADDSTRING,
                    0,
                    wide(protocol.label()).as_ptr() as LPARAM,
                );
            }
            let selected_protocol = NetworkProtocol::ALL
                .iter()
                .position(|protocol| *protocol == state.initial.protocol)
                .unwrap_or(0);
            SendMessageW(protocol_hwnd, CB_SETCURSEL, selected_protocol, 0);
            row += row_height;

            let host_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Adres hosta:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let host_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial.host).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_NET_HOST as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let user_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Nazwa użytkownika:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let username_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial.username).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_NET_USERNAME as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let password_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Hasło:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let password_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial.password).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE | ES_PASSWORD,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_NET_PASSWORD as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let anonymous_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Połącz bez danych logowania").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_AUTOCHECKBOX,
                edit_left,
                row,
                240,
                24,
                hwnd,
                ID_NET_ANONYMOUS as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let key_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Klucz SSH:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let ssh_key_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial.ssh_key).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                246,
                24,
                hwnd,
                ID_NET_SSH_KEY as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let ssh_key_browse_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Wybierz...").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                edit_left + 256,
                row,
                86,
                24,
                hwnd,
                ID_NET_SSH_KEY_BROWSE as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let directory_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Domyślny katalog:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let directory_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial.default_directory).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_NET_DIRECTORY as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let display_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Nazwa wyświetlana:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let display_name_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial.display_name).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_NET_DISPLAY_NAME as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height + 6;

            let ok_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide(state.accept_label).as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
                350,
                row,
                84,
                28,
                hwnd,
                ID_DIALOG_OK as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let cancel_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Anuluj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                448,
                row,
                84,
                28,
                hwnd,
                ID_DIALOG_CANCEL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );

            for control in [
                protocol_label,
                protocol_hwnd,
                host_label,
                host_hwnd,
                user_label,
                username_hwnd,
                password_label,
                password_hwnd,
                anonymous_hwnd,
                key_label,
                ssh_key_hwnd,
                ssh_key_browse_hwnd,
                directory_label,
                directory_hwnd,
                display_label,
                display_name_hwnd,
                ok_hwnd,
                cancel_hwnd,
            ] {
                SendMessageW(control, 0x0030, font as WPARAM, 1);
            }

            for (index, control) in [
                host_hwnd,
                username_hwnd,
                password_hwnd,
                ssh_key_hwnd,
                directory_hwnd,
                display_name_hwnd,
            ]
            .into_iter()
            .enumerate()
            {
                SetWindowSubclass(control, Some(edit_subclass_proc), 40 + index, 0);
            }
            SetWindowSubclass(anonymous_hwnd, Some(dialog_button_subclass_proc), 50, 0);
            SetWindowSubclass(
                ssh_key_browse_hwnd,
                Some(dialog_button_subclass_proc),
                51,
                0,
            );
            SetWindowSubclass(ok_hwnd, Some(dialog_button_subclass_proc), 52, 0);
            SetWindowSubclass(cancel_hwnd, Some(dialog_button_subclass_proc), 53, 0);

            state.info_hwnd = prompt_hwnd;
            state.protocol_hwnd = protocol_hwnd;
            state.host_hwnd = host_hwnd;
            state.username_hwnd = username_hwnd;
            state.password_hwnd = password_hwnd;
            state.ssh_key_label_hwnd = key_label;
            state.ssh_key_hwnd = ssh_key_hwnd;
            state.ssh_key_browse_hwnd = ssh_key_browse_hwnd;
            state.directory_hwnd = directory_hwnd;
            state.display_name_hwnd = display_name_hwnd;
            state.anonymous_hwnd = anonymous_hwnd;
            state.ok_hwnd = ok_hwnd;
            state.cancel_hwnd = cancel_hwnd;

            set_radio_checked(anonymous_hwnd, state.initial.anonymous);
            update_network_dialog_state(hwnd);
            SetFocus(protocol_hwnd);
            0
        }
        WM_DIALOG_NAVIGATE => {
            let Some(state) = network_dialog_state_mut(hwnd) else {
                return 0;
            };
            let order = network_dialog_focus_order(state);
            focus_in_order(&order, lparam as HWND, wparam != 0);
            0
        }
        WM_COMMAND => {
            let id = loword(wparam as u32) as i32;
            let code = hiword(wparam as u32);
            if id == ID_DIALOG_INFO && code == LBN_SELCHANGE as u16 {
                if let Some(state) = network_dialog_state_mut(hwnd) {
                    speak_dialog_list_selection(state.owner, lparam as HWND, &state.prompt_lines);
                    return 0;
                }
            }
            if id == ID_NET_PROTOCOL && code == CBN_DROPDOWN as u16 {
                if let Some(state) = network_dialog_state_mut(hwnd) {
                    let index = SendMessageW(state.protocol_hwnd, CB_GETCURSEL, 0, 0);
                    state.dropdown_selection = usize::try_from(index).ok().map(|index| (state.protocol_hwnd, index));
                }
                return 0;
            }
            if id == ID_NET_PROTOCOL && code == CBN_SELCHANGE as u16 {
                update_network_dialog_state(hwnd);
                return 0;
            }
            match id {
                ID_NET_SSH_KEY_BROWSE => {
                    if let Some(state) = network_dialog_state_mut(hwnd) {
                        let current = read_window_text(state.ssh_key_hwnd);
                        if let Some(path) =
                            choose_file_dialog(hwnd, "Wybierz plik klucza SSH", &current)
                        {
                            let value = path.to_string_lossy().to_string();
                            SetWindowTextW(state.ssh_key_hwnd, wide(&value).as_ptr());
                            if let Some(app) = app_state_mut(state.owner) {
                                let message = format!("wybrano plik {}", display_name(&path));
                                app.nvda.speak(&message);
                            }
                        }
                    }
                    0
                }
                ID_DIALOG_OK => {
                    if let Some(state) = network_dialog_state_mut(hwnd) {
                        let host = read_window_text(state.host_hwnd);
                        if host.trim().is_empty() {
                            if let Some(app) = app_state_mut(state.owner) {
                                app.nvda.speak("adres hosta nie może być pusty");
                            }
                            SetFocus(state.host_hwnd);
                            return 0;
                        }
                        let protocol = selected_network_protocol(state);
                        let ssh_key = if protocol == NetworkProtocol::Sftp {
                            read_window_text(state.ssh_key_hwnd).trim().to_string()
                        } else {
                            String::new()
                        };
                        let resource = NetworkResource {
                            profile_id: state.initial.profile_id.clone(),
                            protocol,
                            host: host.trim().to_string(),
                            username: read_window_text(state.username_hwnd).trim().to_string(),
                            password: read_window_text(state.password_hwnd),
                            root_password: state.initial.root_password.clone(),
                            sudo_password: state.initial.sudo_password.clone(),
                            ssh_key,
                            default_directory: read_window_text(state.directory_hwnd)
                                .trim()
                                .to_string(),
                            display_name: read_window_text(state.display_name_hwnd)
                                .trim()
                                .to_string(),
                            anonymous: is_button_checked(state.anonymous_hwnd),
                        };
                        if state.taken.contains(&resource.stable_key()) {
                            const TAKEN: &str = "Połączenie z tym adresem i katalogiem jest już na liście. Zmień adres, typ zasobu lub domyślny katalog.";
                            let mut lines = state.prompt_lines.clone();
                            lines[0] = TAKEN.to_owned();
                            populate_listbox_lines(state.info_hwnd, &lines);
                            SetFocus(state.host_hwnd);
                            if let Some(app) = app_state_mut(state.owner) {
                                app.nvda.speak(TAKEN);
                            }
                            return 0;
                        }
                        state.result = Some(resource);
                        state.accepted = true;
                    }
                    DestroyWindow(hwnd);
                    0
                }
                ID_DIALOG_CANCEL => {
                    DestroyWindow(hwnd);
                    0
                }
                _ => DefWindowProcW(hwnd, msg, wparam, lparam),
            }
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            let hdc = wparam as HDC;
            SetTextColor(hdc, YELLOW);
            SetBkColor(hdc, BLACK);
            if msg == WM_CTLCOLORSTATIC {
                SetBkMode(hdc, TRANSPARENT as i32);
            }
            GetStockObject(4) as LRESULT
        }
        WM_CLOSE => {
            DestroyWindow(hwnd);
            0
        }
        WM_DESTROY => {
            if let Some(state) = network_dialog_state_mut(hwnd) {
                state.done = true;
            }
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe extern "system" fn sftp_permissions_dialog_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut SftpPermissionsDialogState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            let Some(state) = sftp_permissions_dialog_state_mut(hwnd) else {
                return -1;
            };
            let font = GetStockObject(17) as HFONT;
            let prompt_height = dialog_list_height(state.prompt_lines.len());
            let info_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("LISTBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY as u32,
                12,
                12,
                520,
                prompt_height,
                hwnd,
                ID_DIALOG_INFO as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            SendMessageW(info_hwnd, 0x0030, font as WPARAM, 1);
            populate_listbox_lines(info_hwnd, &state.prompt_lines);
            SetWindowSubclass(
                info_hwnd,
                Some(dialog_listbox_subclass_proc),
                91,
                pack_dialog_button_ids(ID_DIALOG_OK, ID_DIALOG_CANCEL),
            );

            let mut row = 22 + prompt_height;
            let label_width = 150;
            let edit_left = 170;
            let edit_width = 180;
            let mode_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Tryb cyfrowy chmod:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                12,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let mode_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide("").as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_PERM_MODE as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += 34;

            let checkbox_specs = [
                (ID_PERM_OWNER_READ, "Właściciel odczyt", 12, row),
                (ID_PERM_OWNER_WRITE, "Właściciel zapis", 190, row),
                (ID_PERM_OWNER_EXECUTE, "Właściciel wykonanie", 368, row),
                (ID_PERM_GROUP_READ, "Grupa odczyt", 12, row + 28),
                (ID_PERM_GROUP_WRITE, "Grupa zapis", 190, row + 28),
                (ID_PERM_GROUP_EXECUTE, "Grupa wykonanie", 368, row + 28),
                (ID_PERM_OTHER_READ, "Inni odczyt", 12, row + 56),
                (ID_PERM_OTHER_WRITE, "Inni zapis", 190, row + 56),
                (ID_PERM_OTHER_EXECUTE, "Inni wykonanie", 368, row + 56),
            ];
            let mut permission_hwnds = [null_mut(); 9];
            for (index, (id, label, x, y)) in checkbox_specs.iter().enumerate() {
                let control = CreateWindowExW(
                    0,
                    wide("BUTTON").as_ptr(),
                    wide(label).as_ptr(),
                    WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_AUTOCHECKBOX,
                    *x,
                    *y,
                    165,
                    24,
                    hwnd,
                    *id as HMENU,
                    GetModuleHandleW(null()),
                    null_mut(),
                );
                SendMessageW(control, 0x0030, font as WPARAM, 1);
                SetWindowSubclass(control, Some(dialog_button_subclass_proc), 92 + index, 0);
                permission_hwnds[index] = control;
            }
            row += 90;

            let owner_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide(&make_access_label("Właściciel lub grupa:")).as_ptr(),
                WS_CHILD | WS_VISIBLE,
                12,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let owner_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide("").as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                360,
                24,
                hwnd,
                ID_PERM_OWNER as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += 34;

            let recursive_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Zastosuj rekurencyjnie dla katalogów i ich zawartości").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_AUTOCHECKBOX,
                edit_left,
                row,
                360,
                24,
                hwnd,
                ID_PERM_RECURSIVE as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += 38;

            let ok_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Zastosuj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
                338,
                row,
                94,
                28,
                hwnd,
                ID_DIALOG_OK as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let cancel_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Anuluj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                446,
                row,
                84,
                28,
                hwnd,
                ID_DIALOG_CANCEL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );

            for control in [
                mode_label,
                mode_hwnd,
                owner_label,
                owner_hwnd,
                recursive_hwnd,
                ok_hwnd,
                cancel_hwnd,
            ] {
                SendMessageW(control, 0x0030, font as WPARAM, 1);
            }
            SetWindowSubclass(mode_hwnd, Some(edit_subclass_proc), 101, 0);
            SetWindowSubclass(owner_hwnd, Some(edit_subclass_proc), 102, 0);
            SetWindowSubclass(recursive_hwnd, Some(dialog_button_subclass_proc), 103, 0);
            SetWindowSubclass(ok_hwnd, Some(dialog_button_subclass_proc), 104, 0);
            SetWindowSubclass(cancel_hwnd, Some(dialog_button_subclass_proc), 105, 0);

            state.info_hwnd = info_hwnd;
            state.mode_hwnd = mode_hwnd;
            state.owner_hwnd = owner_hwnd;
            state.recursive_hwnd = recursive_hwnd;
            state.permission_hwnds = permission_hwnds;
            state.ok_hwnd = ok_hwnd;
            state.cancel_hwnd = cancel_hwnd;
            SetFocus(info_hwnd);
            speak_dialog_list_selection(state.owner, info_hwnd, &state.prompt_lines);
            0
        }
        WM_DIALOG_NAVIGATE => {
            let Some(state) = sftp_permissions_dialog_state_mut(hwnd) else {
                return 0;
            };
            let order = sftp_permissions_dialog_focus_order(state);
            focus_in_order(&order, lparam as HWND, wparam != 0);
            0
        }
        WM_COMMAND => {
            let id = loword(wparam as u32) as i32;
            let code = hiword(wparam as u32);
            if id == ID_DIALOG_INFO && code == LBN_SELCHANGE as u16 {
                if let Some(state) = sftp_permissions_dialog_state_mut(hwnd) {
                    speak_dialog_list_selection(state.owner, lparam as HWND, &state.prompt_lines);
                    return 0;
                }
            }
            if is_permission_checkbox_id(id) {
                if let Some(state) = sftp_permissions_dialog_state_mut(hwnd) {
                    update_permission_mode(state);
                    // The new text above reported a typed change.
                    state.mode_from_boxes = true;
                    return 0;
                }
            }
            if id == ID_PERM_MODE && code == windows_sys::Win32::UI::WindowsAndMessaging::EN_CHANGE as u16 {
                if let Some(state) = sftp_permissions_dialog_state_mut(hwnd) {
                    state.mode_from_boxes = false;
                    show_typed_permissions(state);
                }
                return 0;
            }
            match id {
                ID_DIALOG_OK => {
                    if let Some(state) = sftp_permissions_dialog_state_mut(hwnd) {
                        let mode =
                            match normalize_unix_mode_input(&read_window_text(state.mode_hwnd)) {
                                Ok(mode) => mode,
                                Err(message) => {
                                    if let Some(app) = app_state_mut(state.owner) {
                                        app.nvda.speak(&message);
                                    }
                                    SetFocus(state.mode_hwnd);
                                    return 0;
                                }
                            };
                        if state.mode_from_boxes && mode.is_some() && !is_button_checked(state.permission_hwnds[0]) {
                            if let Some(app) = app_state_mut(state.owner) {
                                app.nvda.speak(OWNER_WOULD_LOSE_READ);
                            }
                            SetFocus(state.permission_hwnds[0]);
                            return 0;
                        }
                        let owner =
                            match normalize_unix_owner_input(&read_window_text(state.owner_hwnd)) {
                                Ok(owner) => owner,
                                Err(message) => {
                                    if let Some(app) = app_state_mut(state.owner) {
                                        app.nvda.speak(&message);
                                    }
                                    SetFocus(state.owner_hwnd);
                                    return 0;
                                }
                            };
                        if mode.is_none() && owner.is_none() {
                            if let Some(app) = app_state_mut(state.owner) {
                                app.nvda.speak("nie wybrano żadnej zmiany uprawnień");
                            }
                            SetFocus(state.mode_hwnd);
                            return 0;
                        }
                        state.result = Some(SftpPermissionChange {
                            mode,
                            owner,
                            recursive: is_button_checked(state.recursive_hwnd),
                        });
                        state.accepted = true;
                    }
                    DestroyWindow(hwnd);
                    0
                }
                ID_DIALOG_CANCEL => {
                    DestroyWindow(hwnd);
                    0
                }
                _ => DefWindowProcW(hwnd, msg, wparam, lparam),
            }
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            let hdc = wparam as HDC;
            SetTextColor(hdc, YELLOW);
            SetBkColor(hdc, BLACK);
            if msg == WM_CTLCOLORSTATIC {
                SetBkMode(hdc, TRANSPARENT as i32);
            }
            GetStockObject(4) as LRESULT
        }
        WM_CLOSE => {
            DestroyWindow(hwnd);
            0
        }
        WM_DESTROY => {
            if let Some(state) = sftp_permissions_dialog_state_mut(hwnd) {
                state.done = true;
            }
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe extern "system" fn archive_create_dialog_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut ArchiveCreateDialogState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            let Some(state) = archive_create_dialog_state_mut(hwnd) else {
                return -1;
            };
            let font = GetStockObject(17) as HFONT;
            let prompt_height = dialog_list_height(state.prompt_lines.len());
            let info_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("LISTBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY as u32,
                12,
                12,
                520,
                prompt_height,
                hwnd,
                ID_DIALOG_INFO as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            populate_listbox_lines(info_hwnd, &state.prompt_lines);
            SetWindowSubclass(
                info_hwnd,
                Some(dialog_listbox_subclass_proc),
                71,
                pack_dialog_button_ids(ID_DIALOG_OK, ID_DIALOG_CANCEL),
            );

            let field_left = 12;
            let label_width = 178;
            let edit_left = 200;
            let edit_width = 332;
            let mut row = 22 + prompt_height;
            let row_height = 30;

            let format_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide("&Rodzaj archiwum lub obrazu:").as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let format_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("COMBOBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | CBS_DROPDOWNLIST as u32,
                edit_left,
                row,
                edit_width,
                140,
                hwnd,
                ID_ARCHIVE_TYPE as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            for format in ArchiveFormat::ALL {
                SendMessageW(
                    format_hwnd,
                    CB_ADDSTRING,
                    0,
                    wide(format.label()).as_ptr() as LPARAM,
                );
            }
            SendMessageW(format_hwnd, CB_SETCURSEL, 0, 0);
            row += row_height;

            let name_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide("&Nazwa pliku:").as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let name_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide(&state.initial_name).as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_ARCHIVE_NAME as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let level_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide("Stopień &kompresji:").as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let level_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("COMBOBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | CBS_DROPDOWNLIST as u32,
                edit_left,
                row,
                edit_width,
                140,
                hwnd,
                ID_ARCHIVE_LEVEL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            for label in ["brak", "szybka", "normalna", "maksymalna"] {
                SendMessageW(level_hwnd, CB_ADDSTRING, 0, wide(label).as_ptr() as LPARAM);
            }
            SendMessageW(level_hwnd, CB_SETCURSEL, 2, 0);
            row += row_height;

            let encrypted_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("&Szyfruj archiwum").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_AUTOCHECKBOX,
                edit_left,
                row,
                220,
                24,
                hwnd,
                ID_ARCHIVE_ENCRYPTED as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let encryption_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide("&Metoda szyfrowania:").as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let encryption_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("COMBOBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | CBS_DROPDOWNLIST as u32,
                edit_left,
                row,
                edit_width,
                120,
                hwnd,
                ID_ARCHIVE_ENCRYPTION as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            for label in ["AES-256", "ZipCrypto"] {
                SendMessageW(
                    encryption_hwnd,
                    CB_ADDSTRING,
                    0,
                    wide(label).as_ptr() as LPARAM,
                );
            }
            SendMessageW(encryption_hwnd, CB_SETCURSEL, 0, 0);
            row += row_height;

            let password_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide("&Hasło:").as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let password_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide("").as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE | ES_PASSWORD,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_ARCHIVE_PASSWORD as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height;

            let volume_label = CreateWindowExW(
                0,
                wide("STATIC").as_ptr(),
                wide("Rozm&iar części:").as_ptr(),
                WS_CHILD | WS_VISIBLE,
                field_left,
                row + 4,
                label_width,
                20,
                hwnd,
                null_mut(),
                GetModuleHandleW(null()),
                null_mut(),
            );
            let volume_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("EDIT").as_ptr(),
                wide("").as_ptr(),
                SINGLE_LINE_DIALOG_EDIT_STYLE,
                edit_left,
                row,
                edit_width,
                24,
                hwnd,
                ID_ARCHIVE_VOLUME as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            row += row_height + 6;

            let ok_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("&Utwórz").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
                350,
                row,
                84,
                28,
                hwnd,
                ID_DIALOG_OK as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let cancel_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("&Anuluj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                448,
                row,
                84,
                28,
                hwnd,
                ID_DIALOG_CANCEL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );

            for control in [
                info_hwnd,
                format_label,
                format_hwnd,
                name_label,
                name_hwnd,
                level_label,
                level_hwnd,
                encrypted_hwnd,
                encryption_label,
                encryption_hwnd,
                password_label,
                password_hwnd,
                volume_label,
                volume_hwnd,
                ok_hwnd,
                cancel_hwnd,
            ] {
                SendMessageW(control, 0x0030, font as WPARAM, 1);
            }
            for (index, control) in [name_hwnd, password_hwnd, volume_hwnd]
                .into_iter()
                .enumerate()
            {
                SetWindowSubclass(control, Some(edit_subclass_proc), 80 + index, 0);
            }
            for (index, control) in [encrypted_hwnd, ok_hwnd, cancel_hwnd]
                .into_iter()
                .enumerate()
            {
                SetWindowSubclass(control, Some(dialog_button_subclass_proc), 90 + index, 0);
            }

            state.info_hwnd = info_hwnd;
            state.format_hwnd = format_hwnd;
            state.name_hwnd = name_hwnd;
            state.level_hwnd = level_hwnd;
            state.encrypted_hwnd = encrypted_hwnd;
            state.encryption_hwnd = encryption_hwnd;
            state.password_hwnd = password_hwnd;
            state.volume_hwnd = volume_hwnd;
            state.ok_hwnd = ok_hwnd;
            state.cancel_hwnd = cancel_hwnd;
            SetFocus(format_hwnd);
            0
        }
        WM_DIALOG_NAVIGATE => {
            let Some(state) = archive_create_dialog_state_mut(hwnd) else {
                return 0;
            };
            let order = [
                state.info_hwnd,
                state.format_hwnd,
                state.name_hwnd,
                state.level_hwnd,
                state.encrypted_hwnd,
                state.encryption_hwnd,
                state.password_hwnd,
                state.volume_hwnd,
                state.ok_hwnd,
                state.cancel_hwnd,
            ];
            focus_in_order(&order, lparam as HWND, wparam != 0);
            0
        }
        WM_COMMAND => {
            let id = loword(wparam as u32) as i32;
            match id {
                ID_DIALOG_OK => {
                    if let Some(state) = archive_create_dialog_state_mut(hwnd) {
                        let name = read_window_text(state.name_hwnd);
                        if name.trim().is_empty() {
                            if let Some(app) = app_state_mut(state.owner) {
                                app.nvda.speak("nazwa pliku nie może być pusta");
                            }
                            SetFocus(state.name_hwnd);
                            return 0;
                        }
                        let format_index =
                            SendMessageW(state.format_hwnd, CB_GETCURSEL, 0, 0).max(0) as usize;
                        let format = ArchiveFormat::from_index(format_index);
                        let encrypted = is_button_checked(state.encrypted_hwnd);
                        if let Some(reason) =
                            archive_create_option_error(format, state.single_file_source, encrypted)
                        {
                            refuse_archive_options(state, reason, state.format_hwnd);
                            return 0;
                        }
                        let password = read_window_text(state.password_hwnd);
                        if let Some(reason) = archive_password_error(encrypted, !password.is_empty()) {
                            let field = if encrypted { state.password_hwnd } else { state.encrypted_hwnd };
                            refuse_archive_options(state, reason, field);
                            return 0;
                        }
                        let level_index =
                            SendMessageW(state.level_hwnd, CB_GETCURSEL, 0, 0).max(0) as usize;
                        let level = [0u8, 1, 5, 9].get(level_index).copied().unwrap_or(5);
                        let encryption_index =
                            SendMessageW(state.encryption_hwnd, CB_GETCURSEL, 0, 0).max(0);
                        let encryption = if encryption_index == 1 {
                            "ZipCrypto"
                        } else {
                            "AES-256"
                        };
                        let options = ArchiveCreateOptions {
                            format,
                            name: name.trim().to_string(),
                            compression_level: level,
                            encrypted,
                            encryption: encryption.to_string(),
                            password,
                            volume_size: read_window_text(state.volume_hwnd).trim().to_string(),
                        };
                        if let Some(reason) = archive_name_error(&archive_output_path(&state.base_dir, &options), !options.volume_size.is_empty()) {
                            refuse_archive_options(state, &reason, state.name_hwnd);
                            return 0;
                        }
                        state.result = Some(options);
                        state.accepted = true;
                    }
                    DestroyWindow(hwnd);
                    0
                }
                ID_DIALOG_CANCEL => {
                    DestroyWindow(hwnd);
                    0
                }
                ID_ARCHIVE_TYPE | ID_ARCHIVE_LEVEL | ID_ARCHIVE_ENCRYPTION
                    if hiword(wparam as u32) == CBN_DROPDOWN as u16 =>
                {
                    if let Some(state) = archive_create_dialog_state_mut(hwnd) {
                        let combo = lparam as HWND;
                        let index = SendMessageW(combo, CB_GETCURSEL, 0, 0);
                        state.dropdown_selection = usize::try_from(index).ok().map(|index| (combo, index));
                    }
                    0
                }
                ID_ARCHIVE_TYPE if hiword(wparam as u32) == CBN_SELCHANGE as u16 => {
                    if let Some(state) = archive_create_dialog_state_mut(hwnd) {
                        populate_listbox_lines(state.info_hwnd, &state.prompt_lines);
                    }
                    0
                }
                ID_ARCHIVE_ENCRYPTED if hiword(wparam as u32) == 0 => {
                    if let Some(state) = archive_create_dialog_state_mut(hwnd) {
                        populate_listbox_lines(state.info_hwnd, &state.prompt_lines);
                    }
                    0
                }
                _ => DefWindowProcW(hwnd, msg, wparam, lparam),
            }
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            let hdc = wparam as HDC;
            SetTextColor(hdc, YELLOW);
            SetBkColor(hdc, BLACK);
            if msg == WM_CTLCOLORSTATIC {
                SetBkMode(hdc, TRANSPARENT as i32);
            }
            GetStockObject(4) as LRESULT
        }
        WM_CLOSE => {
            DestroyWindow(hwnd);
            0
        }
        WM_DESTROY => {
            if let Some(state) = archive_create_dialog_state_mut(hwnd) {
                state.done = true;
            }
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

// Keep the form and its entries, and say what to correct.
unsafe fn refuse_archive_options(state: &ArchiveCreateDialogState, reason: &str, field: HWND) {
    let mut lines = state.prompt_lines.clone();
    lines[0] = reason.to_string();
    populate_listbox_lines(state.info_hwnd, &lines);
    SetFocus(field);
    if let Some(app) = app_state_mut(state.owner) {
        app.nvda.speak(reason);
    }
}

unsafe extern "system" fn discovery_dialog_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut DiscoveryDialogState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            let Some(state) = discovery_dialog_state_mut(hwnd) else {
                return -1;
            };
            let font = GetStockObject(17) as HFONT;
            let prompt_height = dialog_list_height(state.prompt_lines.len());
            let info_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("LISTBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY as u32,
                12,
                12,
                460,
                prompt_height,
                hwnd,
                ID_DIALOG_INFO as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let list_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("LISTBOX").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY as u32,
                12,
                24 + prompt_height,
                460,
                180,
                hwnd,
                ID_NET_DISCOVERY_LIST as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let add_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Dodaj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
                290,
                218 + prompt_height,
                84,
                28,
                hwnd,
                ID_NET_DISCOVERY_ADD as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let cancel_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Anuluj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON as u32,
                388,
                218 + prompt_height,
                84,
                28,
                hwnd,
                ID_DIALOG_CANCEL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );

            for control in [info_hwnd, list_hwnd, add_hwnd, cancel_hwnd] {
                SendMessageW(control, 0x0030, font as WPARAM, 1);
            }
            populate_listbox_lines(info_hwnd, &state.prompt_lines);
            populate_listbox_lines(
                list_hwnd,
                &state
                    .servers
                    .iter()
                    .map(DiscoveredServer::display_line)
                    .collect::<Vec<_>>(),
            );
            SendMessageW(list_hwnd, LB_SETCURSEL, 0, 0);
            SetWindowSubclass(
                info_hwnd,
                Some(dialog_listbox_subclass_proc),
                61,
                pack_dialog_button_ids(ID_NET_DISCOVERY_ADD, ID_DIALOG_CANCEL),
            );
            SetWindowSubclass(
                list_hwnd,
                Some(dialog_listbox_subclass_proc),
                62,
                pack_dialog_button_ids(ID_NET_DISCOVERY_ADD, ID_DIALOG_CANCEL),
            );
            SetWindowSubclass(add_hwnd, Some(dialog_button_subclass_proc), 63, 0);
            SetWindowSubclass(cancel_hwnd, Some(dialog_button_subclass_proc), 64, 0);
            state.info_hwnd = info_hwnd;
            state.list_hwnd = list_hwnd;
            state.add_hwnd = add_hwnd;
            state.cancel_hwnd = cancel_hwnd;
            SetFocus(list_hwnd);
            if let Some(server) = state.servers.first() {
                if let Some(app) = app_state_mut(state.owner) {
                    app.nvda.speak(&server.display_line());
                }
            }
            0
        }
        WM_DIALOG_NAVIGATE => {
            let Some(state) = discovery_dialog_state_mut(hwnd) else {
                return 0;
            };
            let order = [
                state.info_hwnd,
                state.list_hwnd,
                state.add_hwnd,
                state.cancel_hwnd,
            ];
            focus_in_order(&order, lparam as HWND, wparam != 0);
            0
        }
        WM_COMMAND => {
            let id = loword(wparam as u32) as i32;
            let code = hiword(wparam as u32);
            match id {
                ID_DIALOG_INFO if code == LBN_SELCHANGE as u16 => {
                    if let Some(state) = discovery_dialog_state_mut(hwnd) {
                        speak_dialog_list_selection(
                            state.owner,
                            lparam as HWND,
                            &state.prompt_lines,
                        );
                    }
                    0
                }
                ID_NET_DISCOVERY_LIST if code == LBN_SELCHANGE as u16 => {
                    if GetForegroundWindow() != hwnd
                        && let Some(state) = discovery_dialog_state_mut(hwnd)
                    {
                        let index = SendMessageW(state.list_hwnd, LB_GETCURSEL, 0, 0);
                        if index >= 0 {
                            if let Some(server) = state.servers.get(index as usize) {
                                if let Some(app) = app_state_mut(state.owner) {
                                    app.nvda.speak(&server.display_line());
                                }
                            }
                        }
                    }
                    0
                }
                ID_NET_DISCOVERY_ADD => {
                    if let Some(state) = discovery_dialog_state_mut(hwnd) {
                        let index = SendMessageW(state.list_hwnd, LB_GETCURSEL, 0, 0);
                        if index >= 0 {
                            state.result = state.servers.get(index as usize).cloned();
                            DestroyWindow(hwnd);
                            return 0;
                        }
                    }
                    0
                }
                ID_DIALOG_CANCEL => {
                    DestroyWindow(hwnd);
                    0
                }
                _ => DefWindowProcW(hwnd, msg, wparam, lparam),
            }
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            let hdc = wparam as HDC;
            SetTextColor(hdc, YELLOW);
            SetBkColor(hdc, BLACK);
            if msg == WM_CTLCOLORSTATIC {
                SetBkMode(hdc, TRANSPARENT as i32);
            }
            GetStockObject(4) as LRESULT
        }
        WM_CLOSE => {
            DestroyWindow(hwnd);
            0
        }
        WM_DESTROY => {
            if let Some(state) = discovery_dialog_state_mut(hwnd) {
                state.done = true;
            }
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe extern "system" fn edit_subclass_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
    subclass_id: usize,
    preserve_name: usize,
) -> LRESULT {
    if msg == WM_SETFOCUS && preserve_name == 0 {
        SendMessageW(hwnd, EM_SETSEL, 0, -1isize as LPARAM);
    }
    if msg == WM_KEYDOWN && wparam as u32 == 0x41 && ctrl_pressed() {
        SendMessageW(hwnd, EM_SETSEL, 0, -1isize as LPARAM);
        return 0;
    }
    if msg == WM_KEYDOWN && wparam as u32 == 0x09 {
        let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
        SendMessageW(
            parent,
            WM_DIALOG_NAVIGATE,
            if shift_pressed() { 1 } else { 0 },
            hwnd as LPARAM,
        );
        return 0;
    }
    if msg == WM_KEYDOWN && wparam as u32 == 0x0D {
        let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
        SendMessageW(parent, WM_COMMAND, ID_DIALOG_OK as WPARAM, 0);
        return 0;
    }
    if msg == WM_KEYDOWN && wparam as u32 == 0x1B {
        let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
        SendMessageW(parent, WM_COMMAND, ID_DIALOG_CANCEL as WPARAM, 0);
        return 0;
    }
    if msg == WM_NCDESTROY {
        RemoveWindowSubclass(hwnd, Some(edit_subclass_proc), subclass_id);
    }
    DefSubclassProc(hwnd, msg, wparam, lparam)
}

unsafe extern "system" fn search_edit_subclass_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
    subclass_id: usize,
    _ref_data: usize,
) -> LRESULT {
    if msg == WM_SETFOCUS {
        SendMessageW(hwnd, EM_SETSEL, 0, -1isize as LPARAM);
    }
    if msg == WM_KEYDOWN && wparam as u32 == 0x41 && ctrl_pressed() {
        SendMessageW(hwnd, EM_SETSEL, 0, -1isize as LPARAM);
        return 0;
    }
    if msg == WM_KEYDOWN && wparam as u32 == 0x09 {
        let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
        SendMessageW(
            parent,
            WM_DIALOG_NAVIGATE,
            if shift_pressed() { 1 } else { 0 },
            hwnd as LPARAM,
        );
        return 0;
    }
    if msg == WM_KEYDOWN && wparam as u32 == 0x0D {
        let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
        SendMessageW(parent, WM_COMMAND, ID_DIALOG_SEARCH_LOCAL as WPARAM, 0);
        return 0;
    }
    if msg == WM_KEYDOWN && wparam as u32 == 0x1B {
        let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
        SendMessageW(parent, WM_COMMAND, ID_DIALOG_CANCEL as WPARAM, 0);
        return 0;
    }
    if msg == WM_NCDESTROY {
        RemoveWindowSubclass(hwnd, Some(search_edit_subclass_proc), subclass_id);
    }
    DefSubclassProc(hwnd, msg, wparam, lparam)
}

unsafe extern "system" fn dialog_listbox_subclass_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
    subclass_id: usize,
    ref_data: usize,
) -> LRESULT {
    let default_id = (ref_data >> 16) as i32;
    let cancel_id = (ref_data & 0xffff) as i32;
    let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
    if matches!(msg, WM_KEYDOWN | WM_CHAR) && select_operation_number(parent, msg, wparam, lparam) {
        return 0;
    }
    match msg {
        WM_GETDLGCODE => {
            return DefSubclassProc(hwnd, msg, wparam, lparam) | 0x0002;
        }
        WM_KEYDOWN if wparam as u32 == 0x09 => {
            SendMessageW(
                parent,
                WM_DIALOG_NAVIGATE,
                if shift_pressed() { 1 } else { 0 },
                hwnd as LPARAM,
            );
            return 0;
        }
        WM_KEYDOWN if wparam as u32 == 0x0D => {
            let selected_id = operation_prompt_state_mut(parent)
                .and_then(|state| state.chosen_number.and_then(|index| state.buttons.get(index)))
                .map_or(default_id, |button| button.id);
            SendMessageW(parent, WM_COMMAND, selected_id as WPARAM, 0);
            return 0;
        }
        WM_KEYDOWN if wparam as u32 == 0x1B && cancel_id != 0 => {
            SendMessageW(parent, WM_COMMAND, cancel_id as WPARAM, 0);
            return 0;
        }
        WM_NCDESTROY => {
            RemoveWindowSubclass(hwnd, Some(dialog_listbox_subclass_proc), subclass_id);
        }
        _ => {}
    }
    DefSubclassProc(hwnd, msg, wparam, lparam)
}

unsafe extern "system" fn dialog_button_subclass_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
    subclass_id: usize,
    _ref_data: usize,
) -> LRESULT {
    let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
    if matches!(msg, WM_KEYDOWN | WM_CHAR) && select_operation_number(parent, msg, wparam, lparam) {
        return 0;
    }
    match msg {
        WM_GETDLGCODE => {
            return DefSubclassProc(hwnd, msg, wparam, lparam) | 0x0002;
        }
        WM_SETFOCUS => {
            if let Some(state) = operation_prompt_state_mut(parent) {
                if state.ready && (state.details || GetForegroundWindow() != parent) {
                    speak_control_text(state.owner, hwnd);
                }
            } else if GetForegroundWindow() == parent {
                // The screen reader announces the focused button itself.
            } else if let Some(state) = input_dialog_state_mut(parent) {
                speak_control_text(state.owner, hwnd);
            } else if let Some(state) = search_dialog_state_mut(parent) {
                speak_control_text(state.owner, hwnd);
            } else if let Some(state) = network_dialog_state_mut(parent) {
                speak_control_text(state.owner, hwnd);
            } else if let Some(state) = discovery_dialog_state_mut(parent) {
                speak_control_text(state.owner, hwnd);
            }
        }
        WM_KEYDOWN if wparam as u32 == 0x09 => {
            SendMessageW(
                parent,
                WM_DIALOG_NAVIGATE,
                if shift_pressed() { 1 } else { 0 },
                hwnd as LPARAM,
            );
            return 0;
        }
        WM_KEYDOWN if wparam as u32 == 0x0D => {
            let id = GetDlgCtrlID(hwnd);
            SendMessageW(parent, WM_COMMAND, id as WPARAM, hwnd as LPARAM);
            return 0;
        }
        WM_KEYDOWN if wparam as u32 == 0x1B => {
            SendMessageW(
                parent,
                WM_COMMAND,
                ID_DIALOG_CANCEL as WPARAM,
                hwnd as LPARAM,
            );
            return 0;
        }
        WM_NCDESTROY => {
            RemoveWindowSubclass(hwnd, Some(dialog_button_subclass_proc), subclass_id);
        }
        _ => {}
    }
    DefSubclassProc(hwnd, msg, wparam, lparam)
}

unsafe extern "system" fn progress_button_subclass_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
    subclass_id: usize,
    _ref_data: usize,
) -> LRESULT {
    match msg {
        WM_GETDLGCODE => {
            return DefSubclassProc(hwnd, msg, wparam, lparam) | 0x0003;
        }
        WM_SETFOCUS => {
            let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
            if let Some(state) = progress_dialog_state_mut(parent) {
                speak_control_text(state.owner, hwnd);
            }
        }
        WM_KEYDOWN if wparam as u32 == 0x09 => {
            let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
            SendMessageW(
                parent,
                WM_DIALOG_NAVIGATE,
                if shift_pressed() { 1 } else { 0 },
                hwnd as LPARAM,
            );
            return 0;
        }
        WM_KEYDOWN if matches!(wparam as u32, 0x26 | 0x28) => {
            let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
            let direction = if wparam as u32 == 0x26 { 0 } else { 1 };
            SendMessageW(parent, WM_PROGRESS_NAVIGATE, direction as WPARAM, 0);
            return 0;
        }
        WM_KEYDOWN if wparam as u32 == 0x0D => {
            let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
            SendMessageW(
                parent,
                WM_COMMAND,
                ID_DIALOG_CANCEL as WPARAM,
                hwnd as LPARAM,
            );
            return 0;
        }
        WM_KEYDOWN if wparam as u32 == 0x1B => {
            let parent = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
            SendMessageW(
                parent,
                WM_COMMAND,
                ID_DIALOG_CANCEL as WPARAM,
                hwnd as LPARAM,
            );
            return 0;
        }
        WM_NCDESTROY => {
            RemoveWindowSubclass(hwnd, Some(progress_button_subclass_proc), subclass_id);
        }
        _ => {}
    }
    DefSubclassProc(hwnd, msg, wparam, lparam)
}

unsafe fn speak_progress_line(owner: HWND, lines: &[String], index: usize) {
    if let Some(line) = lines.get(index) {
        if let Some(app) = numbered_choices::owner_app(owner) {
            app.nvda.speak(line);
        }
    }
}

unsafe fn speak_dialog_list_selection(owner: HWND, list_hwnd: HWND, lines: &[String]) {
    let window = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(list_hwnd);
    if GetForegroundWindow() == window && operation_prompt_state_mut(window).is_none() {
        return;
    }
    let index = SendMessageW(list_hwnd, LB_GETCURSEL, 0, 0);
    if index >= 0 {
        if let Some(line) = lines.get(index as usize) {
            if let Some(app) = app_state_mut(GetAncestor(owner, GA_ROOTOWNER)) {
                app.nvda.speak(line);
            }
        }
    }
}

unsafe fn speak_control_text(owner: HWND, control_hwnd: HWND) {
    let text = command_context::clean_caption(&read_window_text(control_hwnd));
    if text.is_empty() {
        return;
    }
    if let Some(app) = numbered_choices::owner_app(owner) {
        app.nvda.speak(&text);
    }
}

unsafe fn focus_in_order(order: &[HWND], current: HWND, previous: bool) -> bool {
    if order.is_empty() {
        return false;
    }
    let current_index = order.iter().position(|hwnd| *hwnd == current).unwrap_or(0);
    let next_index = if previous {
        current_index.checked_sub(1).unwrap_or(order.len() - 1)
    } else {
        (current_index + 1) % order.len()
    };
    let next = order[next_index];
    if next.is_null() {
        false
    } else {
        SetFocus(next);
        true
    }
}

unsafe fn set_radio_checked(control: HWND, checked: bool) {
    SendMessageW(
        control,
        BM_SETCHECK,
        if checked { BST_CHECKED } else { 0 },
        0,
    );
}

unsafe fn is_button_checked(control: HWND) -> bool {
    SendMessageW(control, BM_GETCHECK, 0, 0) as usize == BST_CHECKED
}

unsafe fn selected_network_protocol(state: &NetworkDialogState) -> NetworkProtocol {
    let selected = SendMessageW(state.protocol_hwnd, CB_GETCURSEL, 0, 0);
    if selected >= 0 {
        NetworkProtocol::ALL
            .get(selected as usize)
            .copied()
            .unwrap_or_default()
    } else {
        NetworkProtocol::default()
    }
}

unsafe fn network_dialog_focus_order(state: &NetworkDialogState) -> Vec<HWND> {
    let mut order = Vec::with_capacity(12);
    order.push(state.info_hwnd);
    order.push(state.protocol_hwnd);
    order.push(state.host_hwnd);
    order.push(state.username_hwnd);
    order.push(state.password_hwnd);
    order.push(state.anonymous_hwnd);
    if selected_network_protocol(state) == NetworkProtocol::Sftp {
        order.push(state.ssh_key_hwnd);
        order.push(state.ssh_key_browse_hwnd);
    }
    order.push(state.directory_hwnd);
    order.push(state.display_name_hwnd);
    order.push(state.ok_hwnd);
    order.push(state.cancel_hwnd);
    order
}

unsafe fn update_network_dialog_state(hwnd: HWND) {
    let Some(state) = network_dialog_state_mut(hwnd) else {
        return;
    };
    let show_ssh_key = selected_network_protocol(state) == NetworkProtocol::Sftp;
    let visibility = if show_ssh_key { SW_SHOW } else { SW_HIDE };
    for control in [
        state.ssh_key_label_hwnd,
        state.ssh_key_hwnd,
        state.ssh_key_browse_hwnd,
    ] {
        if !control.is_null() {
            ShowWindow(control, visibility);
            EnableWindow(control, if show_ssh_key { 1 } else { 0 });
        }
    }
    if !show_ssh_key {
        let focused = GetFocus();
        if focused == state.ssh_key_hwnd || focused == state.ssh_key_browse_hwnd {
            SetFocus(state.directory_hwnd);
        }
    }
}

fn is_permission_checkbox_id(id: i32) -> bool {
    matches!(
        id,
        ID_PERM_OWNER_READ
            | ID_PERM_OWNER_WRITE
            | ID_PERM_OWNER_EXECUTE
            | ID_PERM_GROUP_READ
            | ID_PERM_GROUP_WRITE
            | ID_PERM_GROUP_EXECUTE
            | ID_PERM_OTHER_READ
            | ID_PERM_OTHER_WRITE
            | ID_PERM_OTHER_EXECUTE
    )
}

unsafe fn sftp_permissions_dialog_focus_order(state: &SftpPermissionsDialogState) -> Vec<HWND> {
    let mut order = Vec::with_capacity(15);
    order.push(state.info_hwnd);
    order.push(state.mode_hwnd);
    order.extend(state.permission_hwnds.iter().copied());
    order.push(state.owner_hwnd);
    order.push(state.recursive_hwnd);
    order.push(state.ok_hwnd);
    order.push(state.cancel_hwnd);
    order
}

// The boxes set all rights at once, so ticking one for the group alone would lock the owner out.
const OWNER_WOULD_LOSE_READ: &str = "Właściciel straciłby odczyt. Zaznacz też prawa właściciela albo wpisz tryb cyframi.";

// Read, write and execute for the owner, the group and others.
fn permissions_in_mode(mode: &str) -> [bool; 9] {
    let bits = normalize_unix_mode_input(mode)
        .ok()
        .flatten()
        .and_then(|mode| u32::from_str_radix(&mode, 8).ok())
        .unwrap_or(0);
    std::array::from_fn(|index| bits & (0o400 >> index) != 0)
}

// Keep the special digit already typed. No rights at all means no change of mode;
// removing every right needs a typed 000.
fn mode_for_permissions(permissions: [bool; 9], typed: &str) -> String {
    let typed = normalize_unix_mode_input(typed).ok().flatten().unwrap_or_default();
    let special = typed.chars().next().filter(|_| typed.len() == 4).unwrap_or('0');
    let bits = permissions.iter().fold(0, |bits, &on| bits << 1 | u32::from(on));
    if bits == 0 && special == '0' {
        String::new()
    } else {
        format!("{special}{bits:03o}")
    }
}

unsafe fn update_permission_mode(state: &SftpPermissionsDialogState) {
    let permissions = state.permission_hwnds.map(|control| is_button_checked(control));
    let mode = mode_for_permissions(permissions, &read_window_text(state.mode_hwnd));
    SetWindowTextW(state.mode_hwnd, wide(&mode).as_ptr());
    if let Some(app) = app_state_mut(state.owner) {
        app.nvda.speak(&if mode.is_empty() {
            "tryb pusty, uprawnienia bez zmian".to_owned()
        } else {
            format!("tryb uprawnień {mode}")
        });
    }
}

unsafe fn show_typed_permissions(state: &SftpPermissionsDialogState) {
    let permissions = permissions_in_mode(&read_window_text(state.mode_hwnd));
    for (control, on) in state.permission_hwnds.into_iter().zip(permissions) {
        if is_button_checked(control) != on {
            set_radio_checked(control, on);
        }
    }
}

unsafe extern "system" fn progress_dialog_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut ProgressDialogState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            let Some(state) = progress_dialog_state_mut(hwnd) else {
                return -1;
            };
            let font = GetStockObject(17) as HFONT;
            let text_height = dialog_list_height(state.lines.len());
            let info_hwnd = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                wide("STATIC").as_ptr(),
                wide("").as_ptr(),
                WS_CHILD | WS_VISIBLE,
                12,
                12,
                500,
                text_height,
                hwnd,
                ID_DIALOG_INFO as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            let action_hwnd = CreateWindowExW(
                0,
                wide("BUTTON").as_ptr(),
                wide("Anuluj").as_ptr(),
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
                416,
                24 + text_height,
                96,
                28,
                hwnd,
                ID_DIALOG_CANCEL as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            SendMessageW(info_hwnd, 0x0030, font as WPARAM, 1);
            SendMessageW(action_hwnd, 0x0030, font as WPARAM, 1);
            if state.options.details_on_request {
                SetWindowTextW(info_hwnd, wide("Strzałki góra i dół odczytują szczegóły.").as_ptr());
            } else {
                set_progress_text(info_hwnd, &state.lines, state.current_line);
            }
            SetWindowSubclass(action_hwnd, Some(progress_button_subclass_proc), 1, 0);
            state.info_hwnd = info_hwnd;
            state.action_hwnd = action_hwnd;
            if !state.options.defer_open {
                SetFocus(action_hwnd);
                speak_control_text(state.owner, action_hwnd);
            }
            0
        }
        WM_SETFOCUS => {
            if let Some(state) = progress_dialog_state_mut(hwnd)
                && state.options.details_on_request && !state.action_hwnd.is_null() && !state.done
                && windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled(state.action_hwnd) != 0
            {
                SetFocus(state.action_hwnd);
            }
            0
        }
        windows_sys::Win32::UI::WindowsAndMessaging::WM_TIMER if wparam == PROGRESS_SHOW_TIMER => {
            KillTimer(hwnd, PROGRESS_SHOW_TIMER);
            if let Some(state) = progress_dialog_state_mut(hwnd) && state.running {
                // A slow device can finish checking after the user has left the application.
                if GetForegroundWindow() == state.owner {
                    ShowWindow(hwnd, SW_SHOW);
                    SetFocus(state.action_hwnd);
                } else {
                    ShowWindow(hwnd, windows_sys::Win32::UI::WindowsAndMessaging::SW_SHOWNOACTIVATE);
                }
            }
            0
        }
        WM_DIALOG_NAVIGATE => {
            let Some(state) = progress_dialog_state_mut(hwnd) else {
                return 0;
            };
            if !state.action_hwnd.is_null() {
                SetFocus(state.action_hwnd);
                speak_control_text(state.owner, state.action_hwnd);
            }
            0
        }
        WM_PROGRESS_NAVIGATE => {
            let Some(state) = progress_dialog_state_mut(hwnd) else {
                return 0;
            };
            if state.lines.is_empty() {
                return 0;
            }
            if wparam == 0 {
                state.current_line = state.current_line.saturating_sub(1);
            } else {
                state.current_line =
                    (state.current_line + 1).min(state.lines.len().saturating_sub(1));
            }
            if !state.info_hwnd.is_null() {
                if state.options.details_on_request {
                    SetWindowTextW(state.info_hwnd, wide(&state.lines[state.current_line]).as_ptr());
                } else {
                    set_progress_text(state.info_hwnd, &state.lines, state.current_line);
                }
            }
            speak_progress_line(state.owner, &state.lines, state.current_line);
            0
        }
        WM_KEYDOWN if matches!(wparam as u32, 0x26 | 0x28) => {
            SendMessageW(hwnd, WM_PROGRESS_NAVIGATE, usize::from(wparam == 0x28), 0)
        }
        WM_COMMAND => {
            let id = loword(wparam as u32) as i32;
            if id == ID_DIALOG_CANCEL || id == ID_DIALOG_OK {
                if let Some(state) = progress_dialog_state_mut(hwnd) {
                    if state.running {
                        state.cancel_flag.store(true, Ordering::Relaxed);
                        SetWindowTextW(state.action_hwnd, wide("Anulowanie...").as_ptr());
                        EnableWindow(state.action_hwnd, 0);
                    } else {
                        DestroyWindow(hwnd);
                    }
                    return 0;
                }
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CLOSE => {
            if let Some(state) = progress_dialog_state_mut(hwnd) {
                if state.running {
                    state.cancel_flag.store(true, Ordering::Relaxed);
                    SetWindowTextW(state.action_hwnd, wide("Anulowanie...").as_ptr());
                    EnableWindow(state.action_hwnd, 0);
                    return 0;
                }
            }
            DestroyWindow(hwnd);
            0
        }
        WM_PROGRESS_EVENT => {
            let Some(state) = progress_dialog_state_mut(hwnd) else {
                return 0;
            };
            while let Ok(event) = state.receiver.try_recv() {
                match event {
                    ProgressEvent::Measured(_, _) | ProgressEvent::Update(_) => {
                        let (lines, value) = match event {
                            ProgressEvent::Measured(lines, value) => (lines, value),
                            ProgressEvent::Update(lines) => (lines, None),
                            _ => unreachable!(),
                        };
                        if let Some(percent) = value.and_then(|percent| {
                            state.spoken_progress.observe(percent, Instant::now())
                        }) && let Some(app) = app_state_mut(state.owner)
                        {
                            app.nvda
                                .speak_non_interrupting(&format!("{percent} procent"));
                        }
                        state.lines = lines;
                        state.current_line =
                            state.current_line.min(state.lines.len().saturating_sub(1));
                        // Win32 exposes static dialog text to screen readers when focus enters.
                        if !state.options.details_on_request && !state.info_hwnd.is_null() {
                            set_progress_text(state.info_hwnd, &state.lines, state.current_line);
                        }
                    }
                    ProgressEvent::DownloadMark { destination, answer } => {
                        let hidden = state.options.defer_open && IsWindowVisible(hwnd) == 0;
                        if hidden {
                            KillTimer(hwnd, PROGRESS_SHOW_TIMER);
                        }
                        let nvda = app_state_mut(state.owner).map(|app| &app.nvda);
                        let accepted = show_choice_prompt(hwnd, "Oznaczenie pobrania z Internetu",
                            vec![
                                format!("Plik docelowy: {}", destination.display()),
                                "Dysk docelowy nie zapisze oznaczenia pobrania z Internetu. Windows może nie ostrzec przed otwarciem pliku.".into(),
                                "Treść pliku pozostanie taka sama. Po przeniesieniu nie będzie można cofnąć tej operacji w programie. Kontynuować?".into(),
                            ],
                            vec![
                                DialogButton { id: ID_DIALOG_CANCEL, label: "&Anuluj", is_default: true },
                                DialogButton { id: ID_DIALOG_YES, label: "&Kontynuuj bez oznaczenia", is_default: false },
                            ], nvda) == ID_DIALOG_YES;
                        let _ = answer.send(accepted);
                        if !hidden {
                            SetFocus(state.action_hwnd);
                        } else if accepted && SetTimer(hwnd, PROGRESS_SHOW_TIMER, PROGRESS_OPEN_DELAY_MS, None) == 0 {
                            ShowWindow(hwnd, SW_SHOW);
                            SetFocus(state.action_hwnd);
                        }
                    }
                    ProgressEvent::FileProblem { message, answer } => {
                        let hidden = state.options.defer_open && IsWindowVisible(hwnd) == 0;
                        if hidden { KillTimer(hwnd, PROGRESS_SHOW_TIMER); }
                        let nvda = app_state_mut(state.owner).map(|app| &app.nvda);
                        let skip = show_choice_prompt(hwnd, "Nie udało się przenieść pliku",
                            vec![message, "Pominięty plik pozostanie w źródle. Możesz kontynuować z pozostałymi plikami.".into()],
                            vec![
                                DialogButton { id: ID_DIALOG_SKIP, label: "&Pomiń plik i kontynuuj", is_default: true },
                                DialogButton { id: ID_DIALOG_CANCEL, label: "P&rzerwij operację", is_default: false },
                            ], nvda) == ID_DIALOG_SKIP;
                        let _ = answer.send(skip);
                        if !hidden { SetFocus(state.action_hwnd); }
                        else if skip && SetTimer(hwnd, PROGRESS_SHOW_TIMER, PROGRESS_OPEN_DELAY_MS, None) == 0 {
                            ShowWindow(hwnd, SW_SHOW);
                            SetFocus(state.action_hwnd);
                        }
                    }
                    ProgressEvent::Conflict { destination, can_keep_both, backup, details, answers } => {
                        let for_all = answers.lock().unwrap_or_else(std::sync::PoisonError::into_inner).for_all(can_keep_both, backup);
                        if let Some(choice) = for_all {
                            let _ = state.conflict_response_sender.send(choice);
                            continue;
                        }
                        let hidden = state.options.defer_open && IsWindowVisible(hwnd) == 0;
                        if hidden {
                            KillTimer(hwnd, PROGRESS_SHOW_TIMER);
                        }
                        let nvda = app_state_mut(state.owner).map(|app| &app.nvda);
                        let (choice, apply_to_all) = choose_transfer_conflict(hwnd, &destination, can_keep_both, backup, details, nvda);
                        if apply_to_all {
                            answers.lock().unwrap_or_else(std::sync::PoisonError::into_inner)
                                .remember_for_all(ConflictPolicy { choice, backup });
                        }
                        let _ = state.conflict_response_sender.send(choice);
                        if !hidden {
                            SetFocus(state.action_hwnd);
                        } else if !matches!(choice, ConflictChoice::Cancel)
                            && SetTimer(hwnd, PROGRESS_SHOW_TIMER, PROGRESS_OPEN_DELAY_MS, None) == 0
                        {
                            ShowWindow(hwnd, SW_SHOW);
                            SetFocus(state.action_hwnd);
                        }
                    }
                    ProgressEvent::Finished {
                        lines,
                        speech,
                        outcome,
                    } => {
                        if state.options.defer_open {
                            KillTimer(hwnd, PROGRESS_SHOW_TIMER);
                        }
                        let should_auto_close = (state.options.auto_close_on_success && outcome == WorkerOutcome::Success)
                            || (state.options.auto_close_on_cancel && outcome == WorkerOutcome::Canceled);
                        let should_auto_close_retryable = state.options.closes_for_sftp_retry(&outcome);
                        let speech = error_text::for_display(speech);
                        state.lines = lines.into_iter().map(error_text::for_display).collect();
                        state.running = false;
                        state.current_line =
                            state.current_line.min(state.lines.len().saturating_sub(1));
                        if let Ok(mut shared_outcome) = state.shared_outcome.lock() {
                            *shared_outcome = outcome;
                        }
                        if should_auto_close || should_auto_close_retryable {
                            let owner = state.owner;
                            state.done = true;
                            EnableWindow(owner, 1);
                            DestroyWindow(hwnd);
                            if !should_auto_close_retryable && !speech.is_empty() {
                                if let Some(app) = numbered_choices::owner_app(owner) {
                                    app.nvda.speak(&speech);
                                    app.keep_result_speech(&speech);
                                }
                            }
                            return 0;
                        }
                        if !state.info_hwnd.is_null() {
                            if state.options.details_on_request {
                                SetWindowTextW(state.info_hwnd, wide(&speech).as_ptr());
                            } else {
                                set_progress_text(state.info_hwnd, &state.lines, state.current_line);
                            }
                        }
                        SetWindowTextW(state.action_hwnd, wide("Zamknij").as_ptr());
                        EnableWindow(state.action_hwnd, 1);
                        if state.options.defer_open {
                            ShowWindow(hwnd, SW_SHOW);
                        }
                        SetFocus(state.action_hwnd);
                        if let Some(app) = numbered_choices::owner_app(state.owner) {
                            app.nvda.speak(&format!("{speech}. Zamknij, przycisk"));
                        }
                    }
                }
            }
            0
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            let hdc = wparam as HDC;
            SetTextColor(hdc, YELLOW);
            SetBkColor(hdc, BLACK);
            if msg == WM_CTLCOLORSTATIC {
                SetBkMode(hdc, TRANSPARENT as i32);
            }
            GetStockObject(4) as LRESULT
        }
        WM_DESTROY => {
            if let Some(state) = progress_dialog_state_mut(hwnd) {
                state.done = true;
            }
            0
        }
        WM_NCDESTROY => {
            let ptr = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as *mut ProgressDialogState;
            if !ptr.is_null() {
                let _ = Box::from_raw(ptr);
                SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

fn prompt_focus_target(buttons: &[HWND], info: HWND, remembered: HWND, initial: HWND) -> HWND {
    if !remembered.is_null() && (buttons.contains(&remembered) || remembered == info) {
        remembered
    } else {
        initial
    }
}

#[test]
fn prompt_focus_returns_to_selected_action_after_reactivation() {
    let a = 1usize as HWND;
    let b = 2usize as HWND;
    let info = 3usize as HWND;
    assert_eq!(prompt_focus_target(&[a, b], null_mut(), b, a), b);
    assert_eq!(prompt_focus_target(&[a, b], null_mut(), info, a), a);
    assert_eq!(prompt_focus_target(&[a, b], info, null_mut(), info), info);
    assert_eq!(prompt_focus_target(&[a, b], info, info, a), info);
}

unsafe extern "system" fn operation_prompt_dialog_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create =
                lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW;
            let ptr = (*create).lpCreateParams as *mut OperationPromptState;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, ptr as isize);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CREATE => {
            let Some(state) = operation_prompt_state_mut(hwnd) else {
                return -1;
            };

            let font = GetStockObject(17) as HFONT;
            let content_width = operation_prompt_content_width(&state.buttons);
            if state.details {
                let info = CreateWindowExW(
                    WS_EX_CLIENTEDGE,
                    wide("LISTBOX").as_ptr(),
                    wide("").as_ptr(),
                    WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | LBS_NOTIFY as u32,
                    12, 12, content_width, state.content_height,
                    hwnd, ID_DIALOG_INFO as HMENU, GetModuleHandleW(null()), null_mut(),
                );
                if info.is_null() {
                    return -1;
                }
                SendMessageW(info, 0x0030, font as WPARAM, 1);
                populate_listbox_lines(info, &state.lines);
                SetWindowSubclass(
                    info,
                    Some(dialog_listbox_subclass_proc),
                    3,
                    pack_dialog_button_ids(ID_DIALOG_OK, ID_DIALOG_OK),
                );
                state.info_hwnd = info;
            } else {
                const SS_NOPREFIX: u32 = 0x0080;
                let question = wide(&state.lines.join("\r\n"));
                let info = CreateWindowExW(
                    0, wide("STATIC").as_ptr(), question.as_ptr(), WS_CHILD | WS_VISIBLE | SS_NOPREFIX,
                    12, 12, content_width, state.content_height,
                    hwnd, ID_DIALOG_INFO as HMENU, GetModuleHandleW(null()), null_mut(),
                );
                if info.is_null() {
                    return -1;
                }
                SendMessageW(info, 0x0030, font as WPARAM, 1);
            }

            let mut button_left = 12 + content_width - operation_prompt_buttons_width(&state.buttons);
            let button_top = 24 + state.content_height;
            let mut button_hwnds = Vec::with_capacity(state.buttons.len());

            for (index, button) in state.buttons.iter().enumerate() {
                let button_width = operation_prompt_button_width(button);
                let label = if state.buttons.len() > 1 && index < 9 {
                    format!("{}, {}", button.label, index + 1)
                } else {
                    button.label.to_owned()
                };
                let style = if button.is_default {
                    BS_DEFPUSHBUTTON as u32
                } else {
                    BS_PUSHBUTTON as u32
                };
                let control = CreateWindowExW(
                    0,
                    wide("BUTTON").as_ptr(),
                    wide(&label).as_ptr(),
                    WS_CHILD | WS_VISIBLE | WS_TABSTOP | style,
                    button_left,
                    button_top,
                    button_width,
                    28,
                    hwnd,
                    button.id as HMENU,
                    GetModuleHandleW(null()),
                    null_mut(),
                );
                SendMessageW(control, 0x0030, font as WPARAM, 1);
                if control.is_null() {
                    return -1;
                }
                SetWindowSubclass(control, Some(dialog_button_subclass_proc), 6 + index, 0);
                button_hwnds.push(control);
                button_left += button_width + 12;
            }
            state.button_hwnds = button_hwnds;
            0
        }
        windows_sys::Win32::UI::WindowsAndMessaging::WM_ACTIVATE => {
            if loword(wparam as u32) == 0 {
                if let Some(state) = operation_prompt_state_mut(hwnd) {
                    let current = GetFocus();
                    if state.button_hwnds.contains(&current) || current == state.info_hwnd && !current.is_null() {
                        state.return_focus = current;
                    }
                }
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_SETFOCUS => {
            if let Some(state) = operation_prompt_state_mut(hwnd)
                && state.ready && !state.done
            {
                let initial = if state.details { state.info_hwnd } else {
                    let i = state.buttons.iter().position(|b| b.is_default).unwrap_or(0);
                    state.button_hwnds.get(i).copied().unwrap_or(null_mut())
                };
                let focus = prompt_focus_target(&state.button_hwnds, state.info_hwnd, state.return_focus, initial);
                if !focus.is_null() { SetFocus(focus); }
            }
            0
        }
        WM_DIALOG_NAVIGATE => {
            let Some(state) = operation_prompt_state_mut(hwnd) else {
                return 0;
            };
            state.chosen_number = None;
            state.navigate(lparam as HWND, wparam != 0);
            0
        }
        WM_COMMAND => {
            let id = loword(wparam as u32) as i32;
            let code = hiword(wparam as u32);
            if id == ID_DIALOG_INFO && code == LBN_SELCHANGE as u16 {
                if let Some(state) = operation_prompt_state_mut(hwnd) {
                    state.chosen_number = None;
                    speak_dialog_list_selection(state.owner, lparam as HWND, &state.lines);
                    return 0;
                }
            }
            if let Some(state) = operation_prompt_state_mut(hwnd) {
                if state.buttons.iter().any(|button| button.id == id) {
                    state.result = id;
                    DestroyWindow(hwnd);
                    return 0;
                }
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_CLOSE => {
            if let Some(state) = operation_prompt_state_mut(hwnd) {
                state.result = ID_DIALOG_CANCEL;
            }
            DestroyWindow(hwnd);
            0
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            let hdc = wparam as HDC;
            SetTextColor(hdc, YELLOW);
            SetBkColor(hdc, BLACK);
            if msg == WM_CTLCOLORSTATIC {
                SetBkMode(hdc, TRANSPARENT as i32);
            }
            GetStockObject(4) as LRESULT
        }
        WM_DESTROY => {
            if let Some(state) = operation_prompt_state_mut(hwnd) {
                state.done = true;
            }
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe fn show_input_dialog(
    owner: HWND,
    title: &str,
    prompt: &str,
    initial: &str,
    nvda: Option<&NvdaController>,
) -> Option<String> {
    show_input_dialog_with_labels(
        owner,
        InputDialogLabels {
            title,
            field: prompt,
            instructions: None,
            accept: "OK",
            cancel: "Anuluj",
        },
        initial,
        nvda,
    )
}

struct InputDialogLabels<'a> {
    title: &'a str,
    field: &'a str,
    instructions: Option<&'a str>,
    accept: &'static str,
    cancel: &'static str,
}

const NAME_TAKEN: &str = "Plik lub folder o tej nazwie już istnieje. Podaj inną nazwę.";

const RENAME_DIALOG: InputDialogLabels<'static> = InputDialogLabels {
    title: "Zmiana nazwy",
    field: "Nowa nazwa",
    instructions: Some("Kursor jest na początku nazwy. Możesz dopisać tekst. Ctrl+A zaznacza całość wraz z rozszerzeniem."),
    accept: "&Zmień nazwę",
    cancel: "&Anuluj",
};

const NEW_FOLDER_DIALOG: InputDialogLabels<'static> = InputDialogLabels {
    title: "Nowy folder",
    field: "Nazwa folderu",
    instructions: None,
    accept: "&Utwórz folder",
    cancel: "&Anuluj",
};

unsafe fn show_input_dialog_with_labels(
    owner: HWND,
    labels: InputDialogLabels<'_>,
    initial: &str,
    nvda: Option<&NvdaController>,
) -> Option<String> {
    run_input_dialog(owner, labels, initial, nvda, false, false, None)
}

// Ask again and say why the previous entry was not accepted.
unsafe fn show_input_dialog_again(
    owner: HWND,
    labels: InputDialogLabels<'_>,
    initial: &str,
    nvda: Option<&NvdaController>,
    reason: Option<&str>,
) -> Option<String> {
    run_input_dialog(owner, labels, initial, nvda, false, false, reason)
}

unsafe fn show_password_dialog(
    owner: HWND,
    title: &str,
    field: &str,
    nvda: Option<&NvdaController>,
    reason: Option<&str>,
) -> Option<String> {
    let labels = InputDialogLabels { title, field, instructions: None, accept: "OK", cancel: "Anuluj" };
    run_input_dialog(owner, labels, "", nvda, false, true, reason)
}

unsafe fn show_rename_dialog(
    owner: HWND,
    name: &str,
    nvda: Option<&NvdaController>,
) -> Option<String> {
    run_input_dialog(owner, RENAME_DIALOG, name, nvda, true, false, None)
}

unsafe fn run_input_dialog(
    owner: HWND,
    labels: InputDialogLabels<'_>,
    initial: &str,
    nvda: Option<&NvdaController>,
    preserve_name: bool,
    password: bool,
    reason: Option<&str>,
) -> Option<String> {
    let mut prompt_lines = match labels.instructions {
        Some(text) => dialog_lines(text),
        None => vec![format!("Uzupełnij pole {}.", labels.field.trim().trim_end_matches(':'))],
    };
    prompt_lines.splice(..0, reason.map(str::to_owned));
    let mut state = Box::new(InputDialogState {
        owner,
        password,
        preserve_name,
        prompt: labels.field.to_string(),
        prompt_lines,
        accept_label: labels.accept,
        cancel_label: labels.cancel,
        initial: initial.to_string(),
        result: None,
        done: false,
        accepted: false,
        prompt_hwnd: null_mut(),
        edit_hwnd: null_mut(),
        ok_hwnd: null_mut(),
        cancel_hwnd: null_mut(),
    });

    let ptr = &mut *state as *mut InputDialogState;
    EnableWindow(owner, 0);
    // The edit itself exposes the full value on focus. Do not speak over it.
    if let Some(nvda) = nvda.filter(|_| !preserve_name && reason.is_none()) {
        let guidance = labels.instructions.unwrap_or(labels.field);
        nvda.speak_non_interrupting(&format!("{}, {guidance}", labels.title));
    }
    let prompt_height = dialog_list_height(state.prompt_lines.len());
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(INPUT_DIALOG_CLASS).as_ptr(),
        wide(labels.title).as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        400,
        128 + prompt_height,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        ptr as _,
    );

    if hwnd.is_null() {
        EnableWindow(owner, 1);
        return None;
    }

    SetFocus(state.edit_hwnd);
    // NVDA drops pending speech when a window opens.
    if let (Some(nvda), Some(reason)) = (nvda, reason) {
        nvda.speak_non_interrupting(reason);
    }
    let mut message: MSG = std::mem::zeroed();
    while !state.done && GetMessageW(&mut message, null_mut(), 0, 0) > 0 {
        if message.message == WM_KEYDOWN {
            let focused = GetFocus();
            if message.wParam as u32 == 0x09 {
                let order = [
                    state.prompt_hwnd,
                    state.edit_hwnd,
                    state.ok_hwnd,
                    state.cancel_hwnd,
                ];
                focus_in_order(&order, focused, shift_pressed());
                continue;
            }
            if message.wParam as u32 == 0x0D {
                press_enter(hwnd, focused, ID_DIALOG_OK);
                continue;
            }
            if message.wParam as u32 == 0x1B {
                SendMessageW(
                    hwnd,
                    WM_COMMAND,
                    ID_DIALOG_CANCEL as WPARAM,
                    state.cancel_hwnd as LPARAM,
                );
                continue;
            }
        }
        if IsDialogMessageW(hwnd, &mut message) == 0 {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    EnableWindow(owner, 1);
    if let Some(app) = app_state_mut(owner) {
        SetFocus(app.panels[app.active_panel].list_hwnd);
    } else {
        SetFocus(owner);
    }
    if state.accepted {
        state.result.take()
    } else {
        None
    }
}

unsafe fn show_search_dialog(
    owner: HWND,
    nvda: Option<&NvdaController>,
    roots: &[PathBuf],
    initial: &str,
    recursive: &mut bool,
    reason: Option<&str>,
) -> Option<SearchDialogResult> {
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_DOWN;

    let title = "Wyszukiwanie";
    let mut state = Box::new(SearchDialogState {
        owner,
        recursive: *recursive,
        initial: initial.to_owned(),
        result: None,
        done: false,
        prompt_lines: vec![
            search_pattern::HINT.to_owned(),
            "Tab przechodzi do opcji Szukaj w podkatalogach. Spacja zmienia opcję, Enter rozpoczyna wyszukiwanie. Strzałka w dół w polu wyszukiwania pokazuje ostatnie frazy.".to_owned(),
            "Alt+H otwiera historię fraz. Alt+W otwiera zapisane wyszukiwania.".to_owned(),
            "Alt+Z zmienia zakres wyszukiwania.".to_owned(),
        ],
        ..Default::default()
    });
    if roots.is_empty() {
        state.prompt_lines.push("Wybierz Zakres, aby dodać folder lub dysk.".to_owned());
    }
    state.prompt_lines.splice(..0, reason.map(str::to_owned));
    state.prompt_lines.extend(
        roots.iter().map(|root| format!("Szukaj w folderze {}", root.display())),
    );

    let ptr = &mut *state as *mut SearchDialogState;
    EnableWindow(owner, 0);
    if let Some(nvda) = nvda.filter(|_| reason.is_none()) {
        nvda.speak_non_interrupting(&format!("{title}, pole edycji. Strzałka w dół pokazuje historię fraz."));
    }
    let prompt_height = dialog_list_height(state.prompt_lines.len());
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(SEARCH_DIALOG_CLASS).as_ptr(),
        wide(title).as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        552,
        164 + prompt_height,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        ptr as _,
    );

    if hwnd.is_null() {
        EnableWindow(owner, 1);
        return None;
    }
    if let (Some(nvda), Some(reason)) = (nvda, reason) {
        nvda.speak_non_interrupting(reason);
    }

    let mut message: MSG = std::mem::zeroed();
    while !state.done && GetMessageW(&mut message, null_mut(), 0, 0) > 0 {
        if message.message == windows_sys::Win32::UI::WindowsAndMessaging::WM_SYSKEYDOWN
            && GetKeyState(i32::from(VK_LMENU)) < 0
            && !ctrl_pressed()
        {
            let command = match message.wParam as u8 {
                b'Z' => Some(ID_DIALOG_SEARCH_SCOPE),
                b'H' => Some(ID_DIALOG_SEARCH_HISTORY),
                b'W' => Some(ID_DIALOG_SAVED_SEARCHES),
                _ => None,
            };
            if let Some(command) = command {
                SendMessageW(hwnd, WM_COMMAND, command as WPARAM, 0);
                continue;
            }
        }
        if message.message == WM_KEYDOWN {
            let focused = GetFocus();
            if message.wParam as u32 == 0x09 {
                state.move_focus(focused, shift_pressed());
                continue;
            }
            if message.wParam as u16 == VK_DOWN
                && focused == state.edit_hwnd
                && panel_key_modifiers() == Modifiers::NONE
            {
                SendMessageW(hwnd, WM_COMMAND, ID_DIALOG_SEARCH_HISTORY as WPARAM, 0);
                continue;
            }
            if message.wParam as u32 == 0x0D {
                press_enter(hwnd, focused, ID_DIALOG_SEARCH_LOCAL);
                continue;
            }
            if message.wParam as u32 == 0x1B {
                SendMessageW(
                    hwnd,
                    WM_COMMAND,
                    ID_DIALOG_CANCEL as WPARAM,
                    state.cancel_hwnd as LPARAM,
                );
                continue;
            }
        }
        if IsDialogMessageW(hwnd, &mut message) == 0 {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    EnableWindow(owner, 1);
    if let Some(app) = app_state_mut(owner) {
        SetFocus(app.panels[app.active_panel].list_hwnd);
    } else {
        SetFocus(owner);
    }
    *recursive = state.recursive;
    state.result.take()
}

unsafe fn show_network_connection_dialog(
    owner: HWND,
    title: &str,
    accept_label: &'static str,
    initial: Option<NetworkResource>,
    taken: Vec<String>,
) -> Option<NetworkResource> {
    let initial = initial.unwrap_or_default();
    let mut state = Box::new(NetworkDialogState {
        owner,
        accept_label,
        taken,
        dropdown_selection: None,
        initial,
        result: None,
        done: false,
        accepted: false,
        prompt_lines: vec![
            "Wybierz typ serwera i uzupełnij dane połączenia.".to_string(),
            "Dane logowania są opcjonalne, jeśli serwer ich nie wymaga.".to_string(),
            "Klucz SSH dotyczy połączeń SFTP.".to_string(),
        ],
        info_hwnd: null_mut(),
        protocol_hwnd: null_mut(),
        host_hwnd: null_mut(),
        username_hwnd: null_mut(),
        password_hwnd: null_mut(),
        ssh_key_label_hwnd: null_mut(),
        ssh_key_hwnd: null_mut(),
        ssh_key_browse_hwnd: null_mut(),
        directory_hwnd: null_mut(),
        display_name_hwnd: null_mut(),
        anonymous_hwnd: null_mut(),
        ok_hwnd: null_mut(),
        cancel_hwnd: null_mut(),
    });

    let ptr = &mut *state as *mut NetworkDialogState;
    EnableWindow(owner, 0);
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(NETWORK_DIALOG_CLASS).as_ptr(),
        wide(title).as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        560,
        420,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        ptr as _,
    );

    if hwnd.is_null() {
        EnableWindow(owner, 1);
        return None;
    }

    let mut message: MSG = std::mem::zeroed();
    while !state.done && GetMessageW(&mut message, null_mut(), 0, 0) > 0 {
        if message.message == WM_KEYDOWN && is_repeated_dialog_action(&message) {
            continue;
        }
        if message.message == WM_KEYDOWN {
            let focused = GetFocus();
            if focused == state.protocol_hwnd
                && close_dropdown(&message, focused, &mut state.dropdown_selection)
            {
                update_network_dialog_state(hwnd);
                continue;
            }
            if message.wParam as u32 == 0x09 {
                let order = network_dialog_focus_order(&state);
                focus_in_order(&order, focused, shift_pressed());
                continue;
            }
            if message.wParam as u32 == 0x0D {
                press_enter(hwnd, focused, ID_DIALOG_OK);
                continue;
            }
            if message.wParam as u32 == 0x1B {
                SendMessageW(
                    hwnd,
                    WM_COMMAND,
                    ID_DIALOG_CANCEL as WPARAM,
                    state.cancel_hwnd as LPARAM,
                );
                continue;
            }
        }
        if IsDialogMessageW(hwnd, &mut message) == 0 {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    EnableWindow(owner, 1);
    if let Some(app) = app_state_mut(owner) {
        SetFocus(app.panels[app.active_panel].list_hwnd);
    } else {
        SetFocus(owner);
    }
    if state.accepted {
        state.result.take()
    } else {
        None
    }
}

unsafe fn show_sftp_permissions_dialog(
    owner: HWND,
    prompt_lines: Vec<String>,
) -> Option<SftpPermissionChange> {
    let mut state = Box::new(SftpPermissionsDialogState {
        owner,
        result: None,
        done: false,
        accepted: false,
        prompt_lines,
        info_hwnd: null_mut(),
        mode_hwnd: null_mut(),
        owner_hwnd: null_mut(),
        recursive_hwnd: null_mut(),
        permission_hwnds: [null_mut(); 9],
        mode_from_boxes: false,
        ok_hwnd: null_mut(),
        cancel_hwnd: null_mut(),
    });

    let ptr = &mut *state as *mut SftpPermissionsDialogState;
    EnableWindow(owner, 0);
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(SFTP_PERMISSIONS_DIALOG_CLASS).as_ptr(),
        wide("Uprawnienia SFTP").as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        560,
        430,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        ptr as _,
    );

    if hwnd.is_null() {
        EnableWindow(owner, 1);
        return None;
    }

    let mut message: MSG = std::mem::zeroed();
    while !state.done && GetMessageW(&mut message, null_mut(), 0, 0) > 0 {
        if message.message == WM_KEYDOWN {
            let focused = GetFocus();
            if message.wParam as u32 == 0x09 {
                let order = sftp_permissions_dialog_focus_order(&state);
                focus_in_order(&order, focused, shift_pressed());
                continue;
            }
            if message.wParam as u32 == 0x0D {
                if state.permission_hwnds.contains(&focused) || focused == state.recursive_hwnd {
                    let checked = !is_button_checked(focused);
                    set_radio_checked(focused, checked);
                    if state.permission_hwnds.contains(&focused) {
                        update_permission_mode(&state);
                    }
                    continue;
                }
                press_enter(hwnd, focused, ID_DIALOG_OK);
                continue;
            }
            if message.wParam as u32 == 0x1B {
                SendMessageW(
                    hwnd,
                    WM_COMMAND,
                    ID_DIALOG_CANCEL as WPARAM,
                    state.cancel_hwnd as LPARAM,
                );
                continue;
            }
        }
        if IsDialogMessageW(hwnd, &mut message) == 0 {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    EnableWindow(owner, 1);
    if let Some(app) = app_state_mut(owner) {
        SetFocus(app.panels[app.active_panel].list_hwnd);
    } else {
        SetFocus(owner);
    }
    if state.accepted {
        state.result.take()
    } else {
        None
    }
}

unsafe fn show_archive_create_dialog(
    owner: HWND,
    base_dir: &Path,
    initial_name: &str,
    single_file_source: bool,
    nvda: Option<&NvdaController>,
) -> Option<ArchiveCreateOptions> {
    let mut state = Box::new(ArchiveCreateDialogState {
        owner,
        base_dir: base_dir.to_path_buf(),
        initial_name: initial_name.to_string(),
        single_file_source,
        dropdown_selection: None,
        result: None,
        done: false,
        accepted: false,
        prompt_lines: vec![
            "Skonfiguruj archiwum lub obraz dysku.".to_string(),
            "Szyfrowanie jest dostępne dla 7z i zip.".to_string(),
            "Rozmiar części podaj jak w 7-Zip, na przykład 100m albo 1g.".to_string(),
        ],
        info_hwnd: null_mut(),
        format_hwnd: null_mut(),
        name_hwnd: null_mut(),
        level_hwnd: null_mut(),
        encrypted_hwnd: null_mut(),
        encryption_hwnd: null_mut(),
        password_hwnd: null_mut(),
        volume_hwnd: null_mut(),
        ok_hwnd: null_mut(),
        cancel_hwnd: null_mut(),
    });

    let ptr = &mut *state as *mut ArchiveCreateDialogState;
    EnableWindow(owner, 0);
    if let Some(nvda) = nvda {
        nvda.speak_non_interrupting("Utwórz archiwum lub obraz dysku");
    }
    let prompt_height = dialog_list_height(state.prompt_lines.len());
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(ARCHIVE_CREATE_DIALOG_CLASS).as_ptr(),
        wide("Utwórz archiwum lub obraz dysku").as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        560,
        350 + prompt_height,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        ptr as _,
    );
    if hwnd.is_null() {
        EnableWindow(owner, 1);
        return None;
    }

    let mut message: MSG = std::mem::zeroed();
    while !state.done && GetMessageW(&mut message, null_mut(), 0, 0) > 0 {
        if message.message == WM_KEYDOWN && is_repeated_dialog_action(&message) {
            continue;
        }
        if message.message == WM_KEYDOWN {
            let focused = GetFocus();
            if [state.format_hwnd, state.level_hwnd, state.encryption_hwnd].contains(&focused)
                && close_dropdown(&message, focused, &mut state.dropdown_selection)
            {
                continue;
            }
            if message.wParam as u32 == 0x09 {
                let order = [
                    state.info_hwnd,
                    state.format_hwnd,
                    state.name_hwnd,
                    state.level_hwnd,
                    state.encrypted_hwnd,
                    state.encryption_hwnd,
                    state.password_hwnd,
                    state.volume_hwnd,
                    state.ok_hwnd,
                    state.cancel_hwnd,
                ];
                focus_in_order(&order, focused, shift_pressed());
                continue;
            }
            if message.wParam as u32 == 0x0D {
                press_enter(hwnd, focused, ID_DIALOG_OK);
                continue;
            }
            if message.wParam as u32 == 0x1B {
                SendMessageW(
                    hwnd,
                    WM_COMMAND,
                    ID_DIALOG_CANCEL as WPARAM,
                    state.cancel_hwnd as LPARAM,
                );
                continue;
            }
        }
        if IsDialogMessageW(hwnd, &mut message) == 0 {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    EnableWindow(owner, 1);
    if let Some(app) = app_state_mut(owner) {
        SetFocus(app.panels[app.active_panel].list_hwnd);
    } else {
        SetFocus(owner);
    }
    if state.accepted {
        state.result.take()
    } else {
        None
    }
}

unsafe fn show_discovery_dialog(
    owner: HWND,
    servers: Vec<DiscoveredServer>,
    nvda: Option<&NvdaController>,
) -> Option<DiscoveredServer> {
    let mut state = Box::new(DiscoveryDialogState {
        owner,
        result: None,
        done: false,
        servers,
        prompt_lines: vec![
            "Wybierz znaleziony serwer do dodania.".to_string(),
            "Lista zawiera host i wykryte protokoły.".to_string(),
        ],
        info_hwnd: null_mut(),
        list_hwnd: null_mut(),
        add_hwnd: null_mut(),
        cancel_hwnd: null_mut(),
    });

    let ptr = &mut *state as *mut DiscoveryDialogState;
    EnableWindow(owner, 0);
    if let Some(nvda) = nvda {
        nvda.speak_non_interrupting("Lista znalezionych serwerów");
    }
    let prompt_height = dialog_list_height(state.prompt_lines.len());
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(DISCOVERY_DIALOG_CLASS).as_ptr(),
        wide("Wyszukiwanie serwerów").as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        500,
        320 + prompt_height,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        ptr as _,
    );

    if hwnd.is_null() {
        EnableWindow(owner, 1);
        return None;
    }

    let mut message: MSG = std::mem::zeroed();
    while !state.done && GetMessageW(&mut message, null_mut(), 0, 0) > 0 {
        if message.message == WM_KEYDOWN && is_repeated_dialog_action(&message) {
            continue;
        }
        if message.message == WM_KEYDOWN {
            let focused = GetFocus();
            if message.wParam as u32 == 0x09 {
                let order = [
                    state.info_hwnd,
                    state.list_hwnd,
                    state.add_hwnd,
                    state.cancel_hwnd,
                ];
                focus_in_order(&order, focused, shift_pressed());
                continue;
            }
            if message.wParam as u32 == 0x1B {
                SendMessageW(
                    hwnd,
                    WM_COMMAND,
                    ID_DIALOG_CANCEL as WPARAM,
                    state.cancel_hwnd as LPARAM,
                );
                continue;
            }
            if message.wParam as u32 == 0x0D {
                press_enter(hwnd, focused, ID_NET_DISCOVERY_ADD);
                continue;
            }
        }
        if IsDialogMessageW(hwnd, &mut message) == 0 {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    EnableWindow(owner, 1);
    if let Some(app) = app_state_mut(owner) {
        SetFocus(app.panels[app.active_panel].list_hwnd);
    } else {
        SetFocus(owner);
    }
    state.result.take()
}

// Enter keeps the highlighted item of an open list, Escape restores the previous one.
unsafe fn close_dropdown(message: &MSG, combo: HWND, before: &mut Option<(HWND, usize)>) -> bool {
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_ESCAPE, VK_RETURN};

    if !matches!(message.wParam as u16, VK_RETURN | VK_ESCAPE)
        || SendMessageW(combo, CB_GETDROPPEDSTATE, 0, 0) == 0
    {
        return false;
    }
    let selection = before.take();
    SendMessageW(combo, WM_KEYDOWN, message.wParam, message.lParam);
    if message.wParam as u16 == VK_ESCAPE
        && let Some((previous, index)) = selection
        && previous == combo
    {
        SendMessageW(combo, CB_SETCURSEL, index, 0);
    }
    true
}

// IsDialogMessageW sends IDOK for Enter outside the default button and these
// windows use other identifiers. A focused button presses itself, any other
// control confirms the window.
unsafe fn command_for_enter(focused: HWND, default_id: i32) -> i32 {
    const DLGC_BUTTONS: isize = 0x0010 | 0x0020; // DLGC_DEFPUSHBUTTON, DLGC_UNDEFPUSHBUTTON
    if SendMessageW(focused, WM_GETDLGCODE, 0, 0) & DLGC_BUTTONS != 0 {
        GetDlgCtrlID(focused)
    } else {
        default_id
    }
}

unsafe fn press_enter(hwnd: HWND, focused: HWND, default_id: i32) {
    if windows_sys::Win32::UI::WindowsAndMessaging::IsChild(hwnd, focused) != 0 {
        SendMessageW(hwnd, WM_COMMAND, command_for_enter(focused, default_id) as WPARAM, focused as LPARAM);
    }
}

fn is_repeated_dialog_action(message: &MSG) -> bool {
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_ESCAPE, VK_RETURN};

    // Bit 30 of WM_KEYDOWN records whether the key was already down.
    message.lParam & (1 << 30) != 0
        && matches!(message.wParam as u16, VK_RETURN | VK_ESCAPE)
}

unsafe fn show_operation_prompt(
    owner: HWND,
    title: &str,
    lines: Vec<String>,
    nvda: Option<&NvdaController>,
) -> bool {
    show_default_operation_prompt(owner, title, lines, nvda, PromptKind::Choice)
}

unsafe fn show_transfer_prompt(
    owner: HWND,
    title: &str,
    lines: Vec<String>,
    nvda: Option<&NvdaController>,
) -> bool {
    show_default_operation_prompt(owner, title, lines, nvda, PromptKind::Transfer)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum PromptKind {
    Choice,
    Transfer,
    Details,
}

unsafe fn show_default_operation_prompt(
    owner: HWND,
    title: &str,
    lines: Vec<String>,
    nvda: Option<&NvdaController>,
    kind: PromptKind,
) -> bool {
    show_prompt_window(
        owner,
        title,
        lines,
        vec![
            DialogButton {
                id: ID_DIALOG_OK,
                label: "&Wykonaj",
                is_default: true,
            },
            DialogButton {
                id: ID_DIALOG_CANCEL,
                label: "&Anuluj",
                is_default: false,
            },
        ],
        nvda,
        kind,
    ) == ID_DIALOG_OK
}

unsafe fn confirm_permanent_deletion(
    owner: HWND,
    title: &str,
    mut lines: Vec<String>,
    nvda: Option<&NvdaController>,
) -> bool {
    lines.insert(0, "Czy chcesz usunąć trwale? Trwałe usunięcie pomija Kosz Windows.".to_string());
    show_choice_prompt(
        owner,
        title,
        lines,
        vec![
            DialogButton {
                id: ID_DIALOG_OK,
                label: "&Usuń trwale",
                is_default: true,
            },
            DialogButton {
                id: ID_DIALOG_CANCEL,
                label: "&Anuluj",
                is_default: false,
            },
        ],
        nvda,
    ) == ID_DIALOG_OK
}

unsafe fn show_info_prompt(
    owner: HWND,
    title: &str,
    lines: Vec<String>,
    nvda: Option<&NvdaController>,
) {
    let _ = show_prompt_window(
        owner,
        title,
        lines,
        vec![DialogButton {
            id: ID_DIALOG_OK,
            label: "OK",
            is_default: true,
        }],
        nvda,
        PromptKind::Details,
    );
}

unsafe fn confirm_yes_no(
    owner: HWND,
    title: &str,
    question: String,
    nvda: &NvdaController,
) -> bool {
    show_choice_prompt(
        owner,
        title,
        vec![question],
        vec![
            DialogButton {
                id: ID_DIALOG_OK,
                label: "&Tak",
                is_default: false,
            },
            DialogButton {
                id: ID_DIALOG_CANCEL,
                label: "&Nie",
                is_default: true,
            },
        ],
        Some(nvda),
    ) == ID_DIALOG_OK
}

unsafe fn select_operation_number(hwnd: HWND, message: u32, key: WPARAM, flags: LPARAM) -> bool {
    let Some(index) = numbered_choices::index_for_dialog_message(message, key, panel_key_modifiers()) else {
        return false;
    };
    let Some(state) = operation_prompt_state_mut(hwnd).filter(|state| state.buttons.len() > 1) else {
        return false;
    };
    let Some(&button) = state.button_hwnds.get(index) else {
        return false;
    };
    if flags & (1 << 30) != 0 {
        return true;
    }
    if !state.require_enter {
        let id = state.buttons[index].id;
        let owner = state.owner;
        speak_control_text(owner, button);
        SendMessageW(hwnd, WM_COMMAND, id as WPARAM, button as LPARAM);
        return true;
    }
    state.chosen_number = Some(index);
    let owner = state.owner;
    if GetFocus() == button {
        speak_control_text(owner, button);
    } else {
        SetFocus(button);
        if GetFocus() != button {
            speak_control_text(owner, button);
        }
    }
    true
}

impl OperationPromptState {
    unsafe fn navigate(&self, current: HWND, previous: bool) {
        if self.details {
            let order: Vec<_> = std::iter::once(self.info_hwnd)
                .chain(self.button_hwnds.iter().copied())
                .collect();
            focus_in_order(&order, current, previous);
        } else {
            focus_in_order(&self.button_hwnds, current, previous);
        }
    }
}

unsafe fn show_choice_prompt(
    owner: HWND,
    title: &str,
    lines: Vec<String>,
    buttons: Vec<DialogButton>,
    nvda: Option<&NvdaController>,
) -> i32 {
    show_prompt_window(owner, title, lines, buttons, nvda, PromptKind::Choice)
}

unsafe fn show_prompt_window(
    owner: HWND,
    title: &str,
    mut lines: Vec<String>,
    buttons: Vec<DialogButton>,
    nvda: Option<&NvdaController>,
    kind: PromptKind,
) -> i32 {
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_DOWN, VK_LEFT, VK_RIGHT, VK_UP};
    use windows_sys::Win32::UI::WindowsAndMessaging::IsChild;

    let details = kind == PromptKind::Details;
    let require_enter = numbered_choices::requires_enter(owner);
    if buttons.len() > 1 {
        lines.push(numbered_choices::instruction(buttons.len(), require_enter));
    }
    let content_width = operation_prompt_content_width(&buttons);
    let content_height = if details {
        dialog_list_height(lines.len())
    } else {
        operation_prompt_text_height(owner, &lines, content_width)
    };
    let mut state = Box::new(OperationPromptState {
        owner,
        lines,
        done: false,
        result: ID_DIALOG_CANCEL,
        buttons,
        details,
        content_height,
        ready: false,
        info_hwnd: null_mut(),
        button_hwnds: Vec::new(),
        chosen_number: None,
        return_focus: null_mut(),
        require_enter,
    });

    let ptr = &mut *state as *mut OperationPromptState;
    let previous_focus = GetFocus();
    EnableWindow(owner, 0);
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(OPERATION_PROMPT_DIALOG_CLASS).as_ptr(),
        wide(title).as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        content_width + 40,
        92 + content_height,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        ptr as _,
    );

    if !hwnd.is_null() {
        let default = state.buttons.iter().position(|button| button.is_default).unwrap_or(0);
        let initial_focus = if details {
            state.info_hwnd
        } else {
            state.button_hwnds.get(default).copied().unwrap_or(hwnd)
        };
        SetFocus(initial_focus);
        state.ready = true;
        let background = GetForegroundWindow() != hwnd;
        if let Some(nvda) = nvda && (kind != PromptKind::Transfer || background) {
            let mut spoken = if kind == PromptKind::Transfer {
                title.to_owned()
            } else {
                std::iter::once(title)
                    .chain(state.lines.iter().map(String::as_str))
                    .collect::<Vec<_>>()
                    .join(", ")
            };
            if !details && background && initial_focus != hwnd {
                spoken.push_str(", ");
                spoken.push_str(&command_context::clean_caption(&read_window_text(initial_focus)));
            }
            nvda.speak_non_interrupting(&spoken);
        }
    }

    let mut message: MSG = std::mem::zeroed();
    while !hwnd.is_null() && !state.done && GetMessageW(&mut message, null_mut(), 0, 0) > 0 {
        if (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
            && matches!(message.message, WM_KEYDOWN | WM_CHAR)
            && select_operation_number(hwnd, message.message, message.wParam, message.lParam)
        {
            continue;
        }
        if message.message == WM_KEYDOWN
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
        {
            if is_repeated_dialog_action(&message) {
                continue;
            }
            let focused = GetFocus();
            let modifiers = panel_key_modifiers();
            let key = message.wParam as u16;
            if modifiers == Modifiers::NONE
                && matches!(key, VK_LEFT | VK_RIGHT | VK_UP | VK_DOWN)
                && state.button_hwnds.contains(&focused)
            {
                state.chosen_number = None;
                focus_in_order(&state.button_hwnds, focused, matches!(key, VK_LEFT | VK_UP));
                continue;
            }
            if message.wParam as u32 == 0x09 {
                state.chosen_number = None;
                state.navigate(focused, shift_pressed());
                continue;
            }
            if message.wParam as u32 == 0x0D {
                let button = if focused == state.info_hwnd {
                    state.chosen_number.and_then(|index| state.buttons.get(index))
                        .or_else(|| state.buttons.iter().find(|button| button.is_default))
                } else if focused == hwnd {
                    state.chosen_number.and_then(|index| state.buttons.get(index))
                } else {
                    state.button_hwnds.iter().position(|&button| button == focused)
                        .and_then(|index| state.buttons.get(index))
                };
                if let Some(button) = button {
                    SendMessageW(hwnd, WM_COMMAND, button.id as WPARAM, focused as LPARAM);
                    continue;
                }
            }
            if message.wParam as u32 == 0x1B {
                SendMessageW(hwnd, WM_CLOSE, 0, 0);
                continue;
            }
        }
        if IsDialogMessageW(hwnd, &mut message) == 0 {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    EnableWindow(owner, 1);
    if let Some(app) = app_state_mut(owner) {
        SetFocus(app.panels[app.active_panel].list_hwnd);
    } else if IsChild(owner, previous_focus) != 0
        && windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled(previous_focus) != 0
    {
        SetFocus(previous_focus);
    } else {
        SetFocus(owner);
    }
    state.result
}

unsafe fn operation_prompt_text_height(owner: HWND, lines: &[String], width: i32) -> i32 {
    use windows_sys::Win32::Foundation::RECT;
    use windows_sys::Win32::Graphics::Gdi::{
        DT_CALCRECT, DT_EDITCONTROL, DT_NOPREFIX, DT_WORDBREAK, DrawTextW, GetDC, ReleaseDC,
        SelectObject,
    };

    let dc = GetDC(owner);
    if dc.is_null() {
        return dialog_list_height(lines.len());
    }
    let previous_font = SelectObject(dc, GetStockObject(17));
    let text = wide(&lines.join("\r\n"));
    let mut rect = RECT { left: 0, top: 0, right: width, bottom: 0 };
    DrawTextW(dc, text.as_ptr(), -1, &mut rect, DT_CALCRECT | DT_EDITCONTROL | DT_NOPREFIX | DT_WORDBREAK);
    SelectObject(dc, previous_font);
    ReleaseDC(owner, dc);
    (rect.bottom + 8).max(40)
}

fn operation_prompt_button_width(button: &DialogButton) -> i32 {
    (7 * button.label.chars().count() as i32 + 32).max(108)
}

fn operation_prompt_buttons_width(buttons: &[DialogButton]) -> i32 {
    (buttons.iter().map(|button| operation_prompt_button_width(button) + 12).sum::<i32>() - 12).max(0)
}

fn operation_prompt_content_width(buttons: &[DialogButton]) -> i32 {
    420.max(operation_prompt_buttons_width(buttons))
}

#[derive(Clone, Copy)]
struct ConflictPolicy {
    choice: ConflictChoice,
    backup: ConflictBackup,
}

impl ConflictPolicy {
    fn for_conflict(self, can_keep_both: bool, backup: ConflictBackup) -> Option<ConflictChoice> {
        match self.choice {
            ConflictChoice::KeepBoth if can_keep_both => Some(self.choice),
            ConflictChoice::Replace if backup != self.backup
                && (backup == ConflictBackup::Cloud || self.backup == ConflictBackup::Cloud) => None,
            ConflictChoice::Replace if backup >= self.backup => Some(self.choice),
            ConflictChoice::Skip => Some(self.choice),
            ConflictChoice::Merge if backup == ConflictBackup::Merge => Some(self.choice),
            _ => None,
        }
    }
}

unsafe fn choose_transfer_conflict(
    owner: HWND,
    destination: &Path,
    can_keep_both: bool,
    backup: ConflictBackup,
    details: Vec<String>,
    nvda: Option<&NvdaController>,
) -> (ConflictChoice, bool) {
    let merge = backup == ConflictBackup::Merge;
    let mut lines = vec![format!("Już istnieje {} {}.",
        if merge || backup == ConflictBackup::Folder { "folder" } else { "plik lub folder" }, display_name(destination))];
    lines.extend(details);
    lines.push(destination.display().to_string());
    if let Some(description) = backup.description() {
        lines.push(description.to_owned());
    }
    lines.push(format!("Wybierz działanie dla {} albo otwórz Wykonaj dla wszystkich.",
        if merge { "tego folderu" } else { "tej pozycji" }));
    loop {
        let result = show_choice_prompt(owner, "Konflikt nazw", lines.clone(), conflict_buttons(can_keep_both, backup, false), nvda);
        if result == ID_DIALOG_CONFLICT_ALL {
            let result = show_choice_prompt(owner, "Wykonaj dla wszystkich",
                vec![if merge { "Wybór dotyczy tego i kolejnych istniejących folderów w tej operacji." }
                    else { "Wybór dotyczy tego i kolejnych konfliktów w tej operacji. O łączenie folderów program pyta osobno." }.to_owned()],
                conflict_buttons(can_keep_both, backup, true), nvda);
            if result == ID_DIALOG_CANCEL {
                continue;
            }
            return (conflict_choice(result), true);
        }
        return (conflict_choice(result), false);
    }
}

fn conflict_choice(result: i32) -> ConflictChoice {
    match result {
        ID_DIALOG_KEEP_BOTH => ConflictChoice::KeepBoth,
        ID_DIALOG_REPLACE => ConflictChoice::Replace,
        ID_DIALOG_MERGE => ConflictChoice::Merge,
        ID_DIALOG_SKIP => ConflictChoice::Skip,
        _ => ConflictChoice::Cancel,
    }
}

fn conflict_buttons(can_keep_both: bool, backup: ConflictBackup, applying_to_all: bool) -> Vec<DialogButton> {
    let mut buttons = Vec::new();
    if can_keep_both {
        buttons.push(DialogButton {
            id: ID_DIALOG_KEEP_BOTH,
            label: if applying_to_all { "Zachowuj &obie wersje" } else { "Zachowaj &obie wersje" },
            is_default: !applying_to_all,
        });
    }
    match backup {
        ConflictBackup::Merge => buttons.push(DialogButton {
            id: ID_DIALOG_MERGE,
            label: if applying_to_all { "Połącz wszystkie &foldery" } else { "Połącz &foldery" },
            is_default: false,
        }),
        ConflictBackup::Folder => {}
        _ => buttons.push(DialogButton {
            id: ID_DIALOG_REPLACE,
            label: if applying_to_all { "&Zastąp wszystkie" } else { "&Zastąp" },
            is_default: false,
        }),
    }
    buttons.extend([
        DialogButton {
            id: ID_DIALOG_SKIP,
            label: if applying_to_all { "&Pomiń wszystkie" } else { "&Pomiń" },
            is_default: applying_to_all || !can_keep_both,
        },
        DialogButton {
            id: ID_DIALOG_CANCEL,
            label: if applying_to_all { "&Wróć" } else { "&Anuluj" },
            is_default: false,
        },
    ]);
    if !applying_to_all {
        buttons.push(DialogButton { id: ID_DIALOG_CONFLICT_ALL, label: "W&ykonaj dla wszystkich…", is_default: false });
    }
    buttons
}

#[cfg(test)]
mod conflict_policy_tests {
    use super::*;

    #[test]
    fn batch_choice_respects_available_actions_and_backup_strength() {
        let skip = ConflictPolicy { choice: ConflictChoice::Skip, backup: ConflictBackup::Undoable };
        assert!(skip.for_conflict(false, ConflictBackup::Permanent) == Some(ConflictChoice::Skip));
        let keep = ConflictPolicy { choice: ConflictChoice::KeepBoth, backup: ConflictBackup::Permanent };
        assert!(keep.for_conflict(true, ConflictBackup::Recycled) == Some(ConflictChoice::KeepBoth));
        assert!(keep.for_conflict(false, ConflictBackup::Permanent).is_none());
        let replace = ConflictPolicy { choice: ConflictChoice::Replace, backup: ConflictBackup::Recycled };
        assert!(replace.for_conflict(false, ConflictBackup::Undoable) == Some(ConflictChoice::Replace));
        assert!(replace.for_conflict(true, ConflictBackup::Cloud).is_none());
        let cloud = ConflictPolicy { choice: ConflictChoice::Replace, backup: ConflictBackup::Cloud };
        assert!(cloud.for_conflict(true, ConflictBackup::Undoable).is_none());
        assert!(cloud.for_conflict(true, ConflictBackup::Cloud) == Some(ConflictChoice::Replace));
        let server = ConflictPolicy { choice: ConflictChoice::Replace, backup: ConflictBackup::Server };
        assert!(server.for_conflict(false, ConflictBackup::Server) == Some(ConflictChoice::Replace));
        for policy in [server, replace, cloud] {
            assert!(policy.for_conflict(true, ConflictBackup::Folder).is_none());
        }
        assert!(replace.for_conflict(true, ConflictBackup::Permanent).is_none());
    }

    #[test]
    fn answers_for_files_and_for_joined_folders_are_separate() {
        let mut answers = transfer_merge::ConflictAnswers::default();
        answers.remember_for_all(ConflictPolicy { choice: ConflictChoice::Skip, backup: ConflictBackup::Server });
        assert!(answers.for_all(false, ConflictBackup::Server) == Some(ConflictChoice::Skip));
        assert!(answers.for_all(false, ConflictBackup::Merge).is_none());
        answers.remember_for_all(ConflictPolicy { choice: ConflictChoice::Merge, backup: ConflictBackup::Merge });
        assert!(answers.for_all(false, ConflictBackup::Merge) == Some(ConflictChoice::Merge));
        assert!(answers.for_all(false, ConflictBackup::Server) == Some(ConflictChoice::Skip));
    }

    #[test]
    fn the_default_button_never_replaces_or_joins() {
        use ConflictBackup::*;
        for backup in [Merge, Folder, Server, Permanent, Cloud, Recycled, Undoable] {
            for (can_keep_both, applying_to_all) in [(true, false), (false, false), (true, true), (false, true)] {
                let buttons = conflict_buttons(can_keep_both, backup, applying_to_all);
                let defaults: Vec<_> = buttons.iter().filter(|button| button.is_default).map(|button| button.id).collect();
                assert_eq!(defaults, [if can_keep_both && !applying_to_all { ID_DIALOG_KEEP_BOTH } else { ID_DIALOG_SKIP }]);
                let offered = |id| buttons.iter().any(|button| button.id == id);
                assert_eq!(offered(ID_DIALOG_REPLACE), !matches!(backup, Merge | Folder));
                assert!(backup.description().is_some_and(|text| !offered(ID_DIALOG_REPLACE) || text.contains("poprzedni")));
                assert_eq!(offered(ID_DIALOG_MERGE), backup == Merge);
            }
        }
        assert!(Server.description().unwrap().contains("trwale usunięta z serwera"));
    }
}

impl ProgressReporter {
    fn meter<T>(&self, inner: T) -> progress_io::Meter<T> {
        progress_io::Meter::new(inner, self)
    }

    fn staged<T>(&mut self, upload: bool, action: impl FnOnce(&mut Self) -> T) -> T {
        self.phase = if upload {
            progress_io::Phase::Upload(self.processed)
        } else {
            progress_io::Phase::Download(self.processed)
        };
        let result = action(self);
        self.processed = self.phase.visible(self.processed);
        self.phase = progress_io::Phase::Direct;
        result
    }

    fn publish_copy(
        &mut self,
        action: impl FnOnce(&mut Self) -> io::Result<OperationResult>,
    ) -> io::Result<OperationResult> {
        let before = self.processed;
        let parent = self.publication.pending;
        self.publication.pending = parent.or(Some(before));
        let result = action(self);
        self.publication.pending = parent;
        if !matches!(result, Ok(OperationResult::Done)) {
            self.processed = before;
        }
        result
    }

    fn new(
        sender: Sender<ProgressEvent>,
        notify_hwnd: HWND,
        cancel_flag: Arc<AtomicBool>,
        action: &'static str,
        total: ItemCounts,
        conflict_response_receiver: Receiver<ConflictChoice>,
    ) -> Self {
        Self {
            sender,
            notify_hwnd,
            cancel_flag,
            action,
            total,
            processed: ItemCounts::default(),
            phase: progress_io::Phase::Direct,
            publication: progress_io::PublicationProgress::default(),
            report_saved_counts: false,
            last_percent: None,
            started_at: Instant::now(),
            last_sent: Instant::now() - Duration::from_secs(1),
            last_lines: Vec::new(),
            status: "Przygotowanie operacji.".to_string(),
            current: None,
            destination: None,
            numbered_copies: Vec::new(),
            remote_staging_paths: Vec::new(),
            retained_versions: Vec::new(),
            local_transfer_source: None,
            transfer_roots: cloud_folders::Snapshot::default(),
            partial_move_destination: None,
            failed: None,
            problems: Vec::new(),
            conflict_answers: transfer_merge::SharedAnswers::default(),
            preset_conflict: None,
            undo_unavailable: false,
            replacement_requires_bin: false,
            connections: remote_connections::RemoteConnections::default(),
            conflict_response_receiver,
        }
    }

    fn update(&mut self, status: &str, current: Option<&Path>, destination: Option<&Path>) {
        if self.status != status {
            self.status.clear();
            self.status.push_str(status);
        }
        if self.current.as_deref() != current {
            self.current = current.map(Path::to_path_buf);
        }
        if self.destination.as_deref() != destination {
            self.destination = destination.map(Path::to_path_buf);
        }
        self.send_update_if_due(false);
    }

    fn add_counts(
        &mut self,
        counts: ItemCounts,
        status: &str,
        current: Option<&Path>,
        destination: Option<&Path>,
    ) {
        self.processed.add(counts);
        self.update(status, current, destination);
    }

    fn set_processed(
        &mut self,
        counts: ItemCounts,
        status: &str,
        current: Option<&Path>,
        destination: Option<&Path>,
    ) {
        self.processed = counts;
        self.update(status, current, destination);
    }

    fn force_update(&mut self) {
        self.send_update_if_due(true);
    }

    fn is_canceled(&self) -> bool {
        self.cancel_flag.load(Ordering::Relaxed)
    }

    fn confirm_download_mark_loss(&self, destination: &Path) -> bool {
        let (answer, replies) = mpsc::channel();
        if self.sender.send(ProgressEvent::DownloadMark { destination: destination.to_owned(), answer }).is_err()
            || unsafe { PostMessageW(self.notify_hwnd, WM_PROGRESS_EVENT, 0, 0) } == 0
        {
            return false;
        }
        while !self.is_canceled() {
            match replies.recv_timeout(Duration::from_millis(100)) {
                Ok(accepted) => return accepted && !self.is_canceled(),
                Err(mpsc::RecvTimeoutError::Disconnected) => return false,
                Err(mpsc::RecvTimeoutError::Timeout) => {}
            }
        }
        false
    }

    /// The details describe both versions as far as they are already known.
    fn ask_server_conflict(&mut self, destination: &Path, is_folder: bool, details: Vec<String>) -> io::Result<ConflictChoice> {
        self.request_conflict(destination, false, if is_folder { ConflictBackup::Folder } else { ConflictBackup::Server }, details)
    }

    fn ask_local_conflict(&mut self, destination: &Path, backup: ConflictBackup) -> io::Result<ConflictChoice> {
        let details = self.local_conflict_details(destination);
        self.request_conflict(destination, true, backup, details)
    }

    fn ask_merge(&mut self, destination: &Path, can_keep_both: bool, warn_about_undo: bool) -> io::Result<ConflictChoice> {
        // Without "keep both" the target is on a server.
        let mut details = if can_keep_both { self.local_conflict_details(destination) } else { Vec::new() };
        if warn_about_undo {
            details.push("Po połączeniu nie można cofnąć całej tej operacji przez Ctrl+Z.".to_owned());
        }
        self.request_conflict(destination, can_keep_both, ConflictBackup::Merge, details)
    }

    fn local_conflict_details(&self, destination: &Path) -> Vec<String> {
        transfer_io::cloud_move::details(self.local_transfer_source.as_deref(), destination)
    }

    fn request_conflict(
        &mut self, destination: &Path, can_keep_both: bool, backup: ConflictBackup, details: Vec<String>,
    ) -> io::Result<ConflictChoice> {
        let version = transfer_io::LocalPathState::read(destination).ok();
        let choice = match self.preset_conflict.take_if(|(path, _)| path == destination) {
            Some((_, choice)) => choice,
            None => self.wait_for_conflict_choice(destination, can_keep_both, backup, details)?,
        };
        self.conflict_answers.lock().unwrap_or_else(std::sync::PoisonError::into_inner).last =
            Some(transfer_merge::Answer { destination: destination.to_path_buf(), version, policy: ConflictPolicy { choice, backup } });
        Ok(choice)
    }

    fn wait_for_conflict_choice(
        &mut self, destination: &Path, can_keep_both: bool, backup: ConflictBackup, details: Vec<String>,
    ) -> io::Result<ConflictChoice> {
        let _ = self.sender.send(ProgressEvent::Conflict {
            details,
            destination: destination.to_path_buf(),
            can_keep_both,
            backup,
            answers: self.conflict_answers.clone(),
        });
        unsafe {
            PostMessageW(self.notify_hwnd, WM_PROGRESS_EVENT, 0, 0);
        }
        loop {
            if self.is_canceled() {
                return Ok(ConflictChoice::Cancel);
            }
            match self
                .conflict_response_receiver
                .recv_timeout(Duration::from_millis(100))
            {
                Ok(choice) => return Ok(choice),
                Err(mpsc::RecvTimeoutError::Timeout) => {}
                Err(mpsc::RecvTimeoutError::Disconnected) => return Ok(ConflictChoice::Cancel),
            }
        }
    }

    fn record_numbered_copy(&mut self, destination: &Path) {
        self.numbered_copies.push(destination.to_path_buf());
    }

    fn copied_destination(&self, destination: &Path, previous_numbered_copies: usize) -> PathBuf {
        self.numbered_copies
            .get(previous_numbered_copies)
            .map_or_else(|| destination.to_path_buf(), PathBuf::clone)
    }

    fn record_remote_staging_path(&mut self, path: &Path) {
        self.remote_staging_paths.push(remote_shell_path(path));
    }

    fn finish(&mut self, status: &str, mut speech: String, outcome: WorkerOutcome) {
        // The panel reads the server again as soon as the transfer ends.
        self.connections.close();
        let mut measured = self.measurements();
        if self.report_saved_counts {
            measured.transferred = measured.saved;
            measured.percent = progress_io::percent(measured.saved, self.total);
        }
        self.status = status.to_string();
        self.current = None;
        self.destination = None;
        let mut lines = self.current_lines(measured);
        let mut announce = |message: &str| {
            if !speech.is_empty() {
                speech.push_str(". ");
            }
            speech.push_str(message);
        };
        if self.report_saved_counts {
            let skipped = self.publication.skipped;
            if skipped.files > 0 || skipped.directories > 0 {
                lines.push(format!("Pominięto: {}", counts_description(skipped)));
            }
        }
        match self.numbered_copies.as_slice() {
            [] => {}
            [path] => announce(&format!("Zapisano jako {}", display_name(path))),
            copies => announce(&format!("Liczba pozycji zapisanych pod nową nazwą: {}", copies.len())),
        }
        if !self.problems.is_empty() {
            announce(&failed_items::summary(&self.problems));
        }
        lines.extend(self.problems.iter().map(|problem| format!("Pominięto z powodu błędu: {problem}")));
        lines.extend(self.numbered_copies.iter().map(|path| format!("Zapisano jako: {}", display_name(path))));
        for path in &self.retained_versions {
            let warning = format!("Poprzednia wersja pozostała w pliku {}", path.display());
            announce(&warning);
            lines.push(warning);
        }
        if !self.remote_staging_paths.is_empty() {
            announce("Wynik zawiera ścieżki robocze, które mogą nadal istnieć na serwerze");
            lines.extend(self.remote_staging_paths.iter().map(|path| format!("Możliwa pozostałość na serwerze: {path}")));
        }
        let _ = self.sender.send(ProgressEvent::Finished {
            lines,
            speech,
            outcome,
        });
        unsafe {
            PostMessageW(self.notify_hwnd, WM_PROGRESS_EVENT, 0, 0);
        }
    }

    fn send_update_if_due(&mut self, force: bool) {
        let measured = self.measurements();
        let value = measured.percent;
        // Opening a cloud file can block before the next progress tick.
        let before_transfer = self.report_saved_counts && measured.transferred.bytes == 0
            && measured.transferred.files == 0 && measured.transferred.directories == 0;
        if !force
            && !before_transfer
            && value == self.last_percent
            && self.last_sent.elapsed() < Duration::from_millis(250)
        {
            return;
        }
        let lines = if before_transfer {
            let mut lines = vec![self.status.clone()];
            if let Some(path) = self.current.as_deref() {
                lines.push(format!("Bieżący element: {}", display_name(path)));
            }
            lines.push(format!("Łącznie: {}", counts_description(self.total)));
            lines
        } else {
            self.current_lines(measured)
        };
        if !force && lines == self.last_lines {
            return;
        }
        self.last_percent = value;
        {
            let _ = self
                .sender
                .send(ProgressEvent::Measured(lines.clone(), value));
            unsafe {
                PostMessageW(self.notify_hwnd, WM_PROGRESS_EVENT, 0, 0);
            }
            self.last_lines = lines;
            self.last_sent = Instant::now();
        }
    }

    fn current_lines(&self, measured: progress_io::Measurements) -> Vec<String> {
        build_measured_progress_lines(
            self.action,
            &self.status,
            self.current.as_deref(),
            self.destination.as_deref(),
            measured,
            self.started_at.elapsed(),
        )
    }

    fn measurements(&self) -> progress_io::Measurements {
        self.publication.measure(self.phase.visible(self.processed), self.total)
    }
}

/// Ends the operation with an error if its worker panics, so the dialog can be closed.
struct PanicReport {
    sender: Sender<ProgressEvent>,
    window: usize,
}

impl Drop for PanicReport {
    fn drop(&mut self) {
        if !thread::panicking() {
            return;
        }
        let message = "Nie udało się dokończyć operacji".to_owned();
        let _ = self.sender.send(ProgressEvent::Finished {
            lines: vec![message.clone()],
            speech: message.clone(),
            outcome: WorkerOutcome::Error(message),
        });
        unsafe { PostMessageW(self.window as HWND, WM_PROGRESS_EVENT, 0, 0); }
    }
}

unsafe fn run_progress_dialog<F>(
    owner: HWND,
    title: &str,
    initial_lines: Vec<String>,
    nvda: Option<&NvdaController>,
    options: ProgressDialogOptions,
    action: F,
) -> io::Result<WorkerOutcome>
where
    F: FnOnce(HWND, Sender<ProgressEvent>, Arc<AtomicBool>, Receiver<ConflictChoice>)
        + Send
        + 'static,
{
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_ESCAPE;
    use windows_sys::Win32::UI::WindowsAndMessaging::IsChild;

    let (sender, receiver) = mpsc::channel();
    let (conflict_response_sender, conflict_response_receiver) = mpsc::channel();
    let cancel_flag = Arc::new(AtomicBool::new(false));
    let shared_outcome = Arc::new(Mutex::new(WorkerOutcome::Canceled));
    let speech_mode = if options.defer_open {
        progress_io::ProgressSpeech::ResultOnly
    } else {
        app_state_mut(owner).map(|app| app.settings.progress_speech).unwrap_or_default()
    };
    let state = Box::new(ProgressDialogState {
        spoken_progress: progress_io::SpokenProgress::new(speech_mode, Instant::now()),
        owner,
        lines: initial_lines,
        done: false,
        running: true,
        options,
        cancel_flag: cancel_flag.clone(),
        receiver,
        conflict_response_sender,
        shared_outcome: shared_outcome.clone(),
        info_hwnd: null_mut(),
        action_hwnd: null_mut(),
        current_line: 0,
    });
    let height = 92 + dialog_list_height(state.lines.len());
    let first_line = state.lines.first().cloned();
    let ptr = Box::into_raw(state);
    EnableWindow(owner, 0);
    if let Some(nvda) = nvda.filter(|_| !options.defer_open) {
        let spoken = if let Some(first_line) = first_line {
            format!("{title}, {first_line}")
        } else {
            title.to_string()
        };
        nvda.speak_non_interrupting(&spoken);
    }
    let dialog_visibility = if options.defer_open { 0 } else { WS_VISIBLE };
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT | if options.details_on_request {
            windows_sys::Win32::UI::WindowsAndMessaging::WS_EX_APPWINDOW
        } else { 0 },
        wide(PROGRESS_DIALOG_CLASS).as_ptr(),
        wide(title).as_ptr(),
        WS_CAPTION | WS_SYSMENU | dialog_visibility | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        540,
        height,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        ptr as _,
    );
    if hwnd.is_null() {
        EnableWindow(owner, 1);
        let _ = Box::from_raw(ptr);
        return Err(io::Error::other("nie udało się utworzyć okna postępu"));
    }

    if options.defer_open && SetTimer(hwnd, PROGRESS_SHOW_TIMER, PROGRESS_OPEN_DELAY_MS, None) == 0
        && let Some(state) = progress_dialog_state_mut(hwnd)
    {
        ShowWindow(hwnd, SW_SHOW);
        SetFocus(state.action_hwnd);
    }

    let worker_hwnd = hwnd as usize;
    let worker = thread::spawn(move || {
        let _panic_report = PanicReport { sender: sender.clone(), window: worker_hwnd };
        action(
            worker_hwnd as HWND,
            sender,
            cancel_flag,
            conflict_response_receiver,
        );
    });

    let mut message: MSG = std::mem::zeroed();
    while progress_dialog_state_mut(hwnd)
        .map(|state| !state.done)
        .unwrap_or(false)
        && GetMessageW(&mut message, null_mut(), 0, 0) > 0
    {
        if message.message == WM_KEYDOWN
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
        {
            if is_repeated_dialog_action(&message) {
                continue;
            }
            let focused = GetFocus();
            if message.wParam == WPARAM::from(VK_ESCAPE) {
                SendMessageW(hwnd, WM_COMMAND, ID_DIALOG_CANCEL as WPARAM, focused as LPARAM);
                continue;
            }
            if message.wParam as u32 == 0x09 {
                if let Some(state) = progress_dialog_state_mut(hwnd) {
                    let order = [state.action_hwnd];
                    focus_in_order(&order, focused, shift_pressed());
                    continue;
                }
            }
            if message.wParam as u32 == 0x0D {
                if let Some(state) = progress_dialog_state_mut(hwnd) {
                    if focused == state.action_hwnd {
                        SendMessageW(
                            hwnd,
                            WM_COMMAND,
                            ID_DIALOG_CANCEL as WPARAM,
                            focused as LPARAM,
                        );
                        continue;
                    }
                }
            }
        }
        if IsDialogMessageW(hwnd, &mut message) == 0 {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
    }

    let _ = worker.join();

    EnableWindow(owner, 1);
    if let Some(app) = app_state_mut(owner) {
        SetFocus(app.panels[app.active_panel].list_hwnd);
    } else {
        SetFocus(owner);
    }

    let outcome = shared_outcome
        .lock()
        .map(|outcome| outcome.clone())
        .unwrap_or(WorkerOutcome::Canceled);
    Ok(outcome)
}

fn wait_for_read_only_work<T>(receiver: Receiver<T>, canceled: &AtomicBool) -> io::Result<Option<T>> {
    loop {
        let result = receiver.recv_timeout(Duration::from_millis(100));
        if canceled.load(Ordering::Relaxed) {
            return Ok(None);
        }
        match result {
            Ok(value) => return Ok(Some(value)),
            Err(mpsc::RecvTimeoutError::Disconnected) => {
                return Err(io::Error::other("Nie udało się dokończyć sprawdzania"));
            }
            Err(mpsc::RecvTimeoutError::Timeout) => {}
        }
    }
}

unsafe fn run_read_only_worker<T: Send + 'static>(
    owner: HWND,
    title: &str,
    lines: Vec<String>,
    nvda: &NvdaController,
    action: impl FnOnce(&Arc<AtomicBool>) -> T + Send + 'static,
) -> io::Result<Option<T>> {
    let (sender, receiver) = mpsc::channel();
    let canceled = Arc::new(AtomicBool::new(false));
    let worker_canceled = canceled.clone();
    // The operation may be blocked in a read on another device. Only the wait for
    // its result belongs to the dialog, so cancellation can always close it.
    thread::Builder::new().spawn(move || {
        let _ = sender.send(action(&worker_canceled));
    })?;
    match receiver.recv_timeout(Duration::from_millis(50)) {
        Ok(value) => return Ok(Some(value)),
        Err(mpsc::RecvTimeoutError::Disconnected) => {
            return Err(io::Error::other("Nie udało się dokończyć sprawdzania"));
        }
        Err(mpsc::RecvTimeoutError::Timeout) => {}
    }

    let result = Arc::new(Mutex::new(None));
    let finished = result.clone();
    let focus = GetFocus();
    let dialog = run_progress_dialog(
        owner,
        title,
        lines,
        Some(nvda),
        ProgressDialogOptions::preparation(),
        move |hwnd, sender, stop_waiting, _| {
            let (outcome, speech) = match wait_for_read_only_work(receiver, &stop_waiting) {
                Ok(Some(value)) => {
                    *finished.lock().unwrap_or_else(std::sync::PoisonError::into_inner) = Some(value);
                    (WorkerOutcome::Success, String::new())
                }
                Ok(None) => (WorkerOutcome::Canceled, "Anulowano sprawdzanie".into()),
                Err(error) => {
                    let message = error.to_string();
                    (WorkerOutcome::Error(message.clone()), message)
                }
            };
            let _ = sender.send(ProgressEvent::Finished {
                lines: vec![speech.clone()],
                speech,
                outcome,
            });
            PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
        },
    );
    // The dialog returns to the list, but the user may have started in the filter field.
    if !focus.is_null() && windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled(focus) != 0 {
        SetFocus(focus);
    }
    if !matches!(dialog, Ok(WorkerOutcome::Success)) {
        canceled.store(true, Ordering::Relaxed);
    }
    match dialog? {
        WorkerOutcome::Success => Ok(result.lock().unwrap_or_else(std::sync::PoisonError::into_inner).take()),
        WorkerOutcome::Canceled => Ok(None),
        WorkerOutcome::Error(message) => Err(io::Error::other(message)),
    }
}

// Runs an operation that changes a server. Unlike run_read_only_worker it waits for the
// real result even after cancellation. The caller reports the result, so the window closes
// without speech.
unsafe fn run_server_worker(
    owner: HWND,
    title: &str,
    lines: Vec<String>,
    nvda: &NvdaController,
    action: impl FnOnce(&AtomicBool) -> io::Result<()> + Send + 'static,
) -> io::Result<()> {
    let result = Arc::new(Mutex::new(None));
    let finished = result.clone();
    let outcome = run_progress_dialog(
        owner,
        title,
        lines,
        Some(nvda),
        ProgressDialogOptions::preparation(),
        move |hwnd, sender, cancel, _| {
            let result = match action(&cancel) {
                // Do not ask for other credentials after the user has given up.
                Err(error) if cancel.load(Ordering::Relaxed) && is_sftp_retry_error(&error) => {
                    Err(io::ErrorKind::Interrupted.into())
                }
                result => result,
            };
            *finished.lock().unwrap_or_else(std::sync::PoisonError::into_inner) = Some(result);
            let _ = sender.send(ProgressEvent::Finished {
                lines: Vec::new(),
                speech: String::new(),
                outcome: WorkerOutcome::Success,
            });
            PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
        },
    )?;
    let result = result.lock().unwrap_or_else(std::sync::PoisonError::into_inner).take();
    result.unwrap_or_else(|| Err(io::Error::other(match outcome {
        WorkerOutcome::Error(message) => message,
        _ => "Nie udało się dokończyć operacji".to_owned(),
    })))
}

unsafe fn run_simple_worker_dialog<F>(
    owner: HWND,
    title: &str,
    initial_lines: Vec<String>,
    nvda: Option<&NvdaController>,
    action: F,
    success_speech: Option<&str>,
) -> io::Result<WorkerOutcome>
where
    F: FnOnce(&AtomicBool) -> io::Result<()> + Send + 'static,
{
    let speech = success_speech.unwrap_or_default().to_string();
    run_progress_dialog(
        owner,
        title,
        initial_lines,
        nvda,
        ProgressDialogOptions { auto_close_on_success: success_speech.is_none(), ..Default::default() },
        move |progress_hwnd, sender, cancel_flag, _conflict_receiver| {
            let result = if cancel_flag.load(Ordering::Relaxed) {
                Err(io::ErrorKind::Interrupted.into())
            } else {
                action(&cancel_flag)
            };
            match result {
                Ok(()) => {
                    let _ = sender.send(ProgressEvent::Finished {
                        lines: vec![speech.clone()],
                        speech,
                        outcome: WorkerOutcome::Success,
                    });
                }
                Err(error) if cancel_flag.load(Ordering::Relaxed) && is_canceled_io_error(&error) => {
                    let _ = sender.send(ProgressEvent::Finished {
                        lines: vec!["Operacja anulowana.".to_string()],
                        speech: "anulowano".to_string(),
                        outcome: WorkerOutcome::Canceled,
                    });
                }
                Err(error) => {
                    let _ = sender.send(ProgressEvent::Finished {
                        lines: vec![format!("Błąd: {error}")],
                        speech: format!("operacja zakończona błędem: {error}"),
                        outcome: WorkerOutcome::Error(error.to_string()),
                    });
                }
            }
            unsafe {
                PostMessageW(progress_hwnd, WM_PROGRESS_EVENT, 0, 0);
            }
        },
    )
}

unsafe fn create_status_bar(parent: HWND) -> Result<HWND,String> {
    use windows_sys::Win32::UI::Controls::{InitCommonControlsEx, INITCOMMONCONTROLSEX, ICC_BAR_CLASSES, CCS_NORESIZE, CCS_NOPARENTALIGN};
    let controls=INITCOMMONCONTROLSEX{dwSize:std::mem::size_of::<INITCOMMONCONTROLSEX>() as u32,dwICC:ICC_BAR_CLASSES};
    if InitCommonControlsEx(&controls)==0 { return Err(last_error_message("Nie można przygotować paska stanu")); }
    let bar=CreateWindowExW(0, wide("msctls_statusbar32").as_ptr(), null(),
        WS_CHILD | WS_VISIBLE | CCS_NORESIZE as u32 | CCS_NOPARENTALIGN as u32, 0,0,0,0,parent,
        IDC_STATUS as HMENU, GetModuleHandleW(null()), null_mut());
    if bar.is_null(){Err(last_error_message("Nie można utworzyć paska stanu"))}else{Ok(bar)}
}

unsafe fn create_static(parent: HWND, id: i32) -> Result<HWND, String> {
    let hwnd = CreateWindowExW(
        0,
        wide("STATIC").as_ptr(),
        wide("").as_ptr(),
        WS_CHILD | WS_VISIBLE,
        0,
        0,
        0,
        0,
        parent,
        id as HMENU,
        GetModuleHandleW(null()),
        null_mut(),
    );
    if hwnd.is_null() {
        Err(last_error_message("nie udało się utworzyć etykiety"))
    } else {
        Ok(hwnd)
    }
}

unsafe fn create_listbox(parent: HWND, id: i32) -> Result<HWND, String> {
    let hwnd = CreateWindowExW(
        WS_EX_CLIENTEDGE,
        wide("LISTBOX").as_ptr(),
        wide("").as_ptr(),
        WS_CHILD | WS_VISIBLE | WS_VSCROLL | WS_TABSTOP | LBS_NOTIFY as u32,
        0,
        0,
        0,
        0,
        parent,
        id as HMENU,
        GetModuleHandleW(null()),
        null_mut(),
    );
    if hwnd.is_null() {
        Err(last_error_message("nie udało się utworzyć listy"))
    } else {
        Ok(hwnd)
    }
}

unsafe fn append_panel_command(menu: HMENU, command: &PanelCommand, shortcuts: &shortcut_bindings::Bindings) {
    AppendMenuW(
        menu,
        MF_STRING,
        usize::from(command.menu_id),
        wide(&command.menu_caption(shortcuts)).as_ptr(),
    );
}

unsafe fn create_context_popup_menu(
    terminal: bool,
    shortcuts: &shortcut_bindings::Bindings,
    cloud_copy_commands: impl Iterator<Item = &'static PanelCommand>,
    cloud_move_commands: impl Iterator<Item = &'static PanelCommand>,
    cloud_windows_command: Option<&'static PanelCommand>,
    cloud_links: bool,
    add_marked_favorites: bool,
) -> HMENU {
    let menu = CreatePopupMenu();
    append_file_menu_core(
        menu, shortcuts, cloud_copy_commands, cloud_move_commands, cloud_windows_command.into_iter(),
        cloud_links, add_marked_favorites,
    );
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    if terminal {
        AppendMenuW(
            menu,
            MF_STRING,
            IDM_TERMINAL as usize,
            wide("Otwórz w terminalu").as_ptr(),
        );
    }
    AppendMenuW(
        menu,
        MF_STRING,
        IDM_EDIT_NETWORK_CONNECTION as usize,
        wide(EDIT_NETWORK_CONNECTION_LABEL).as_ptr(),
    );
    AppendMenuW(
        menu,
        MF_STRING,
        IDM_REMOVE_NETWORK_CONNECTION as usize,
        wide("Usuń połączenie sieciowe").as_ptr(),
    );
    append_panel_command(menu, &panel_commands::REFRESH, shortcuts);
    append_panel_command(menu, &panel_commands::SYSTEM_CONTEXT, shortcuts);
    menu
}

unsafe fn append_file_menu_core(
    menu: HMENU,
    shortcuts: &shortcut_bindings::Bindings,
    cloud_copy_commands: impl Iterator<Item = &'static PanelCommand>,
    cloud_move_commands: impl Iterator<Item = &'static PanelCommand>,
    cloud_windows_commands: impl Iterator<Item = &'static PanelCommand>,
    cloud_links: bool,
    add_marked_favorites: bool,
) {
    append_panel_command(menu, &panel_commands::OPEN_SELECTED, shortcuts);
    append_panel_command(menu, &panel_commands::RENAME, shortcuts);
    append_file_transfers(menu, shortcuts, cloud_copy_commands, cloud_move_commands);
    append_panel_command(menu, &panel_commands::NEW_FOLDER, shortcuts);
    append_panel_command(menu, &panel_commands::NEW_TEXT_FILE, shortcuts);
    append_panel_command(menu, &panel_commands::DELETE, shortcuts);
    append_panel_command(menu, &panel_commands::DELETE_PERMANENTLY, shortcuts);
    append_panel_command(menu, &panel_commands::UNDO_FILE_OPERATION, shortcuts);
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    append_panel_command(menu, &panel_commands::FILE_PREVIEW, shortcuts);
    append_panel_command(menu, &panel_commands::EDIT_FILE, shortcuts);
    append_panel_command(menu, &panel_commands::FILE_APPS, shortcuts);
    append_panel_command(menu, &panel_commands::QUICK_FILE_APP, shortcuts);
    append_panel_command(menu, &panel_commands::WINDOWS_OPEN_WITH, shortcuts);
    append_panel_command(menu, &panel_commands::CONVERT_DOCUMENT, shortcuts);
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    append_panel_command(menu, &panel_commands::FAVORITES, shortcuts);
    append_panel_command(menu, &panel_commands::TOGGLE_FAVORITE, shortcuts);
    if add_marked_favorites {
        AppendMenuW(menu, MF_STRING, IDM_ADD_TO_FAVORITES as usize, wide("Dodaj zaznaczone do ulubionych").as_ptr());
    }
    append_panel_command(menu, &panel_commands::DEFER_FILES, shortcuts);
    append_panel_command(menu, &panel_commands::DEFERRED_FILES, shortcuts);
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    append_panel_command(menu, &panel_commands::WINDOWS_SHARE, shortcuts);
    if cloud_links {
        append_panel_command(menu, &panel_commands::CLOUD_LINKS, shortcuts);
    }
    for command in cloud_windows_commands {
        append_panel_command(menu, command, shortcuts);
    }
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    append_panel_command(menu, &panel_commands::FILE_DATES, shortcuts);
    append_panel_command(menu, &panel_commands::READ_CONTAINING_FOLDER, shortcuts);
    append_panel_command(menu, &panel_commands::PREVIEW, shortcuts);
    append_panel_command(menu, &panel_commands::COPY_PATH, shortcuts);
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    for &(id, name, _) in command_context::ARCHIVE_MENU_COMMANDS {
        AppendMenuW(menu, MF_STRING, usize::from(id), wide(name).as_ptr());
    }
    append_panel_command(menu, &panel_commands::EXTRACT_ARCHIVE, shortcuts);
    append_panel_command(menu, &panel_commands::CREATE_ARCHIVE, shortcuts);
    AppendMenuW(
        menu,
        MF_STRING,
        IDM_JOIN_SPLIT_ARCHIVE as usize,
        wide(JOIN_SPLIT_ARCHIVE_LABEL).as_ptr(),
    );
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    AppendMenuW(
        menu,
        MF_STRING,
        IDM_CHECKSUM_CREATE as usize,
        wide(CHECKSUM_CREATE_LABEL).as_ptr(),
    );
    AppendMenuW(
        menu,
        MF_STRING,
        IDM_CHECKSUM_VERIFY as usize,
        wide(CHECKSUM_VERIFY_LABEL).as_ptr(),
    );
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    append_panel_command(menu, &panel_commands::PROPERTIES, shortcuts);
    append_panel_command(menu, &panel_commands::FILE_DETAILS, shortcuts);
    AppendMenuW(
        menu,
        MF_STRING,
        IDM_PERMISSIONS as usize,
        wide("Uprawnienia").as_ptr(),
    );
    AppendMenuW(menu, MF_SEPARATOR, 0, null());
    append_panel_command(menu, &panel_commands::REVEAL_IN_EXPLORER, shortcuts);
}

unsafe fn append_file_transfers(
    menu: HMENU,
    shortcuts: &shortcut_bindings::Bindings,
    cloud_copy_commands: impl Iterator<Item = &'static PanelCommand>,
    cloud_move_commands: impl Iterator<Item = &'static PanelCommand>,
) {
    for command in [
        &panel_commands::COPY,
        &panel_commands::MOVE,
        &panel_commands::COPY_TO_FOLDER,
        &panel_commands::MOVE_TO_FOLDER,
        &panel_commands::PASTE_TO_FOLDER,
    ] {
        append_panel_command(menu, command, shortcuts);
    }
    append_cloud_transfer_menu(menu, "Kopiuj do chmury", cloud_copy_commands, shortcuts);
    append_cloud_transfer_menu(menu, "Przenieś do chmury", cloud_move_commands, shortcuts);
}

unsafe fn append_cloud_transfer_menu(
    parent: HMENU,
    title: &str,
    commands: impl Iterator<Item = &'static PanelCommand>,
    shortcuts: &shortcut_bindings::Bindings,
) {
    let mut commands = commands.peekable();
    if commands.peek().is_none() {
        return;
    }
    let submenu = CreatePopupMenu();
    if submenu.is_null() {
        return;
    }
    for command in commands {
        let provider = match command.action {
            PanelAction::CopyToCloud(provider) | PanelAction::MoveToCloud(provider) => provider,
            _ => continue,
        };
        let binding = shortcuts.labels(command.action);
        let caption = if binding.is_empty() {
            provider.name().to_owned()
        } else {
            format!("{}\t{binding}", provider.name())
        };
        AppendMenuW(submenu, MF_STRING, usize::from(command.menu_id), wide(&caption).as_ptr());
    }
    if AppendMenuW(parent, MF_POPUP | MF_STRING, submenu as usize, wide(title).as_ptr()) == 0 {
        DestroyMenu(submenu);
    }
}

#[repr(C)]
struct IUnknownVtbl {
    query_interface: unsafe extern "system" fn(
        this: *mut c_void,
        iid: *const GUID,
        interface: *mut *mut c_void,
    ) -> i32,
    add_ref: unsafe extern "system" fn(this: *mut c_void) -> u32,
    release: unsafe extern "system" fn(this: *mut c_void) -> u32,
}

#[repr(C)]
struct IShellFolderVtbl {
    parent: IUnknownVtbl,
    parse_display_name: usize,
    enum_objects: usize,
    bind_to_object: usize,
    bind_to_storage: usize,
    compare_ids: usize,
    create_view_object: usize,
    get_attributes_of: usize,
    get_ui_object_of: unsafe extern "system" fn(
        this: *mut c_void,
        hwnd_owner: HWND,
        cidl: u32,
        apidl: *const *const ITEMIDLIST,
        riid: *const GUID,
        reserved: *mut u32,
        object: *mut *mut c_void,
    ) -> i32,
    get_display_name_of: usize,
    set_name_of: usize,
}

#[repr(C)]
struct IContextMenuVtbl {
    parent: IUnknownVtbl,
    query_context_menu: unsafe extern "system" fn(
        this: *mut c_void,
        menu: HMENU,
        index_menu: u32,
        id_cmd_first: u32,
        id_cmd_last: u32,
        flags: u32,
    ) -> i32,
    invoke_command:
        unsafe extern "system" fn(this: *mut c_void, command: *const CMINVOKECOMMANDINFO) -> i32,
    get_command_string: usize,
}

#[repr(C)]
struct IShellLinkWVtbl {
    parent: IUnknownVtbl,
    get_path: unsafe extern "system" fn(
        this: *mut c_void,
        file: *mut u16,
        max_path: i32,
        find_data: *mut c_void,
        flags: u32,
    ) -> i32,
    get_id_list: usize,
    set_id_list: usize,
    get_description: usize,
    set_description: usize,
    get_working_directory: usize,
    set_working_directory: usize,
    get_arguments: usize,
    set_arguments: usize,
    get_hotkey: usize,
    set_hotkey: usize,
    get_show_cmd: usize,
    set_show_cmd: usize,
    get_icon_location: usize,
    set_icon_location: usize,
    set_relative_path: usize,
    resolve: usize,
    set_path: usize,
}

#[repr(C)]
struct IPersistFileVtbl {
    parent: IUnknownVtbl,
    get_class_id: usize,
    is_dirty: usize,
    load: unsafe extern "system" fn(this: *mut c_void, file_name: *const u16, mode: u32) -> i32,
    save: usize,
    save_completed: usize,
    get_cur_file: usize,
}

const IID_ISHELLFOLDER: GUID = GUID {
    data1: 0x000214E6,
    data2: 0x0000,
    data3: 0x0000,
    data4: [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
};

const IID_ICONTEXTMENU: GUID = GUID {
    data1: 0x000214E4,
    data2: 0x0000,
    data3: 0x0000,
    data4: [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
};

const IID_ISHELLLINKW: GUID = GUID {
    data1: 0x000214F9,
    data2: 0x0000,
    data3: 0x0000,
    data4: [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
};

const IID_IPERSISTFILE: GUID = GUID {
    data1: 0x0000010B,
    data2: 0x0000,
    data3: 0x0000,
    data4: [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
};

struct ComApartment {
    initialized: bool,
}

impl ComApartment {
    unsafe fn new() -> io::Result<Self> {
        let result = CoInitializeEx(
            null(),
            (COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE) as u32,
        );
        if result < 0 {
            Err(io::Error::other(format!(
                "nie udało się zainicjować COM: 0x{result:08X}"
            )))
        } else {
            Ok(Self { initialized: true })
        }
    }
}

impl Drop for ComApartment {
    fn drop(&mut self) {
        if self.initialized {
            unsafe {
                CoUninitialize();
            }
        }
    }
}

unsafe fn release_com(ptr: *mut c_void) {
    if ptr.is_null() {
        return;
    }
    let vtable = *(ptr as *mut *const IUnknownVtbl);
    ((*vtable).release)(ptr);
}

struct ComInterfacePtr(*mut c_void);

impl ComInterfacePtr {
    fn new(ptr: *mut c_void) -> io::Result<Self> {
        if ptr.is_null() {
            Err(io::Error::other("COM zwrócił pusty wskaźnik"))
        } else {
            Ok(Self(ptr))
        }
    }

    fn as_ptr(&self) -> *mut c_void {
        self.0
    }
}

impl Drop for ComInterfacePtr {
    fn drop(&mut self) {
        unsafe {
            release_com(self.0);
        }
    }
}

fn infer_file_type(name: &str) -> String {
    Path::new(name)
        .extension()
        .map(|extension| extension.to_string_lossy().to_lowercase())
        .filter(|extension| !extension.is_empty())
        .unwrap_or_else(|| "plik".to_string())
}

fn is_windows_shortcut_name(name: &str) -> bool {
    Path::new(name)
        .extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| extension.eq_ignore_ascii_case("lnk"))
        .unwrap_or(false)
}

fn is_windows_shortcut_path(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| extension.eq_ignore_ascii_case("lnk"))
        .unwrap_or(false)
}

fn resolve_local_symlink_path(link_path: &Path, target: &Path) -> PathBuf {
    if target.is_absolute() {
        target.to_path_buf()
    } else {
        link_path
            .parent()
            .unwrap_or_else(|| Path::new(""))
            .join(target)
    }
}

fn normalize_remote_path_text(path: &str) -> PathBuf {
    let absolute = path.starts_with('/');
    let mut parts = Vec::new();
    for part in path.replace('\\', "/").split('/') {
        match part {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            value => parts.push(value.to_string()),
        }
    }

    let mut normalized = if absolute {
        String::from("/")
    } else {
        String::new()
    };
    normalized.push_str(&parts.join("/"));
    if normalized.is_empty() {
        normalized.push('.');
    }
    PathBuf::from(normalized)
}

fn resolve_remote_symlink_path(link_path: &Path, target: &Path) -> PathBuf {
    let target_text = remote_shell_path(target);
    if target_text.starts_with('/') {
        return normalize_remote_path_text(&target_text);
    }

    let parent = link_path
        .parent()
        .map(remote_shell_path)
        .unwrap_or_else(|| "/".to_string());
    let combined = if parent == "/" || parent.is_empty() {
        format!("/{target_text}")
    } else {
        format!("{}/{}", parent.trim_end_matches('/'), target_text)
    };
    normalize_remote_path_text(&combined)
}

fn resolve_windows_shortcut(path: &Path) -> io::Result<PathBuf> {
    unsafe {
        let _com = ComApartment::new()?;
        let mut shell_link_ptr = null_mut();
        let create_result = CoCreateInstance(
            &ShellLink,
            null_mut(),
            CLSCTX_INPROC_SERVER,
            &IID_ISHELLLINKW,
            &mut shell_link_ptr,
        );
        if create_result < 0 {
            return Err(io::Error::other(format!(
                "nie udało się utworzyć ShellLink: 0x{create_result:08X}"
            )));
        }
        let shell_link = ComInterfacePtr::new(shell_link_ptr)?;

        let shell_link_vtable = *(shell_link.as_ptr() as *mut *const IUnknownVtbl);
        let mut persist_file_ptr = null_mut();
        let query_result = ((*shell_link_vtable).query_interface)(
            shell_link.as_ptr(),
            &IID_IPERSISTFILE,
            &mut persist_file_ptr,
        );
        if query_result < 0 {
            return Err(io::Error::other(format!(
                "nie udało się odczytać IPersistFile: 0x{query_result:08X}"
            )));
        }
        let persist_file = ComInterfacePtr::new(persist_file_ptr)?;

        let shortcut_path = path_wide(path);
        let persist_vtable = *(persist_file.as_ptr() as *mut *const IPersistFileVtbl);
        let load_result =
            ((*persist_vtable).load)(persist_file.as_ptr(), shortcut_path.as_ptr(), STGM_READ);
        if load_result < 0 {
            return Err(io::Error::other(format!(
                "nie udało się wczytać skrótu: 0x{load_result:08X}"
            )));
        }

        let mut target = vec![0u16; 32768];
        let shell_link_vtable = *(shell_link.as_ptr() as *mut *const IShellLinkWVtbl);
        let get_result = ((*shell_link_vtable).get_path)(
            shell_link.as_ptr(),
            target.as_mut_ptr(),
            target.len() as i32,
            null_mut(),
            SLGP_UNCPRIORITY as u32,
        );
        if get_result < 0 {
            return Err(io::Error::other(format!(
                "nie udało się odczytać celu skrótu: 0x{get_result:08X}"
            )));
        }

        let len = target
            .iter()
            .position(|ch| *ch == 0)
            .unwrap_or(target.len());
        if len == 0 {
            return Err(io::Error::other("skrót nie zawiera celu pliku"));
        }
        Ok(PathBuf::from(String::from_utf16_lossy(&target[..len])))
    }
}

fn local_path_is_directory(path: &Path) -> bool {
    unsafe {
        let attrs = GetFileAttributesW(path_wide(path).as_ptr());
        if attrs != INVALID_FILE_ATTRIBUTES {
            return attrs & FILE_ATTRIBUTE_DIRECTORY != 0;
        }
    }
    path.is_dir()
}

fn remote_client_path_is_directory(client: &mut RemoteClient, path: &Path) -> io::Result<bool> {
    match client.stat(path) {
        Ok(entry) if entry.is_dir() => return Ok(true),
        // FTP and WebDAV already named the type, and many servers list a file as well.
        Ok(entry) if entry.is_file() && matches!(client, RemoteClient::Ftp(_) | RemoteClient::WebDav(..)) => {
            return Ok(false);
        }
        Ok(_) => {}
        Err(error) if is_not_found_error(&error) => return Ok(false),
        Err(error) => return Err(error),
    }

    match client.list_dir(path) {
        Ok(_) => Ok(true),
        Err(error)
            if is_not_found_error(&error)
                || error.to_string().to_lowercase().contains("not a directory")
                || error.to_string().to_lowercase().contains("notdir") =>
        {
            Ok(false)
        }
        Err(_) => Ok(false),
    }
}

struct RemoteTarget {
    path: PathBuf,
    directory: bool,
    /// Still open, so that reading the file does not have to connect again.
    client: Option<RemoteClient>,
}

fn inspect_remote_target(remote: &RemoteLocation, initial: &Path, link: bool) -> io::Result<RemoteTarget> {
    if is_sftp_sudo_location(remote) {
        let (kind, _) = stat_sftp_path_via_sudo(remote, initial)?;
        if link && kind == SudoItemKind::DanglingLink {
            return Err(broken_sudo_link(initial));
        }
        return Ok(RemoteTarget {
            path: initial.to_path_buf(),
            directory: kind.is_navigable_directory(),
            client: None,
        });
    }

    let mut client = connect_remote_client(&remote.resource)?;
    let mut path = initial.to_path_buf();
    let result = (|| {
        if !link {
            return remote_client_path_is_directory(&mut client, &path);
        }
        for _ in 0..8 {
            let entry = client.stat(&path)?;
            if entry.metadata().is_symlink() {
                if let Some(next_target) = &entry.metadata().symlink {
                    path = resolve_remote_symlink_path(&path, next_target);
                    continue;
                }
            }
            return Ok(entry.is_dir() || remote_client_path_is_directory(&mut client, &path)?);
        }
        Err(io::Error::other(
            "zbyt wiele zagnieżdżonych linków symbolicznych",
        ))
    })();
    if !matches!(result, Ok(false)) {
        client.disconnect();
    }
    result.map(|directory| RemoteTarget { path, directory, client: (!directory).then_some(client) })
}

fn polish_month(month: u16) -> &'static str {
    match month {
        1 => "stycznia",
        2 => "lutego",
        3 => "marca",
        4 => "kwietnia",
        5 => "maja",
        6 => "czerwca",
        7 => "lipca",
        8 => "sierpnia",
        9 => "września",
        10 => "października",
        11 => "listopada",
        12 => "grudnia",
        _ => "nieznanego miesiąca",
    }
}

fn filetime_from_u64(value: u64) -> FILETIME {
    FILETIME {
        dwLowDateTime: value as u32,
        dwHighDateTime: (value >> 32) as u32,
    }
}

fn format_filetime_label(value: u64) -> Option<String> {
    if value == 0 {
        return None;
    }

    unsafe {
        let filetime = filetime_from_u64(value);
        let mut local_filetime = FILETIME {
            dwLowDateTime: 0,
            dwHighDateTime: 0,
        };
        if FileTimeToLocalFileTime(&filetime, &mut local_filetime) == 0 {
            return None;
        }

        let mut local_time = SYSTEMTIME {
            wYear: 0,
            wMonth: 0,
            wDayOfWeek: 0,
            wDay: 0,
            wHour: 0,
            wMinute: 0,
            wSecond: 0,
            wMilliseconds: 0,
        };
        if FileTimeToSystemTime(&local_filetime, &mut local_time) == 0 {
            return None;
        }

        Some(format!(
            "{} {} {} roku {:02}:{:02}",
            local_time.wDay,
            polish_month(local_time.wMonth),
            local_time.wYear,
            local_time.wHour,
            local_time.wMinute
        ))
    }
}

fn format_system_time_label(value: SystemTime) -> Option<String> {
    let duration = value.duration_since(UNIX_EPOCH).ok()?;
    let windows_epoch_offset = 11_644_473_600u64;
    let total_100ns = duration
        .as_secs()
        .checked_add(windows_epoch_offset)?
        .checked_mul(10_000_000)?
        .checked_add((duration.subsec_nanos() / 100) as u64)?;
    format_filetime_label(total_100ns)
}

fn sanitize_file_component(value: &str) -> String {
    let mut output = String::with_capacity(value.len());
    for ch in value.chars() {
        if ch.is_ascii_alphanumeric() || matches!(ch, '-' | '_' | '.') {
            output.push(ch);
        } else {
            output.push('_');
        }
    }
    if output.is_empty() {
        "remote".to_string()
    } else {
        output
    }
}

unsafe fn open_properties_sheet(
    owner: HWND,
    path: &Path,
    page_name: Option<&str>,
) -> io::Result<()> {
    let target = path_wide(path);
    let page = page_name.map(wide);
    let page_ptr = page.as_ref().map_or(null(), |text| text.as_ptr());
    if SHObjectProperties(owner, SHOP_FILEPATH as u32, target.as_ptr(), page_ptr) == 0 {
        Err(io::Error::other(format!(
            "system nie otworzył właściwości dla {}",
            path.display()
        )))
    } else {
        Ok(())
    }
}

#[derive(Clone, Copy)]
enum ShellMenuMode {
    Windows,
    Provider(cloud_folders::Provider),
    Links(cloud_folders::Provider),
}

enum ShellMenuSelection {
    Canceled,
    Invoked,
    Rename,
    NoLinks(cloud_folders::Provider),
    ProviderMenu(cloud_folders::Provider),
}

unsafe fn show_shell_context_menu(
    owner: HWND,
    anchor_hwnd: HWND,
    targets: &[PathBuf],
    mode: ShellMenuMode,
) -> io::Result<ShellMenuSelection> {
    if targets.is_empty() {
        return Err(io::Error::other("brak elementów"));
    }

    let _com = ComApartment::new()?;
    let mut parent_folder: *mut c_void = null_mut();
    let absolute_pidls = targets.iter().map(|target| windows_actions::ShellItemId::parse(target))
        .collect::<io::Result<Vec<_>>>()?;
    let mut child_pidls = Vec::<*const ITEMIDLIST>::with_capacity(targets.len());

    for (target, item) in targets.iter().zip(&absolute_pidls) {
        let mut current_parent: *mut c_void = null_mut();
        let mut child_pidl: *mut ITEMIDLIST = null_mut();
        let bind_result = SHBindToParent(
            item.as_ptr(),
            &IID_ISHELLFOLDER,
            &mut current_parent,
            &mut child_pidl,
        );
        if bind_result < 0 || current_parent.is_null() || child_pidl.is_null() {
            if !current_parent.is_null() {
                release_com(current_parent);
            }
            if !parent_folder.is_null() {
                release_com(parent_folder);
            }
            return Err(io::Error::other(format!(
                "nie udało się przygotować menu dla {}",
                target.display()
            )));
        }

        if parent_folder.is_null() {
            parent_folder = current_parent;
        } else {
            release_com(current_parent);
        }

        child_pidls.push(child_pidl as *const ITEMIDLIST);
    }

    let mut context_menu_ptr: *mut c_void = null_mut();
    let folder_vtable = *(parent_folder as *mut *const IShellFolderVtbl);
    let ui_result = ((*folder_vtable).get_ui_object_of)(
        parent_folder,
        owner,
        child_pidls.len() as u32,
        child_pidls.as_ptr(),
        &IID_ICONTEXTMENU,
        null_mut(),
        &mut context_menu_ptr,
    );

    if ui_result < 0 || context_menu_ptr.is_null() {
        release_com(parent_folder);
        return Err(io::Error::other(
            "nie udało się otworzyć menu kontekstowego Windows",
        ));
    }

    let menu = CreatePopupMenu();
    if menu.is_null() {
        release_com(context_menu_ptr);
        release_com(parent_folder);
        return Err(io::Error::last_os_error());
    }
    let context_vtable = *(context_menu_ptr as *mut *const IContextMenuVtbl);
    let rename_flag = if targets.len() == 1 { CMF_CANRENAME } else { 0 };
    let query_result = ((*context_vtable).query_context_menu)(
        context_menu_ptr,
        menu,
        0,
        windows_actions::SHELL_FIRST_COMMAND,
        windows_actions::SHELL_LAST_COMMAND,
        CMF_NORMAL | CMF_EXPLORE | rename_flag,
    );
    if query_result < 0 {
        DestroyMenu(menu);
        release_com(context_menu_ptr);
        release_com(parent_folder);
        return Err(io::Error::other("system nie zbudował menu kontekstowego"));
    }

    let mut rect: RECT = std::mem::zeroed();
    GetWindowRect(anchor_hwnd, &mut rect);
    let point = (rect.left + 24, rect.top + 24);
    let selection = (|| {
        let select_first = !matches!(mode, ShellMenuMode::Windows);
        let command = match mode {
            ShellMenuMode::Links(provider) => {
                if let Some(command) = windows_actions::cloud_copy_command(menu, provider, context_menu_ptr) {
                    command
                } else {
                    let Some(popup) = windows_actions::cloud_link_popup(menu, provider, context_menu_ptr) else {
                        return Ok(ShellMenuSelection::NoLinks(provider));
                    };
                    let command = windows_actions::track_shell_menu(owner, point, popup, null_mut(), select_first);
                    DestroyMenu(popup);
                    if command == windows_actions::PROVIDER_MENU_ID {
                        return Ok(ShellMenuSelection::ProviderMenu(provider));
                    }
                    command
                }
            }
            ShellMenuMode::Provider(provider) => {
                let submenu = windows_actions::cloud_shell_submenu(menu, provider, context_menu_ptr);
                let google = if submenu.is_none() && provider == cloud_folders::Provider::GoogleDrive {
                    windows_actions::google_provider_commands(menu)
                } else { None };
                if let Some(popup) = google.or_else(|| windows_actions::storage_commands(menu, provider, submenu)) {
                    windows_actions::track_shell_menu(owner, point, popup.menu, context_menu_ptr, select_first)
                } else if let Some(submenu) = submenu {
                    windows_actions::track_shell_menu(owner, point, submenu, context_menu_ptr, select_first)
                } else {
                    windows_actions::track_shell_menu(owner, point, menu, context_menu_ptr, select_first)
                }
            }
            ShellMenuMode::Windows => windows_actions::track_shell_menu(owner, point, menu, context_menu_ptr, select_first),
        };

        if command == 0 {
            return Ok(ShellMenuSelection::Canceled);
        }
        if !(windows_actions::SHELL_FIRST_COMMAND..=windows_actions::SHELL_LAST_COMMAND).contains(&command) {
            return Err(io::Error::other("Windows zwrócił nieznane polecenie menu"));
        }
        let offset = command - windows_actions::SHELL_FIRST_COMMAND;
        if !matches!(mode, ShellMenuMode::Links(_)) && windows_actions::shell_command_is_rename(context_menu_ptr, offset) {
            return Ok(ShellMenuSelection::Rename);
        }
        let invoke = CMINVOKECOMMANDINFO {
            cbSize: std::mem::size_of::<CMINVOKECOMMANDINFO>() as u32,
            fMask: 0,
            hwnd: owner,
            lpVerb: offset as usize as *const u8,
            lpParameters: null(),
            lpDirectory: null(),
            nShow: SW_SHOW,
            dwHotKey: 0,
            hIcon: null_mut(),
        };
        let invoke_result = ((*context_vtable).invoke_command)(context_menu_ptr, &invoke);
        if invoke_result < 0 {
            Err(io::Error::other(
                "nie udało się wykonać polecenia systemowego menu",
            ))
        } else {
            Ok(ShellMenuSelection::Invoked)
        }
    })();

    DestroyMenu(menu);
    release_com(context_menu_ptr);
    release_com(parent_folder);
    selection
}

const fn pack_dialog_button_ids(default_id: i32, cancel_id: i32) -> usize {
    ((default_id as usize) << 16) | (cancel_id as u16 as usize)
}

fn dialog_lines(text: &str) -> Vec<String> {
    let lines = text
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty())
        .map(ToString::to_string)
        .collect::<Vec<_>>();
    if lines.is_empty() {
        vec![text.to_string()]
    } else {
        lines
    }
}

fn dialog_list_height(line_count: usize) -> i32 {
    (line_count.max(1) as i32 * 22 + 8).clamp(40, 180)
}

fn make_access_label(text: &str) -> String {
    if text.contains('&') {
        return text.to_string();
    }
    let mut inserted = false;
    let mut result = String::with_capacity(text.len() + 1);
    for ch in text.chars() {
        if !inserted && ch.is_alphabetic() {
            result.push('&');
            inserted = true;
        }
        result.push(ch);
    }
    if inserted { result } else { format!("&{text}") }
}

unsafe fn populate_listbox_lines(hwnd: HWND, lines: &[String]) {
    SendMessageW(hwnd, LB_RESETCONTENT, 0, 0);
    for line in lines {
        let text = wide(line);
        SendMessageW(hwnd, LB_ADDSTRING, 0, text.as_ptr() as LPARAM);
    }
    if !lines.is_empty() {
        SendMessageW(hwnd, LB_SETCURSEL, 0, 0);
    }
}

fn progress_lines_text(lines: &[String], current_line: usize) -> String {
    if lines.is_empty() {
        return "Brak informacji o postępie.".to_string();
    }

    lines
        .iter()
        .enumerate()
        .map(|(index, line)| {
            if index == current_line {
                format!("> {line}")
            } else {
                format!("  {line}")
            }
        })
        .collect::<Vec<_>>()
        .join("\r\n")
}

unsafe fn set_progress_text(hwnd: HWND, lines: &[String], current_line: usize) {
    let text = progress_lines_text(lines, current_line);
    SetWindowTextW(hwnd, wide(&text).as_ptr());
}

fn format_duration(duration: Duration) -> String {
    let total_seconds = duration.as_secs();
    let hours = total_seconds / 3600;
    let minutes = (total_seconds % 3600) / 60;
    let seconds = total_seconds % 60;
    if hours > 0 {
        format!("{hours:02}:{minutes:02}:{seconds:02}")
    } else {
        format!("{minutes:02}:{seconds:02}")
    }
}

fn format_rate(bytes_per_second: f64) -> String {
    if !bytes_per_second.is_finite() || bytes_per_second <= 0.0 {
        "0 B/s".to_string()
    } else {
        format!("{}/s", format_bytes(bytes_per_second.round() as u64))
    }
}

fn build_progress_lines(
    action: &str,
    status: &str,
    current: Option<&Path>,
    destination: Option<&Path>,
    processed: ItemCounts,
    total: ItemCounts,
    elapsed: Duration,
) -> Vec<String> {
    build_measured_progress_lines(
        action,
        status,
        current,
        destination,
        progress_io::PublicationProgress::default().measure(processed, total),
        elapsed,
    )
}

fn build_measured_progress_lines(
    action: &str,
    status: &str,
    current: Option<&Path>,
    destination: Option<&Path>,
    measured: progress_io::Measurements,
    elapsed: Duration,
) -> Vec<String> {
    let percent = measured.percent
        .map(|v| format!("{v}%"))
        .unwrap_or_else(|| "nieznany".to_string());
    let processed = measured.transferred;
    let total = measured.total;
    let elapsed_seconds = elapsed.as_secs_f64();
    let speed = if elapsed_seconds > 0.0 {
        processed.bytes as f64 / elapsed_seconds
    } else {
        0.0
    };
    let remaining = total.bytes.saturating_sub(processed.bytes);
    let eta = if remaining > 0 && speed > 0.0 {
        Some(Duration::from_secs_f64(remaining as f64 / speed))
    } else {
        None
    };
    let mut lines = vec![
        format!("Operacja: {action}"),
        status.to_string(),
        format!("Procent: {percent}"),
        format!(
            "Dane: {} z {}",
            format_bytes(processed.bytes),
            format_bytes(total.bytes)
        ),
        format!("Prędkość: {}", format_rate(speed)),
        format!("Czas trwania: {}", format_duration(elapsed)),
        format!(
            "Pozostało: {}",
            eta.map(format_duration)
                .unwrap_or_else(|| "nieznane".to_string())
        ),
    ];
    if total.files != 0 || measured.saved.files != 0 {
        lines.push(format!("Pliki: {} z {}", measured.saved.files, total.files));
    }
    if total.directories != 0 || measured.saved.directories != 0 {
        lines.push(format!("Katalogi: {} z {}", measured.saved.directories, total.directories));
    }
    if let Some(path) = current {
        lines.insert(2, format!("Bieżący element: {}", path.display()));
    }
    if let Some(path) = destination {
        lines.insert(3, format!("Cel: {}", path.display()));
    }
    lines
}

fn protect_secret(secret: &str) -> io::Result<String> {
    if secret.is_empty() {
        return Ok(String::new());
    }
    let mut input_bytes = secret.as_bytes().to_vec();
    let input = CRYPT_INTEGER_BLOB {
        cbData: input_bytes.len() as u32,
        pbData: input_bytes.as_mut_ptr(),
    };
    let mut output = CRYPT_INTEGER_BLOB {
        cbData: 0,
        pbData: null_mut(),
    };
    let ok = unsafe {
        CryptProtectData(
            &input,
            null(),
            null(),
            null(),
            null(),
            CRYPTPROTECT_UI_FORBIDDEN,
            &mut output,
        )
    };
    if ok == 0 {
        let error_code = unsafe { GetLastError() };
        return Err(io::Error::other(format!(
            "nie udało się zaszyfrować danych: {}",
            error_code
        )));
    }
    let bytes = unsafe { std::slice::from_raw_parts(output.pbData, output.cbData as usize) };
    let encoded = hex_encode(bytes);
    unsafe {
        LocalFree(output.pbData as _);
    }
    Ok(encoded)
}

fn unprotect_secret(secret: &str) -> Option<String> {
    if secret.is_empty() {
        return Some(String::new());
    }
    let mut encrypted = hex_decode(secret).ok()?;
    let input = CRYPT_INTEGER_BLOB {
        cbData: encrypted.len() as u32,
        pbData: encrypted.as_mut_ptr(),
    };
    let mut output = CRYPT_INTEGER_BLOB {
        cbData: 0,
        pbData: null_mut(),
    };
    let ok = unsafe {
        CryptUnprotectData(
            &input,
            null_mut(),
            null(),
            null(),
            null(),
            CRYPTPROTECT_UI_FORBIDDEN,
            &mut output,
        )
    };
    if ok == 0 {
        return None;
    }
    let bytes = unsafe { std::slice::from_raw_parts(output.pbData, output.cbData as usize) };
    let text = String::from_utf8(bytes.to_vec()).ok();
    unsafe {
        LocalFree(output.pbData as _);
    }
    text
}

fn hex_encode(bytes: &[u8]) -> String {
    const HEX: &[u8; 16] = b"0123456789abcdef";
    let mut output = String::with_capacity(bytes.len() * 2);
    for byte in bytes {
        output.push(HEX[(byte >> 4) as usize] as char);
        output.push(HEX[(byte & 0x0f) as usize] as char);
    }
    output
}

fn hex_decode(text: &str) -> Result<Vec<u8>, ()> {
    if !text.len().is_multiple_of(2) {
        return Err(());
    }
    let mut output = Vec::with_capacity(text.len() / 2);
    let bytes = text.as_bytes();
    let mut index = 0usize;
    while index < bytes.len() {
        let high = decode_hex_nibble(bytes[index])?;
        let low = decode_hex_nibble(bytes[index + 1])?;
        output.push((high << 4) | low);
        index += 2;
    }
    Ok(output)
}

fn decode_hex_nibble(value: u8) -> Result<u8, ()> {
    match value {
        b'0'..=b'9' => Ok(value - b'0'),
        b'a'..=b'f' => Ok(value - b'a' + 10),
        b'A'..=b'F' => Ok(value - b'A' + 10),
        _ => Err(()),
    }
}

fn settings_file_path() -> PathBuf {
    let base = std::env::var_os("APPDATA")
        .map(PathBuf::from)
        .or_else(|| std::env::current_dir().ok())
        .unwrap_or_else(|| PathBuf::from("."));
    base.join("AmigaFmNative").join("settings.json")
}

fn is_unc_path(path: &Path) -> bool {
    path.to_string_lossy().starts_with("\\\\")
}

// Asks only about the drive letter, so a server that does not answer cannot block it.
fn is_network_path(path: &Path) -> bool {
    use std::path::{Component, Prefix};
    use windows_sys::Win32::Storage::FileSystem::GetDriveTypeW;
    const DRIVE_REMOTE: u32 = 4;
    is_unc_path(path)
        || matches!(path.components().next(), Some(Component::Prefix(prefix))
            if matches!(prefix.kind(), Prefix::Disk(letter)
                if unsafe { GetDriveTypeW([letter.into(), b':'.into(), b'\\'.into(), 0].as_ptr()) } == DRIVE_REMOTE))
}

// This runs before the window exists. Network locations are checked while loading the panel.
fn panel_location_available_for_startup(location: &PanelLocation) -> bool {
    match location {
        PanelLocation::Media(_) => false,
        PanelLocation::Partition(_) | PanelLocation::PartitionList(_) => false,
        PanelLocation::Filesystem(path) => is_network_path(path) || path.is_dir(),
        PanelLocation::Archive(archive) => is_network_path(&archive.archive_path) || archive.archive_path.exists(),
        PanelLocation::Remote(_) => true,
        PanelLocation::Drives
        | PanelLocation::NetworkResources
        | PanelLocation::FavoriteDirectories
        | PanelLocation::FavoriteFiles => true,
    }
}

fn startup_panel_location(saved: Option<PanelLocation>) -> (PanelLocation, bool) {
    let Some(location) = saved else {
        return (PanelLocation::Drives, false);
    };
    if panel_location_available_for_startup(&location) {
        let fallback_on_load_error = !matches!(location, PanelLocation::Drives);
        (location, fallback_on_load_error)
    } else {
        (PanelLocation::Drives, false)
    }
}

fn last_filesystem_path_for_startup(saved: Option<&PanelLocation>, fallback_dir: &Path) -> PathBuf {
    saved
        .and_then(|location| match location {
            PanelLocation::Filesystem(path) if panel_location_available_for_startup(location) => {
                Some(path.clone())
            }
            PanelLocation::Archive(archive) => archive.archive_path.parent().map(Path::to_path_buf),
            _ => None,
        })
        .unwrap_or_else(|| fallback_dir.to_path_buf())
}

fn load_settings() -> (AppSettings, Option<&'static str>) {
    let path = settings_file_path();
    let staged = settings_io::restore_path(&path);
    let mut notice = None;
    if staged.exists() {
        if read_settings_document(&staged).is_ok() && settings_io::apply_staged_restore(&path).is_ok() {
            let snapshot = fs::read(&path).and_then(|bytes| settings_io::write_settings(&settings_io::recovery_path(&path), &bytes));
            notice = Some(if snapshot.is_ok() {
                "Wczytano konfigurację z pliku"
            } else {
                "Wczytano konfigurację z pliku. Zapis kopii odzyskiwania się nie powiódł"
            });
        } else {
            notice = Some("Nie udało się wczytać wybranej konfiguracji");
        }
    }
    let backup = || read_settings_document(&settings_io::recovery_path(&path));
    let document = match read_settings_document(&path) {
        Ok(current) => {
            if notice.is_none() && current.get("keyboard_shortcuts_version").is_none()
                && let Ok(previous) = backup()
            {
                let mut merged = current.clone();
                if settings_io::restore_legacy_fields(&mut merged, &previous)
                    && let Ok(recovered) = serde_json::from_value::<PersistedAppSettings>(merged)
                {
                    return (recovered.into_runtime(), Some("Odzyskano ustawienia pominięte przez starszą wersję Amiga FM"));
                }
            }
            current
        }
        Err(_) => match backup() {
            Ok(previous) => {
                notice = notice.or(Some("Wczytano ostatnią działającą kopię ustawień"));
                previous
            }
            Err(_) => return (AppSettings::default(), notice.or_else(|| path.exists().then_some("Nie można odczytać ustawień Amiga FM"))),
        },
    };
    let settings = serde_json::from_value::<PersistedAppSettings>(document)
        .map(PersistedAppSettings::into_runtime).unwrap_or_default();
    (settings, notice)
}

fn read_settings_document(path: &Path) -> io::Result<serde_json::Value> {
    let document = settings_io::read_profile(path)?;
    serde_json::from_value::<PersistedAppSettings>(document.clone())
        .map_err(|_| io::Error::other("Nieprawidłowe dane w konfiguracji Amiga FM"))?;
    Ok(document)
}

impl PersistedAppSettings {
    fn into_runtime(self) -> AppSettings {
        let decode_webdav = !self.webdav_paths_decoded;
        let mut network_resources: Vec<_> = self.network_resources.into_iter()
            .map(PersistedNetworkResource::into_runtime).collect();
        let mut favorite_options = self.favorite_options;
        if decode_webdav {
            for resource in &mut network_resources {
                if resource.protocol == NetworkProtocol::WebDav {
                    decode_webdav_default_directory(resource);
                }
            }
            favorite_options.map_webdav_paths(&network_resources, legacy_webdav_path);
        }
        AppSettings {
            view_options: self.view_options,
            favorites: favorites::Favorites {
                directories: self.favorite_directories,
                files: self.favorite_files,
                options: favorite_options,
            },
            file_applications: self.file_applications,
            file_application_groups: self.file_application_groups.validated(),
            keyboard_shortcuts: self.keyboard_shortcuts.from_saved_layout(self.keyboard_shortcuts_version),
            check_updates_on_start: self.check_updates_on_start,
            disable_media_updates: self.disable_media_updates,
            progress_speech: self.progress_speech,
            recent_transfer_destinations: self.recent_transfer_destinations.unwrap_or_else(|| {
                self.recent_transfer_folders.into_iter().map(|path| {
                    transfer_destinations::SavedTransferUse {
                        folder: transfer_destinations::SavedTransferFolder::Local { path },
                        successful_transfers: 0,
                    }
                }).collect()
            }),
            recent_files: self.recent_files.validated(),
            deferred_files: self.deferred_files.validated(),
            excluded_recent_folders: self.excluded_recent_folders.validated(),
            audio_positions: self.audio_positions.into_iter().take(128).collect(),
            quick_filters: self.quick_filters.validated(),
            search_library: self.search_library.validated(),
            assigned_cloud_folders: self.assigned_cloud_folders,
            network_resources,
            discovery_cache: DiscoveryCache::from_persisted(self.discovery_cache),
            left_panel_location: self.left_panel_location.map(|location| location.into_runtime(!decode_webdav)),
            right_panel_location: self.right_panel_location.map(|location| location.into_runtime(!decode_webdav)),
        }
    }
}

fn save_settings_file(settings: &AppSettings) -> io::Result<()> {
    let path = settings_file_path();
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent)?;
    }
    let persisted = persist_app_settings(settings)?;
    let contents = serde_json::to_string_pretty(&persisted)
        .map_err(|error| io::Error::other(error.to_string()))?;
    settings_io::write_changed_settings(&path, contents.as_bytes())?;
    settings_io::write_changed_settings(&settings_io::recovery_path(&path), contents.as_bytes())
}

fn persist_app_settings(settings: &AppSettings) -> io::Result<PersistedAppSettings> {
    let mut favorite_options = settings.favorites.options.clone();
    favorite_options.map_webdav_paths(&settings.network_resources, |_, path| encoded_webdav_path(path));
    Ok(PersistedAppSettings {
        view_options: settings.view_options,
        favorite_directories: settings.favorites.directories.clone(),
        favorite_files: settings.favorites.files.clone(),
        favorite_options,
        file_applications: settings.file_applications.clone(),
        file_application_groups: settings.file_application_groups.clone(),
        keyboard_shortcuts: settings.keyboard_shortcuts.clone(),
        keyboard_shortcuts_version: shortcut_bindings::LAYOUT_VERSION,
        check_updates_on_start: settings.check_updates_on_start,
        disable_media_updates: settings.disable_media_updates,
        progress_speech: settings.progress_speech,
        recent_transfer_folders: settings.recent_transfer_destinations.iter()
            .filter_map(|entry| entry.folder.local_path())
            .map(Path::to_path_buf)
            .collect(),
        recent_transfer_destinations: settings.recent_transfer_destinations.iter()
            .any(|entry| entry.folder.local_path().is_none() || entry.successful_transfers != 0)
            .then(|| settings.recent_transfer_destinations.clone()),
        recent_files: settings.recent_files.clone(),
        deferred_files: settings.deferred_files.clone(),
        excluded_recent_folders: settings.excluded_recent_folders.clone(),
        audio_positions: settings.audio_positions.clone(),
        quick_filters: settings.quick_filters.clone(),
        search_library: settings.search_library.clone(),
        assigned_cloud_folders: settings.assigned_cloud_folders.clone(),
        network_resources: settings
            .network_resources
            .iter()
            .map(PersistedNetworkResource::from_runtime)
            .collect::<io::Result<Vec<_>>>()?,
        webdav_paths_decoded: false,
        discovery_cache: settings.discovery_cache.to_persisted(),
        left_panel_location: settings
            .left_panel_location
            .as_ref()
            .map(PersistedPanelLocation::from_runtime)
            .transpose()?,
        right_panel_location: settings
            .right_panel_location
            .as_ref()
            .map(PersistedPanelLocation::from_runtime)
            .transpose()?,
    })
}

fn build_network_uri(
    scheme: &str,
    host: &str,
    directory: &str,
    resource: &NetworkResource,
) -> String {
    let auth = if resource.anonymous {
        String::new()
    } else if !resource.username.trim().is_empty() {
        format!("{}@", resource.username.trim())
    } else {
        String::new()
    };
    if directory.is_empty() {
        format!("{scheme}://{auth}{host}")
    } else {
        format!("{scheme}://{auth}{host}/{directory}")
    }
}

fn build_http_network_uri(scheme: &str, host: &str, directory: &str) -> String {
    let mut clean_host = host
        .trim()
        .trim_start_matches("http://")
        .trim_start_matches("https://")
        .trim_end_matches('/')
        .to_string();
    if clean_host.is_empty() {
        clean_host = host.trim().to_string();
    }
    if directory.is_empty() {
        format!("{scheme}://{clean_host}")
    } else {
        format!("{scheme}://{clean_host}/{directory}")
    }
}

fn normalize_http_base_url(resource: &NetworkResource) -> io::Result<Url> {
    let host = resource.normalized_host();
    if host.is_empty() {
        return Err(io::Error::other("brak hosta połączenia"));
    }
    let scheme = match resource.protocol {
        NetworkProtocol::Https => "https",
        _ => "http",
    };
    let raw = if host.starts_with("http://") || host.starts_with("https://") {
        host
    } else {
        format!("{scheme}://{host}")
    };
    let mut url = Url::parse(&raw).map_err(|error| io::Error::other(error.to_string()))?;
    if !url.path().ends_with('/') {
        let path = format!("{}/", url.path());
        url.set_path(&path);
    }
    Ok(url)
}

fn http_url_for_path(
    base_url: &Url,
    protocol: NetworkProtocol,
    path: &Path,
    directory: bool,
) -> io::Result<Url> {
    let path = remote_shell_path(path);
    let relative = if protocol == NetworkProtocol::WebDav {
        path.trim_start_matches('/')
    } else {
        path.trim().trim_start_matches('/')
    };
    if relative.is_empty() {
        return Ok(base_url.clone());
    }
    let encoded = encode_uri_path(relative);
    let relative = if directory {
        format!("{}/", encoded.trim_end_matches('/'))
    } else {
        encoded
    };
    base_url
        .join(&relative)
        .map_err(|error| io::Error::other(error.to_string()))
}

fn encode_uri_path(path: &str) -> String {
    let normalized = path.replace('\\', "/");
    let mut encoded = String::with_capacity(normalized.len());
    for byte in normalized.bytes() {
        match byte {
            b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'-' | b'_' | b'.' | b'~' | b'/' => {
                encoded.push(byte as char)
            }
            _ => {
                encoded.push('%');
                encoded.push_str(&format!("{byte:02X}"));
            }
        }
    }
    encoded
}

fn parse_http_directory_listing(
    body: &str,
    current_url: &Url,
    base_url: &Url,
) -> io::Result<Vec<RemoteFile>> {
    let href_regex =
        Regex::new(r#"(?is)<a\s+[^>]*href\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))[^>]*>(.*?)</a>"#)
            .map_err(|error| io::Error::other(error.to_string()))?;
    let mut entries = Vec::new();
    let mut seen = HashSet::new();

    for capture in href_regex.captures_iter(body) {
        let raw_href = [1, 2, 3]
            .iter()
            .filter_map(|index| capture.get(*index))
            .map(|item| item.as_str())
            .next()
            .unwrap_or_default();
        let raw_href = html_unescape_basic(raw_href);
        let href = raw_href.trim();
        if href.is_empty()
            || href.starts_with('#')
            || href.starts_with('?')
            || href.eq_ignore_ascii_case("../")
            || href.eq_ignore_ascii_case("..")
            || href.to_lowercase().starts_with("mailto:")
            || href.to_lowercase().starts_with("javascript:")
        {
            continue;
        }

        let link_text = strip_html_tags(capture.get(4).map(|item| item.as_str()).unwrap_or(""));
        let link_text = html_unescape_basic(link_text.trim());
        if link_text.eq_ignore_ascii_case("parent directory") || link_text == ".." {
            continue;
        }

        let href_for_join = normalize_http_href_for_join(href);
        let resolved = match current_url.join(&href_for_join) {
            Ok(url) => url,
            Err(_) => continue,
        };
        if resolved.scheme() != base_url.scheme()
            || resolved.host_str() != base_url.host_str()
            || resolved.port_or_known_default() != base_url.port_or_known_default()
        {
            continue;
        }
        if resolved.path() == current_url.path() {
            continue;
        }
        let Some(path) = http_logical_path_from_url(base_url, &resolved) else {
            continue;
        };
        if !seen.insert(path.clone()) {
            continue;
        }

        let is_dir = href.trim_end_matches('?').ends_with('/') || resolved.path().ends_with('/');
        let mut metadata = RemoteMetadata::default().file_type(if is_dir {
            RemoteFileType::Directory
        } else {
            RemoteFileType::File
        });
        if !is_dir {
            if let Some(size) = capture
                .get(0)
                .and_then(|anchor| parse_http_listing_size(&body[anchor.end()..]))
            {
                metadata = metadata.size(size);
            }
        }
        entries.push(RemoteFile { path, metadata });
    }

    Ok(entries)
}

fn normalize_http_href_for_join(href: &str) -> String {
    let mut output = String::with_capacity(href.len());
    for ch in href.chars() {
        match ch {
            ' ' => output.push_str("%20"),
            '\t' => output.push_str("%09"),
            '\r' => output.push_str("%0D"),
            '\n' => output.push_str("%0A"),
            _ => output.push(ch),
        }
    }
    output
}

fn parse_http_listing_size(after_anchor: &str) -> Option<u64> {
    if let Some(size) = parse_http_table_cell_size(after_anchor) {
        return Some(size);
    }

    let lower = after_anchor.to_lowercase();
    let mut end = after_anchor.len().min(512);
    for marker in ["\r", "\n", "<br", "</tr", "<tr", "<a "] {
        if let Some(index) = lower.find(marker) {
            end = end.min(index);
        }
    }

    let fragment = &after_anchor[..end];
    let text = html_unescape_basic(&strip_html_tags_to_spaces(fragment)).replace('\u{a0}', " ");
    parse_http_size_text(&text)
}

fn parse_http_table_cell_size(after_anchor: &str) -> Option<u64> {
    let lower = after_anchor.to_lowercase();
    let td_start = lower.find("<td")?;
    let after_td = &after_anchor[td_start..];
    let cell_start = after_td.find('>')? + 1;
    let cell_contents = &after_td[cell_start..];
    let lower_contents = cell_contents.to_lowercase();
    let mut end = cell_contents.len().min(256);
    for marker in ["</td", "<td", "</tr", "<tr", "\r", "\n"] {
        if let Some(index) = lower_contents.find(marker) {
            end = end.min(index);
        }
    }

    let text = html_unescape_basic(&strip_html_tags_to_spaces(&cell_contents[..end]))
        .replace('\u{a0}', " ");
    if text.to_lowercase().contains("folder") {
        return None;
    }
    parse_http_size_text(&text)
}

fn parse_http_size_text(text: &str) -> Option<u64> {
    let tokens = text.split_whitespace().collect::<Vec<_>>();
    let last = tokens
        .last()?
        .trim_matches(|ch: char| ch == ',' || ch == ';');
    if last == "-" {
        return None;
    }

    if is_http_size_unit(last) {
        let value = tokens
            .get(tokens.len().saturating_sub(2))?
            .trim_matches(|ch: char| ch == ',' || ch == ';');
        return parse_http_size_token(&format!("{value}{last}"));
    }

    parse_http_size_token(last)
}

fn parse_http_size_token(token: &str) -> Option<u64> {
    let token = token
        .trim()
        .trim_matches(|ch: char| matches!(ch, '(' | ')' | '[' | ']' | ',' | ';'));
    if token.is_empty() || token == "-" || token.contains(':') || token.contains('-') {
        return None;
    }

    let upper = token.to_ascii_uppercase();
    let suffixes = [
        ("PIB", 1024_u64.pow(5)),
        ("PB", 1024_u64.pow(5)),
        ("P", 1024_u64.pow(5)),
        ("TIB", 1024_u64.pow(4)),
        ("TB", 1024_u64.pow(4)),
        ("T", 1024_u64.pow(4)),
        ("GIB", 1024_u64.pow(3)),
        ("GB", 1024_u64.pow(3)),
        ("G", 1024_u64.pow(3)),
        ("MIB", 1024_u64.pow(2)),
        ("MB", 1024_u64.pow(2)),
        ("M", 1024_u64.pow(2)),
        ("KIB", 1024),
        ("KB", 1024),
        ("K", 1024),
        ("B", 1),
    ];

    for (suffix, multiplier) in suffixes {
        if let Some(number) = upper.strip_suffix(suffix) {
            let value = number.trim().replace(',', ".").parse::<f64>().ok()?;
            return Some((value * multiplier as f64).round() as u64);
        }
    }

    let digits = upper.replace(',', "");
    if digits.chars().all(|ch| ch.is_ascii_digit()) {
        let value = digits.parse::<u64>().ok()?;
        if (1900..=2100).contains(&value) && digits.len() == 4 {
            return None;
        }
        return Some(value);
    }

    None
}

fn is_http_size_unit(value: &str) -> bool {
    matches!(
        value.to_ascii_uppercase().as_str(),
        "B" | "K"
            | "KB"
            | "KIB"
            | "M"
            | "MB"
            | "MIB"
            | "G"
            | "GB"
            | "GIB"
            | "T"
            | "TB"
            | "TIB"
            | "P"
            | "PB"
            | "PIB"
    )
}

fn http_logical_path_from_url(base_url: &Url, url: &Url) -> Option<PathBuf> {
    let base_path = if base_url.path().ends_with('/') {
        base_url.path().to_string()
    } else {
        format!("{}/", base_url.path())
    };
    let target_path = url.path();
    if !target_path.starts_with(&base_path) {
        return None;
    }
    let relative = target_path[base_path.len()..].trim_matches('/');
    if relative.is_empty() {
        return None;
    }
    let decoded = percent_decode_lossy(relative);
    Some(Path::new("/").join(decoded))
}

fn percent_decode_lossy(value: &str) -> String {
    String::from_utf8_lossy(&percent_decode_bytes(value)).to_string()
}

fn percent_decode_bytes(value: &str) -> Vec<u8> {
    let bytes = value.as_bytes();
    let mut output = Vec::with_capacity(bytes.len());
    let mut index = 0;
    while index < bytes.len() {
        if bytes[index] == b'%' && index + 2 < bytes.len() {
            if let (Some(high), Some(low)) =
                (hex_value(bytes[index + 1]), hex_value(bytes[index + 2]))
            {
                output.push((high << 4) | low);
                index += 3;
                continue;
            }
        }
        output.push(bytes[index]);
        index += 1;
    }
    output
}

fn encoded_webdav_path(path: &Path) -> PathBuf {
    PathBuf::from(encode_uri_path(&remote_shell_path(path)))
}

fn webdav_url_segments(path: &str) -> io::Result<Vec<String>> {
    path.split('/').filter(|part| !part.is_empty()).map(|part| {
        let decoded = String::from_utf8(percent_decode_bytes(part)).map_err(io::Error::other)?;
        if matches!(decoded.as_str(), "." | "..") || decoded.contains(['/', '\\', '\0']) {
            return Err(io::Error::other("Adres WebDAV zawiera nieprawidłową nazwę"));
        }
        Ok(decoded)
    }).collect()
}

fn webdav_listed_path(base: &Url, href: &Path) -> io::Result<PathBuf> {
    let url = base.join(&remote_shell_path(href)).map_err(io::Error::other)?;
    if url.origin() != base.origin() || url.query().is_some() || url.fragment().is_some() {
        return Err(io::Error::other("Adres pozycji WebDAV różni się od adresu zasobu"));
    }
    let segments = webdav_url_segments(url.path())?;
    let base_segments = webdav_url_segments(base.path())?;
    let child = segments.strip_prefix(base_segments.as_slice()).ok_or_else(|| {
        io::Error::other("Adres pozycji wykracza poza folder zasobu WebDAV")
    })?;
    Ok(PathBuf::from(format!("/{}", child.join("/"))))
}

fn legacy_webdav_path(resource: &NetworkResource, path: &Path) -> PathBuf {
    let old = remote_shell_path(path);
    if old.starts_with("http://") || old.starts_with("https://") {
        let base = normalize_webdav_base_url(&resource.host);
        if let Ok(base) = Url::parse(&format!("{base}/"))
            && let Ok(path) = webdav_listed_path(&base, path)
        {
            return path;
        }
    }
    if !old.contains('%') {
        return path.to_path_buf();
    }
    if let Ok(segments) = webdav_url_segments(&old) {
        let prefix = if old.starts_with('/') { "/" } else { "" };
        return PathBuf::from(format!("{prefix}{}", segments.join("/")));
    }
    path.to_path_buf()
}

fn decode_webdav_default_directory(resource: &mut NetworkResource) {
    let path = legacy_webdav_path(resource, Path::new(&resource.default_directory));
    resource.default_directory = remote_shell_path(&path);
}

fn hex_value(byte: u8) -> Option<u8> {
    match byte {
        b'0'..=b'9' => Some(byte - b'0'),
        b'a'..=b'f' => Some(byte - b'a' + 10),
        b'A'..=b'F' => Some(byte - b'A' + 10),
        _ => None,
    }
}

fn html_unescape_basic(value: &str) -> String {
    value
        .replace("&amp;", "&")
        .replace("&quot;", "\"")
        .replace("&#39;", "'")
        .replace("&apos;", "'")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
}

fn strip_html_tags(value: &str) -> String {
    let mut output = String::with_capacity(value.len());
    let mut in_tag = false;
    for ch in value.chars() {
        match ch {
            '<' => in_tag = true,
            '>' => in_tag = false,
            _ if !in_tag => output.push(ch),
            _ => {}
        }
    }
    output
}

fn strip_html_tags_to_spaces(value: &str) -> String {
    let mut output = String::with_capacity(value.len());
    let mut in_tag = false;
    for ch in value.chars() {
        match ch {
            '<' => {
                in_tag = true;
                if !output
                    .chars()
                    .last()
                    .map(|ch| ch.is_whitespace())
                    .unwrap_or(true)
                {
                    output.push(' ');
                }
            }
            '>' => {
                in_tag = false;
                if !output
                    .chars()
                    .last()
                    .map(|ch| ch.is_whitespace())
                    .unwrap_or(true)
                {
                    output.push(' ');
                }
            }
            _ if !in_tag => output.push(ch),
            _ => {}
        }
    }
    output
}

fn is_media_extension(path: &Path) -> bool {
    const MEDIA_EXTENSIONS: &[&str] = &[
        "3g2", "3gp", "aac", "ac3", "aif", "aifc", "aiff", "alac", "amr", "ape", "asf", "au",
        "avi", "caf", "dff", "dsf", "dts", "dv", "f4v", "flac", "flv", "it", "m2ts", "m4a", "m4b",
        "m4p", "m4v", "mid", "midi", "mka", "mkv", "mod", "mov", "mp1", "mp2", "mp3", "mp4", "mpa",
        "mpc", "mpe", "mpeg", "mpg", "mpga", "mts", "mxf", "oga", "ogg", "ogm", "ogv", "opus", "ra", "ram", "rm",
        "s3m", "spx", "tak", "ts", "tta", "umx", "vob", "wav", "webm", "wma", "wmv", "wv", "xm",
    ];
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| MEDIA_EXTENSIONS.contains(&extension.to_ascii_lowercase().as_str()))
        .unwrap_or(false)
}

fn can_stream_remote_media(resource: &NetworkResource) -> bool {
    match resource.protocol {
        NetworkProtocol::WebDav | NetworkProtocol::Ftp | NetworkProtocol::Ftps => {
            resource.anonymous || resource.password.is_empty()
        }
        _ => false,
    }
}

fn remote_media_stream_target(resource: &NetworkResource, path: &Path) -> Option<String> {
    if !is_media_extension(path) || !can_stream_remote_media(resource) {
        return None;
    }

    let remote_path = encode_uri_path(&path.to_string_lossy());
    let auth = if resource.anonymous {
        String::new()
    } else if !resource.username.trim().is_empty() {
        format!("{}@", resource.username.trim())
    } else {
        String::new()
    };

    match resource.protocol {
        NetworkProtocol::Ftp => Some(format!(
            "ftp://{}{}/{}",
            auth,
            resource.normalized_host(),
            remote_path.trim_start_matches('/')
        )),
        NetworkProtocol::Ftps => Some(format!(
            "ftps://{}{}/{}",
            auth,
            resource.normalized_host(),
            remote_path.trim_start_matches('/')
        )),
        NetworkProtocol::WebDav => {
            let base_url = normalize_webdav_base_url(&resource.host);
            let (scheme, rest) = if let Some(rest) = base_url.strip_prefix("https://") {
                ("https", rest)
            } else if let Some(rest) = base_url.strip_prefix("http://") {
                ("http", rest)
            } else {
                return None;
            };
            Some(format!(
                "{scheme}://{}{rest}{}",
                auth,
                if remote_path.starts_with('/') {
                    remote_path
                } else {
                    format!("/{remote_path}")
                }
            ))
        }
        _ => None,
    }
}

fn can_preview_stream_remote_media(resource: &NetworkResource) -> bool {
    if !resource.anonymous
        && (!resource.username.trim().is_empty() || !resource.password.is_empty())
    {
        return false;
    }
    matches!(
        resource.protocol,
        NetworkProtocol::Http
            | NetworkProtocol::Https
            | NetworkProtocol::Ftp
            | NetworkProtocol::Ftps
            | NetworkProtocol::WebDav
    )
}

fn remote_media_preview_stream_target(resource: &NetworkResource, path: &Path) -> Option<String> {
    if !is_media_extension(path) || !can_preview_stream_remote_media(resource) {
        return None;
    }

    match resource.protocol {
        NetworkProtocol::Http | NetworkProtocol::Https => {
            // The window thread asks for this on every arrow key, so no HTTP client here.
            let base_url = normalize_http_base_url(resource).ok()?;
            http_url_for_path(&base_url, resource.protocol, path, false)
                .ok()
                .map(|url| url.to_string())
        }
        NetworkProtocol::Ftp | NetworkProtocol::Ftps | NetworkProtocol::WebDav => {
            remote_media_stream_target(resource, path)
        }
        _ => None,
    }
}

fn read_drive_entries() -> Vec<PanelEntry> {
    let mut entries = Vec::new();
    for letter in b'A'..=b'Z' {
        let drive = format!("{}:\\", letter as char);
        let path = PathBuf::from(&drive);
        if path.exists() {
            entries.push(PanelEntry::drive(path));
        }
    }
    entries.push(PanelEntry { name: partitions::TITLE.into(), kind: EntryKind::Partitions, ..PanelEntry::go_to_drives() });
    entries.push(PanelEntry::network_placeholder());
    entries.push(PanelEntry::favorites_root());
    entries
}

fn read_network_resource_entries(resources: &[NetworkResource]) -> Vec<PanelEntry> {
    let mut entries = resources
        .iter()
        .filter(|resource| !resource.host.trim().is_empty())
        .cloned()
        .map(PanelEntry::network_resource)
        .collect::<Vec<_>>();
    entries.sort_by(|left, right| left.name.to_lowercase().cmp(&right.name.to_lowercase()));
    entries
}

fn read_favorite_entries(favorites: &[PathBuf], directories_only: bool) -> Vec<PanelEntry> {
    favorites
        .iter()
        .filter_map(|path| {
            let entry = PanelEntry::from_path(path.clone()).ok()?;
            match (directories_only, entry.kind) {
                (true, EntryKind::Directory) | (false, EntryKind::File) => Some(entry),
                _ => None,
            }
        })
        .collect()
}

fn open_network_resource(resource: &NetworkResource) -> io::Result<()> {
    let target = resource.launch_target();
    open_with_system_target(&target)
}

fn remote_error_to_io(error: remotefs::RemoteError) -> io::Error {
    let message = error.to_string();
    if is_permission_denied_message(&message) {
        io::Error::new(io::ErrorKind::PermissionDenied, message)
    } else {
        io::Error::other(message)
    }
}

fn reqwest_error_to_io(error: reqwest::Error) -> io::Error {
    if error.is_timeout() {
        io::Error::new(io::ErrorKind::TimedOut, error.to_string())
    } else if error.is_connect() {
        io::Error::new(io::ErrorKind::ConnectionRefused, error.to_string())
    } else {
        io::Error::other(error.to_string())
    }
}

fn content_length_header(response: &HttpResponse) -> Option<u64> {
    response
        .headers()
        .get(CONTENT_LENGTH)?
        .to_str().ok()?
        .parse().ok()
}

fn confirm_webdav_change(response: HttpResponse, message: &str) -> io::Result<()> {
    let status = ensure_http_success(response)?.status();
    if matches!(
        status,
        StatusCode::OK | StatusCode::CREATED | StatusCode::NO_CONTENT
    ) {
        return Ok(());
    }
    Err(io::Error::other(format!(
        "{message}. Kod odpowiedzi HTTP: {}",
        status.as_u16()
    )))
}

fn ensure_http_success(response: HttpResponse) -> io::Result<HttpResponse> {
    let status = response.status();
    if status.is_success() {
        return Ok(response);
    }
    let url = response.url().to_string();
    let kind = match status {
        StatusCode::UNAUTHORIZED | StatusCode::FORBIDDEN => io::ErrorKind::PermissionDenied,
        StatusCode::NOT_FOUND => io::ErrorKind::NotFound,
        StatusCode::METHOD_NOT_ALLOWED => io::ErrorKind::Unsupported,
        _ => io::ErrorKind::Other,
    };
    let message = match status {
        StatusCode::FORBIDDEN => format!(
            "Serwer odmówił dostępu do elementu HTTP/HTTPS. Kod odpowiedzi: 403 Forbidden. Element może być widoczny w listingu, ale serwer nie pozwala go pobrać: {url}"
        ),
        StatusCode::UNAUTHORIZED => format!(
            "Serwer nie przyjął danych logowania albo ich wymaga. Sprawdź dane połączenia. Kod odpowiedzi: 401 Unauthorized: {url}"
        ),
        StatusCode::NOT_FOUND => {
            format!("Nie znaleziono elementu HTTP/HTTPS. Kod odpowiedzi: 404 Not Found: {url}")
        }
        StatusCode::METHOD_NOT_ALLOWED => format!(
            "Serwer HTTP/HTTPS nie obsługuje tej metody dla elementu. Kod odpowiedzi: 405 Method Not Allowed: {url}"
        ),
        _ => format!(
            "HTTP {} {}: {url}",
            status.as_u16(),
            status.canonical_reason().unwrap_or("")
        ),
    };
    Err(io::Error::new(kind, message))
}

fn http_read_only_error() -> io::Error {
    io::Error::new(
        io::ErrorKind::PermissionDenied,
        "zasób HTTP/HTTPS jest tylko do odczytu",
    )
}

fn is_permission_denied_message(message: &str) -> bool {
    let lowered = message.to_lowercase();
    lowered.contains("permission denied")
        || lowered.contains("operation not permitted")
        || lowered.contains("operation not allowed")
        || lowered.contains("not permitted")
        || lowered.contains("operacja nie dozwolona")
        || lowered.contains("operacja niedozwolona")
        || lowered.contains("access denied")
        || lowered.contains("odmowa dostępu")
        || [5, 740, 1314].iter().any(|code| lowered.contains(&format!("(os error {code})")))
}

fn is_permission_denied_error(error: &io::Error) -> bool {
    error.kind() == io::ErrorKind::PermissionDenied
        || is_permission_denied_message(&error.to_string())
}

fn is_not_found_message(message: &str) -> bool {
    let lowered = message.to_lowercase();
    lowered.contains("no such file")
        || lowered.contains("not found")
        || lowered.contains("nie znaleziono")
        || lowered.contains("nie istnieje")
}

fn is_not_found_error(error: &io::Error) -> bool {
    error.kind() == io::ErrorKind::NotFound || is_not_found_message(&error.to_string())
}

fn is_auth_failure_message(message: &str) -> bool {
    let lowered = message.to_lowercase();
    lowered.contains("authentication failed")
        || lowered.contains("auth failed")
        || lowered.contains("authentication error")
        || lowered.contains("userauth")
        || lowered.contains("invalid password")
        || lowered.contains("incorrect password")
        || lowered.contains("wrong password")
        || lowered.contains("bad authentication")
        || lowered.contains("invalid credentials")
}

fn is_sudo_auth_failure_message(message: &str) -> bool {
    let lowered = message.to_lowercase();
    lowered.contains("sudo:")
        || lowered.contains("try again")
        || lowered.contains("a password is required")
        || lowered.contains("nieprawidłowe hasło sudo")
        || lowered.contains("sudo odrzuciło uwierzytelnienie")
        || lowered.contains("polecenie sudo nie powiodło się")
}

fn is_sftp_retry_message(message: &str) -> bool {
    is_permission_denied_message(message)
        || is_auth_failure_message(message)
        || is_sudo_auth_failure_message(message)
}

fn is_sftp_retry_error(error: &io::Error) -> bool {
    is_permission_denied_error(error)
        || is_auth_failure_message(&error.to_string())
        || is_sudo_auth_failure_message(&error.to_string())
}

fn is_sftp_source_retry_message(message: &str) -> bool {
    message.to_lowercase().starts_with("źródło sftp:")
}

fn is_sftp_destination_retry_message(message: &str) -> bool {
    message.to_lowercase().starts_with("cel sftp:")
}

fn is_uac_canceled_error(error: &io::Error) -> bool {
    matches!(error.raw_os_error(), Some(1223))
}

fn normalize_remote_directory(value: &str) -> PathBuf {
    let trimmed = value.trim();
    if trimmed.is_empty() {
        PathBuf::from("/")
    } else if trimmed.starts_with('/') {
        PathBuf::from(trimmed)
    } else {
        Path::new("/").join(trimmed)
    }
}

fn shell_quote_posix(value: &str) -> String {
    format!("'{}'", value.replace('\'', "'\"'\"'"))
}

fn remote_shell_path(path: &Path) -> String {
    path.to_string_lossy().replace('\\', "/")
}

fn remote_child_path(base: &Path, name: &str) -> PathBuf {
    let base = remote_shell_path(base);
    if base == "/" || base.is_empty() {
        PathBuf::from(format!("/{name}"))
    } else {
        PathBuf::from(format!("{}/{}", base.trim_end_matches('/'), name))
    }
}

fn normalize_unix_mode_input(input: &str) -> Result<Option<String>, String> {
    let trimmed = input.trim();
    if trimmed.is_empty() {
        return Ok(None);
    }
    if !(3..=4).contains(&trimmed.len()) || !trimmed.chars().all(|ch| matches!(ch, '0'..='7')) {
        return Err(
            "tryb uprawnień musi być liczbą ósemkową, na przykład 644, 0644 albo 0755".to_string(),
        );
    }
    Ok(Some(trimmed.to_string()))
}

fn normalize_unix_owner_input(input: &str) -> Result<Option<String>, String> {
    let trimmed = input.trim();
    if trimmed.is_empty() {
        return Ok(None);
    }
    if trimmed == ":" {
        return Err("właściciel lub grupa nie mogą być puste jednocześnie".to_string());
    }
    if trimmed.chars().any(char::is_whitespace) {
        return Err("właściciel i grupa nie mogą zawierać spacji".to_string());
    }
    if trimmed.starts_with('-') {
        return Err("właściciel nie może zaczynać się od minusa".to_string());
    }
    Ok(Some(trimmed.to_string()))
}

fn apply_sftp_permissions_to_target(
    remote: &RemoteLocation,
    target: &Path,
    change: &SftpPermissionChange,
) -> io::Result<()> {
    if remote.resource.protocol != NetworkProtocol::Sftp {
        return Err(io::Error::other(
            "zmiana uprawnień jest dostępna tylko dla SFTP",
        ));
    }

    let recursive = if change.recursive { " -R" } else { "" };
    let target = shell_quote_posix(&remote_shell_path(target));
    if let Some(mode) = &change.mode {
        run_sftp_permission_command(remote, &format!("chmod{recursive} -- {mode} {target}"))?;
    }
    if let Some(owner) = &change.owner {
        run_sftp_permission_command(
            remote,
            &format!("chown{recursive} -- {} {target}", shell_quote_posix(owner)),
        )?;
    }
    Ok(())
}

fn run_sftp_permission_command(remote: &RemoteLocation, cmd: &str) -> io::Result<()> {
    if remote.uses_sftp_sudo() {
        exec_long_sftp_sudo_command(&remote.resource, cmd)?;
        return Ok(());
    }

    let (code, output) =
        exec_remote_command_with_limit(&remote.resource, &format!("{cmd} 2>&1"), SSH_COMMAND_LIMIT)?;
    if code == 0 {
        return Ok(());
    }

    let message = output.trim();
    let message = if message.is_empty() {
        format!("polecenie SFTP nie powiodło się z kodem {code}: {cmd}")
    } else {
        message.to_string()
    };
    let kind = if is_sftp_retry_message(&message) {
        io::ErrorKind::PermissionDenied
    } else {
        io::ErrorKind::Other
    };
    Err(io::Error::new(kind, message))
}

fn is_sftp_sudo_location(remote: &RemoteLocation) -> bool {
    remote.uses_sftp_sudo()
}

fn exec_remote_command(resource: &NetworkResource, cmd: &str) -> io::Result<(u32, String)> {
    exec_remote_command_with_limit(resource, cmd, SSH_IDLE_LIMIT)
}

fn exec_remote_command_with_limit(
    resource: &NetworkResource,
    cmd: &str,
    idle_limit: Duration,
) -> io::Result<(u32, String)> {
    let mut client = connect_remote_client_with_limit(resource, idle_limit)?;
    let result = client.exec(cmd);
    client.disconnect();
    result
}

fn exec_sftp_sudo_command(resource: &NetworkResource, cmd: &str) -> io::Result<String> {
    exec_sftp_sudo_command_with(resource, cmd, |command| exec_remote_command(resource, command))
}

fn exec_long_sftp_sudo_command(resource: &NetworkResource, cmd: &str) -> io::Result<String> {
    exec_sftp_sudo_command_with(resource, cmd, |command| {
        exec_remote_command_with_limit(resource, command, SSH_COMMAND_LIMIT)
    })
}

fn exec_sftp_sudo_command_with(
    resource: &NetworkResource,
    cmd: &str,
    mut exec: impl FnMut(&str) -> io::Result<(u32, String)>,
) -> io::Result<String> {
    if resource.protocol != NetworkProtocol::Sftp {
        return Err(io::Error::other("sudo jest obsługiwane tylko dla SFTP"));
    }

    let path_prefix = "export PATH=/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin;";
    let sudo_cmd = if resource.sudo_password.is_empty() {
        format!(
            "{path_prefix} sudo -n sh -c {} 2>&1",
            shell_quote_posix(cmd)
        )
    } else {
        format!(
            "{path_prefix} printf '%s\\n' {} | sudo -S -k -p '' sh -c {} 2>&1",
            shell_quote_posix(&resource.sudo_password),
            shell_quote_posix(cmd)
        )
    };
    let (sudo_code, sudo_output) = exec(&sudo_cmd)?;
    if sudo_code == 0 {
        return Ok(sudo_output.trim().to_string());
    }

    if !resource.root_password.is_empty() {
        let su_cmd = format!(
            "{path_prefix} printf '%s\\n' {} | su root -c {} 2>&1",
            shell_quote_posix(&resource.root_password),
            shell_quote_posix(cmd)
        );
        let (su_code, su_output) = exec(&su_cmd)?;
        if su_code == 0 {
            return Ok(su_output.trim().to_string());
        }
        let combined = format!("sudo: {}; su: {}", sudo_output.trim(), su_output.trim());
        return Err(io::Error::new(
            io::ErrorKind::PermissionDenied,
            combined
                .trim_matches(|ch: char| ch.is_whitespace() || ch == ';')
                .to_string(),
        ));
    }

    Err(io::Error::new(
        io::ErrorKind::PermissionDenied,
        if sudo_output.trim().is_empty() {
            "nieprawidłowe hasło sudo albo sudo odrzuciło uwierzytelnienie".to_string()
        } else {
            sudo_output
        },
    ))
}

const SUDO_ITEM_METADATA: &str = r#"
    size=0;
    if [ -L "$f" ] && [ -d "$f" ]; then kind=J;
    elif [ -d "$f" ]; then kind=D;
    elif [ -f "$f" ]; then kind=F; size=$(stat -L -c %s -- "$f") || exit 1;
    elif [ -L "$f" ] && [ ! -e "$f" ]; then kind=L;
    elif [ -e "$f" ]; then kind=U;
    else kind=M; fi"#;
const SUDO_DIRECTORY_END: &[u8] = b"AMIGAFM_DIRECTORY_END\0";

#[derive(Clone, Copy, PartialEq, Eq)]
enum SudoItemKind {
    Directory,
    DirectoryLink,
    File,
    DanglingLink,
    Unsupported,
    Missing,
}

impl SudoItemKind {
    fn is_navigable_directory(self) -> bool {
        matches!(self, Self::Directory | Self::DirectoryLink)
    }

    fn from_listing(field: &[u8]) -> Option<Self> {
        match field {
            b"D" => Some(Self::Directory),
            b"J" => Some(Self::DirectoryLink),
            b"F" => Some(Self::File),
            b"L" => Some(Self::DanglingLink),
            b"U" => Some(Self::Unsupported),
            b"M" => Some(Self::Missing),
            _ => None,
        }
    }
}

fn broken_sudo_link(path: &Path) -> io::Error {
    io::Error::new(
        io::ErrorKind::InvalidData,
        format!("Uszkodzone dowiązanie symboliczne „{}”.", display_name(path)),
    )
}

struct SudoDirectoryEntry {
    name: String,
    path: PathBuf,
    kind: SudoItemKind,
    size: u64,
}

fn stat_sftp_path_via_sudo(remote: &RemoteLocation, path: &Path) -> io::Result<(SudoItemKind, u64)> {
    let target = shell_quote_posix(&remote_shell_path(path));
    let output = exec_sftp_sudo_command(
        &remote.resource,
        &format!(
            "f={target}; {SUDO_ITEM_METADATA}; printf '%s\\t%s\\n' \"$kind\" \"$size\""
        ),
    )?;
    let (kind, size) = output.split_once('\t').unwrap_or_default();
    match (SudoItemKind::from_listing(kind.as_bytes()), size.parse::<u64>()) {
        (Some(SudoItemKind::Missing), _) => Err(io::Error::new(
            io::ErrorKind::NotFound,
            format!("Pozycja „{}” zniknęła z serwera.", display_name(path)),
        )),
        (Some(kind), Ok(size)) => Ok((kind, size)),
        _ => Err(io::Error::other(
            "nie udało się odczytać typu elementu przez sudo",
        )),
    }
}

fn list_sftp_children_via_sudo(
    remote: &RemoteLocation,
    path: &Path,
) -> io::Result<Vec<SudoDirectoryEntry>> {
    let dir = shell_quote_posix(&remote_shell_path(path));
    let output = exec_sftp_sudo_command(
        &remote.resource,
        &format!(
            "{{ dir={dir}; [ -d \"$dir\" ] && [ -r \"$dir\" ] && [ -x \"$dir\" ] || exit 1; \
             for f in \"$dir\"/* \"$dir\"/.[!.]* \"$dir\"/..?*; do \
                 [ -e \"$f\" ] || [ -L \"$f\" ] || continue; \
                 {SUDO_ITEM_METADATA}; \
                 printf '%s\\0%s\\0%s\\0' \"$kind\" \"$size\" \"${{f##*/}}\" || exit 1; \
             done; printf 'AMIGAFM_DIRECTORY_END\\0'; }} | od -An -v -tx1"
        ),
    )?;
    parse_sudo_directory(path, &output)
}

fn parse_sudo_directory(path: &Path, output: &str) -> io::Result<Vec<SudoDirectoryEntry>> {
    let incomplete = || io::Error::other("Serwer nie potwierdził pełnej listy katalogu.");
    let bytes = sftp_sudo_transfer::decode_complete_listing(output, SUDO_DIRECTORY_END)
        .ok_or_else(incomplete)?;
    if bytes.is_empty() {
        return Ok(Vec::new());
    }
    let mut fields = bytes
        .strip_suffix(b"\0")
        .ok_or_else(incomplete)?
        .split(|&byte| byte == 0);
    let mut entries = Vec::new();
    let mut names = HashSet::new();
    while let Some(kind) = fields.next() {
        let kind = SudoItemKind::from_listing(kind)
            .filter(|kind| *kind != SudoItemKind::Missing)
            .ok_or_else(incomplete)?;
        let size = fields
            .next()
            .and_then(|field| std::str::from_utf8(field).ok())
            .and_then(|field| field.parse::<u64>().ok())
            .ok_or_else(incomplete)?;
        let name = fields
            .next()
            .and_then(|field| std::str::from_utf8(field).ok())
            .filter(|name| !name.is_empty() && *name != "." && *name != ".." && !name.contains(['/', '\\']))
            .ok_or_else(|| io::Error::new(
                io::ErrorKind::InvalidData,
                "Katalog zawiera nazwę, której Amiga FM nie może bezpiecznie odczytać.",
            ))?;
        if !names.insert(name) {
            return Err(incomplete());
        }
        entries.push(SudoDirectoryEntry {
            name: name.to_string(),
            path: remote_child_path(path, name),
            kind,
            size,
        });
    }
    entries.sort_by(|left, right| match (
        left.kind.is_navigable_directory(),
        right.kind.is_navigable_directory(),
    ) {
        (true, false) => std::cmp::Ordering::Less,
        (false, true) => std::cmp::Ordering::Greater,
        _ => left.name.to_lowercase().cmp(&right.name.to_lowercase()),
    });
    Ok(entries)
}

fn read_sftp_entries_via_sudo(remote: &RemoteLocation) -> io::Result<Vec<PanelEntry>> {
    let entries = list_sftp_children_via_sudo(remote, &remote.path)?
        .into_iter()
        .map(|SudoDirectoryEntry { name, path, kind, size }| PanelEntry {
            name: name.clone(),
            path: Some(path),
            link_target: None,
            network_resource: None,
            partition_row: None,
            partition_target: None,
            kind: if kind.is_navigable_directory() {
                EntryKind::Directory
            } else {
                EntryKind::File
            },
            size_bytes: (kind == SudoItemKind::File).then_some(size),
            type_label: Some(match kind {
                SudoItemKind::Directory => "katalog".to_string(),
                SudoItemKind::DirectoryLink => "dowiązanie do folderu".to_string(),
                SudoItemKind::File => infer_file_type(&name),
                SudoItemKind::DanglingLink => "uszkodzone dowiązanie".to_string(),
                SudoItemKind::Unsupported | SudoItemKind::Missing => "pozycja specjalna".to_string(),
            }),
            created_label: None,
            modified_label: None,
        })
        .collect::<Vec<_>>();
    Ok(entries)
}

fn download_sftp_file_via_sudo_to_temp(
    remote: &RemoteLocation,
    path: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<PathBuf> {
    let size = exec_sftp_sudo_command(
        &remote.resource,
        &format!("wc -c < {}", shell_quote_posix(&remote_shell_path(path))),
    )
    .ok()
    .and_then(|output| output.trim().parse::<u64>().ok())
    .unwrap_or(0);
    if progress.total.files == 0 && progress.total.directories == 0 {
        progress.total = ItemCounts {
            files: 1,
            directories: 0,
            bytes: size,
        };
    }

    let file_name = path
        .file_name()
        .map(|item| item.to_string_lossy().to_string())
        .filter(|name| !name.is_empty())
        .unwrap_or_else(|| "remote.bin".to_string());
    let local_path = unique_temp_file_path(
        "AmigaFmNativeRemote",
        &format!("{}_{}", remote.resource.effective_display_name(), file_name),
    )?;

    let remote_temp = exec_remote_command(&remote.resource, "mktemp")
        .map(|(_, output)| output.trim().to_string())
        .and_then(|output| {
            if output.is_empty() {
                Err(io::Error::other(
                    "nie udało się przygotować pliku tymczasowego na serwerze",
                ))
            } else {
                Ok(PathBuf::from(output))
            }
        })?;

    progress.update(
        "Pobieranie pliku z użyciem sudo.",
        Some(path),
        Some(&local_path),
    );
    let source = shell_quote_posix(&remote_shell_path(path));
    let temp = shell_quote_posix(&remote_shell_path(&remote_temp));
    exec_long_sftp_sudo_command(
        &remote.resource,
        &format!("cp -- {source} {temp} && chmod 0600 {temp}"),
    )?;

    let mut client = connect_remote_client(&remote.resource)?;
    let result = client.download_to(
        &remote_temp,
        Box::new(progress.meter(fs::File::create(&local_path)?)),
    );
    let _ = client.remove_file(&remote_temp);
    client.disconnect();
    match result {
        Ok(bytes) => {
            progress.add_counts(
                ItemCounts {
                    files: 1,
                    directories: 0,
                    bytes,
                },
                "Plik pobrany.",
                Some(path),
                Some(&local_path),
            );
            Ok(local_path)
        }
        Err(error) if is_canceled_io_error(&error) || progress.is_canceled() => {
            let _ = fs::remove_file(&local_path);
            Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"))
        }
        Err(error) => {
            let _ = fs::remove_file(&local_path);
            Err(error)
        }
    }
}

fn remote_parent_path(path: &Path) -> Option<PathBuf> {
    let normalized = if path.as_os_str().is_empty() {
        Path::new("/")
    } else {
        path
    };
    let parent = normalized.parent()?;
    if parent == normalized || parent.as_os_str().is_empty() {
        None
    } else {
        Some(parent.to_path_buf())
    }
}

fn remote_display_suffix(path: &Path) -> String {
    let normalized = if path.as_os_str().is_empty() {
        Path::new("/")
    } else {
        path
    };
    if normalized == Path::new("/") {
        String::new()
    } else {
        format!(" [{}]", normalized.display())
    }
}

fn parse_host_and_port(host: &str, default_port: u16) -> (String, u16) {
    let trimmed = host
        .trim()
        .trim_start_matches("ftp://")
        .trim_start_matches("ftps://")
        .trim_start_matches("sftp://")
        .trim_start_matches("http://")
        .trim_start_matches("https://");
    if let Some((name, port)) = trimmed.rsplit_once(':')
        && let Ok(port) = port.parse::<u16>()
    {
        return (name.to_string(), port);
    }
    (trimmed.to_string(), default_port)
}

fn normalize_webdav_base_url(host: &str) -> String {
    let trimmed = host.trim();
    if trimmed.starts_with("http://") || trimmed.starts_with("https://") {
        trimmed.trim_end_matches('/').to_string()
    } else {
        format!("http://{}", trimmed.trim_end_matches('/'))
    }
}

fn nfs_auth_credential() -> opaque_auth<'static> {
    let auth = auth_unix {
        stamp: 0xaaaa_aaaa,
        machinename: Opaque::borrowed(b"unknown"),
        uid: 0xffff_fffe,
        gid: 0xffff_fffe,
        gids: vec![],
    };
    opaque_auth::auth_unix(&auth)
}

fn resolve_nfs_host(host: &str) -> io::Result<String> {
    let socket = resolve_first_socket_address(&format!("{host}:111"))
        .ok_or_else(|| io::Error::other("nie udało się rozwiązać hosta NFS"))?;
    Ok(socket.ip().to_string())
}

fn normalize_nfs_mount_path(path: &str) -> String {
    let trimmed = path.trim();
    if trimmed.is_empty() {
        "/".to_string()
    } else if trimmed.starts_with('/') {
        trimmed.to_string()
    } else {
        format!("/{trimmed}")
    }
}

fn format_nfs_exports(exports: &[String]) -> String {
    let mut preview = exports.iter().take(5).cloned().collect::<Vec<_>>();
    if exports.len() > 5 {
        preview.push("...".to_string());
    }
    preview.join(", ")
}

fn list_nfs_exports(resolved_host: &str, portmapper_port: u16) -> io::Result<Vec<String>> {
    let runtime = tokio::runtime::Builder::new_current_thread()
        .enable_all()
        .build()
        .map_err(|error| io::Error::other(error.to_string()))?;
    runtime.block_on(async move {
        let ip = resolved_host
            .parse()
            .map_err(|error| io::Error::new(io::ErrorKind::InvalidInput, error))?;
        let mut portmapper = PortmapperClient::new(TokioIo::new(
            TokioTcpStream::connect(SocketAddr::new(ip, portmapper_port)).await?,
        ));
        let mount_port = portmapper
            .getport(
                nfs3_client::nfs3_types::mount::PROGRAM,
                nfs3_client::nfs3_types::mount::VERSION,
            )
            .await
            .map_err(nfs_error_to_io)?;
        let mut mount_client = MountClient::new_with_auth(
            TokioIo::new(TokioTcpStream::connect(SocketAddr::new(ip, mount_port)).await?),
            nfs_auth_credential(),
            opaque_auth::default(),
        );
        let exports: exports<'static, 'static> =
            mount_client.export().await.map_err(nfs_error_to_io)?;
        let mut result = Vec::new();
        let mut seen = HashSet::new();
        for export in exports.into_inner() {
            let path = normalize_nfs_mount_path(&String::from_utf8_lossy(export.ex_dir.0.as_ref()));
            if seen.insert(path.clone()) {
                result.push(path);
            }
        }
        result.sort_by_key(|export| export.to_lowercase());
        Ok(result)
    })
}

fn nfs_result<T, E: std::fmt::Debug>(
    result: nfs3::Nfs3Result<T, E>,
    context: &str,
) -> io::Result<T> {
    match result {
        nfs3::Nfs3Result::Ok(value) => Ok(value),
        nfs3::Nfs3Result::Err((status, details)) => Err(io::Error::other(format!(
            "{context}: {status} ({details:?})"
        ))),
    }
}

fn nfs_metadata_to_remote(attrs: &nfs3::fattr3) -> RemoteMetadata {
    let file_type = match attrs.type_ {
        nfs3::ftype3::NF3DIR => RemoteFileType::Directory,
        nfs3::ftype3::NF3LNK => RemoteFileType::Symlink,
        _ => RemoteFileType::File,
    };
    RemoteMetadata::default()
        .file_type(file_type)
        .size(attrs.size)
        .modified(SystemTime::from(attrs.mtime))
}

async fn nfs_lookup_path(connection: &mut NfsConnection, path: &Path) -> io::Result<nfs3::nfs_fh3> {
    let normalized = if path.as_os_str().is_empty() {
        Path::new("/")
    } else {
        path
    };
    if normalized == Path::new("/") {
        return Ok(connection.root_nfs_fh3());
    }
    let mut handle = connection.root_nfs_fh3();
    for component in normalized.components() {
        match component {
            std::path::Component::RootDir | std::path::Component::CurDir => {}
            std::path::Component::Normal(name) => {
                let name = name.to_string_lossy().into_owned();
                let lookup = connection
                    .lookup(&nfs3::LOOKUP3args {
                        what: nfs3::diropargs3 {
                            dir: handle.clone(),
                            name: filename3::from(name.as_bytes()),
                        },
                    })
                    .await
                    .map_err(nfs_error_to_io)?;
                handle = nfs_result(lookup, "lookup NFS")?.object;
            }
            _ => return Err(io::Error::other("nieobsługiwana ścieżka NFS")),
        }
    }
    Ok(handle)
}

async fn nfs_list_dir(connection: &mut NfsConnection, path: &Path) -> io::Result<Vec<RemoteFile>> {
    let dir_handle = nfs_lookup_path(connection, path).await?;
    let mut cookie = nfs3::cookie3::default();
    let mut cookieverf = nfs3::cookieverf3::default();
    let mut entries = Vec::new();
    loop {
        let readdirplus = connection
            .readdirplus(&nfs3::READDIRPLUS3args {
                dir: dir_handle.clone(),
                cookie,
                cookieverf,
                maxcount: 128 * 1024,
                dircount: 128 * 1024,
            })
            .await
            .map_err(nfs_error_to_io)?;
        let readdirplus = nfs_result(readdirplus, "odczyt katalogu NFS")?;
        let chunk = readdirplus.reply.entries.into_inner();
        cookie = chunk
            .last()
            .map(|entry| entry.cookie)
            .unwrap_or_else(nfs3::cookie3::default);
        cookieverf = readdirplus.cookieverf;
        for entry in chunk {
            let name = String::from_utf8_lossy(entry.name.as_ref()).into_owned();
            if name == "." || name == ".." {
                continue;
            }
            let metadata = match entry.name_attributes {
                Nfs3Option::Some(attrs) => nfs_metadata_to_remote(&attrs),
                Nfs3Option::None => RemoteMetadata::default(),
            };
            let metadata = if metadata.is_symlink() {
                match entry.name_handle {
                    Nfs3Option::Some(handle) => match nfs_readlink(connection, handle).await {
                        Ok(target) => metadata.symlink(target),
                        Err(_) => metadata,
                    },
                    Nfs3Option::None => metadata,
                }
            } else {
                metadata
            };
            let full_path = if path == Path::new("/") {
                Path::new("/").join(&name)
            } else {
                path.join(&name)
            };
            entries.push(RemoteFile {
                path: full_path,
                metadata,
            });
        }
        if readdirplus.reply.eof {
            break;
        }
    }
    Ok(entries)
}

async fn nfs_stat(connection: &mut NfsConnection, path: &Path) -> io::Result<RemoteFile> {
    let handle = nfs_lookup_path(connection, path).await?;
    let attrs = connection
        .getattr(&nfs3::GETATTR3args {
            object: handle.clone(),
        })
        .await
        .map_err(nfs_error_to_io)?;
    let attrs = nfs_result(attrs, "pobieranie atrybutów NFS")?.obj_attributes;
    let mut metadata = nfs_metadata_to_remote(&attrs);
    if metadata.is_symlink() {
        if let Ok(target) = nfs_readlink(connection, handle).await {
            metadata = metadata.symlink(target);
        }
    }
    Ok(RemoteFile {
        path: if path.as_os_str().is_empty() {
            PathBuf::from("/")
        } else {
            path.to_path_buf()
        },
        metadata,
    })
}

async fn nfs_readlink(
    connection: &mut NfsConnection,
    handle: nfs3::nfs_fh3,
) -> io::Result<PathBuf> {
    let result = connection
        .readlink(&nfs3::READLINK3args { symlink: handle })
        .await
        .map_err(nfs_error_to_io)?;
    let result = nfs_result(result, "odczyt linku NFS")?;
    Ok(PathBuf::from(
        String::from_utf8_lossy(result.data.as_ref()).into_owned(),
    ))
}

async fn nfs_exists(connection: &mut NfsConnection, path: &Path) -> io::Result<bool> {
    match nfs_lookup_path(connection, path).await {
        Ok(_) => Ok(true),
        Err(error) => {
            let message = error.to_string();
            if message.contains("NFS3ERR_NOENT") || message.contains("NFS3ERR_NOTDIR") {
                Ok(false)
            } else {
                Err(error)
            }
        }
    }
}

async fn nfs_create_dir(connection: &mut NfsConnection, path: &Path) -> io::Result<()> {
    let parent = path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("/"));
    let name = path
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .ok_or_else(|| io::Error::other("nie można utworzyć katalogu NFS"))?;
    let parent_handle = nfs_lookup_path(connection, parent).await?;
    let result = connection
        .mkdir(&nfs3::MKDIR3args {
            where_: nfs3::diropargs3 {
                dir: parent_handle,
                name: filename3::from(name.as_bytes()),
            },
            attributes: nfs3::sattr3::default(),
        })
        .await
        .map_err(nfs_error_to_io)?;
    let _ = nfs_result(result, "tworzenie katalogu NFS")?;
    Ok(())
}

async fn nfs_rename(connection: &mut NfsConnection, src: &Path, dest: &Path) -> io::Result<()> {
    let src_parent = src
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("/"));
    let dest_parent = dest
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("/"));
    let src_name = src
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .ok_or_else(|| io::Error::other("nie można określić źródła NFS"))?;
    let dest_name = dest
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .ok_or_else(|| io::Error::other("nie można określić celu NFS"))?;
    let src_parent_handle = nfs_lookup_path(connection, src_parent).await?;
    let dest_parent_handle = nfs_lookup_path(connection, dest_parent).await?;
    let result = connection
        .rename(&nfs3::RENAME3args {
            from: nfs3::diropargs3 {
                dir: src_parent_handle,
                name: filename3::from(src_name.as_bytes()),
            },
            to: nfs3::diropargs3 {
                dir: dest_parent_handle,
                name: filename3::from(dest_name.as_bytes()),
            },
        })
        .await
        .map_err(nfs_error_to_io)?;
    let _ = nfs_result(result, "zmiana nazwy NFS")?;
    Ok(())
}

async fn nfs_remove_file(connection: &mut NfsConnection, path: &Path) -> io::Result<()> {
    let parent = path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("/"));
    let name = path
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .ok_or_else(|| io::Error::other("nie można usunąć pliku NFS"))?;
    let parent_handle = nfs_lookup_path(connection, parent).await?;
    let result = connection
        .remove(&nfs3::REMOVE3args {
            object: nfs3::diropargs3 {
                dir: parent_handle,
                name: filename3::from(name.as_bytes()),
            },
        })
        .await
        .map_err(nfs_error_to_io)?;
    let _ = nfs_result(result, "usuwanie pliku NFS")?;
    Ok(())
}

async fn nfs_remove_dir(connection: &mut NfsConnection, path: &Path) -> io::Result<()> {
    let parent = path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("/"));
    let name = path
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .ok_or_else(|| io::Error::other("nie można usunąć katalogu NFS"))?;
    let parent_handle = nfs_lookup_path(connection, parent).await?;
    let result = connection
        .rmdir(&nfs3::RMDIR3args {
            object: nfs3::diropargs3 {
                dir: parent_handle,
                name: filename3::from(name.as_bytes()),
            },
        })
        .await
        .map_err(nfs_error_to_io)?;
    let _ = nfs_result(result, "usuwanie katalogu NFS")?;
    Ok(())
}

async fn nfs_download_file(
    connection: &mut NfsConnection,
    src: &Path,
    dest: &mut dyn Write,
    mut progress: Option<&mut ProgressReporter>,
) -> io::Result<u64> {
    let handle = nfs_lookup_path(connection, src).await?;
    let mut offset = 0u64;
    let mut written = 0u64;
    loop {
        let read = connection
            .read(&nfs3::READ3args {
                file: handle.clone(),
                offset,
                count: 128 * 1024,
            })
            .await
            .map_err(nfs_error_to_io)?;
        let read = nfs_result(read, "odczyt pliku NFS")?;
        let chunk = read.data.0;
        if chunk.is_empty() {
            break;
        }
        dest.write_all(chunk.as_ref())?;
        written += chunk.len() as u64;
        offset += chunk.len() as u64;
        if let Some(progress) = progress.as_deref_mut() {
            progress.add_counts(
                ItemCounts {
                    files: 0,
                    directories: 0,
                    bytes: chunk.len() as u64,
                },
                "Trwa kopiowanie danych.",
                Some(src),
                None,
            );
        }
        if read.eof {
            break;
        }
    }
    Ok(written)
}

async fn nfs_create_file_handle(
    connection: &mut NfsConnection,
    path: &Path,
) -> io::Result<nfs3::nfs_fh3> {
    let parent = path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("/"));
    let name = path
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .ok_or_else(|| io::Error::other("nie można utworzyć pliku NFS"))?;
    let parent_handle = nfs_lookup_path(connection, parent).await?;
    let created = connection
        .create(&nfs3::CREATE3args {
            where_: nfs3::diropargs3 {
                dir: parent_handle,
                name: filename3::from(name.as_bytes()),
            },
            how: nfs3::createhow3::UNCHECKED(nfs3::sattr3::default()),
        })
        .await
        .map_err(nfs_error_to_io)?;
    let created = nfs_result(created, "tworzenie pliku NFS")?;
    match created.obj {
        Nfs3Option::Some(handle) => Ok(handle),
        Nfs3Option::None => Err(io::Error::other("serwer NFS nie zwrócił uchwytu pliku")),
    }
}

async fn nfs_upload_file(
    connection: &mut NfsConnection,
    path: &Path,
    _size_hint: u64,
    reader: &mut dyn Read,
    mut progress: Option<&mut ProgressReporter>,
) -> io::Result<u64> {
    let file_handle = nfs_create_file_handle(connection, path).await?;
    let mut offset = 0u64;
    let mut buffer = vec![0u8; 128 * 1024];
    loop {
        let read = reader.read(&mut buffer)?;
        if read == 0 {
            break;
        }
        let write = connection
            .write(&nfs3::WRITE3args {
                file: file_handle.clone(),
                offset,
                count: read as u32,
                stable: nfs3::stable_how::FILE_SYNC,
                data: Opaque::borrowed(&buffer[..read]),
            })
            .await
            .map_err(nfs_error_to_io)?;
        let write = nfs_result(write, "zapis pliku NFS")?;
        offset += write.count as u64;
        if let Some(progress) = progress.as_deref_mut() {
            progress.add_counts(
                ItemCounts {
                    files: 0,
                    directories: 0,
                    bytes: write.count as u64,
                },
                "Trwa kopiowanie danych.",
                None,
                Some(path),
            );
        }
    }
    Ok(offset)
}

fn nfs_error_to_io(error: nfs3_client::error::Error) -> io::Error {
    io::Error::other(error.to_string())
}

fn ftp_transfer_error(error: suppaftp::FtpError) -> io::Error {
    match error {
        suppaftp::FtpError::ConnectionError(error) => error,
        error => remote_error_to_io(remotefs::RemoteError::new_ex(
            remotefs::RemoteErrorType::ProtocolError,
            error,
        )),
    }
}

fn send_ftp_payload(
    connection: &mut suppaftp::NativeTlsFtpStream,
    path: &Path,
    reader: impl Read,
    expected: u64,
) -> io::Result<u64> {
    use suppaftp::TlsStream;

    let mut stream = connection
        .put_with_stream(remote_shell_path(path))
        .map_err(ftp_transfer_error)?;
    let written = progress_io::copy_sized(reader, &mut stream, expected);
    let closed = match &mut stream {
        suppaftp::DataStream::Ssl(channel) => {
            let tls = channel.mut_ref();
            tls.shutdown().and_then(|()| finish_ftps_socket_write(tls.get_ref()))
        }
        suppaftp::DataStream::Tcp(_) => Ok(()),
    };
    let confirmed = connection.finalize_put_stream(stream).map_err(ftp_transfer_error);
    let sent = written?;
    closed?;
    confirmed?;
    Ok(sent)
}

fn finish_ftps_socket_write(mut socket: &TcpStream) -> io::Result<()> {
    socket.shutdown(std::net::Shutdown::Write)?;

    // Closing a Windows socket with unread data can reset the connection
    // before the peer consumes the whole upload. Discard remaining transport
    // bytes after sending close_notify. The control channel confirms the transfer.
    let deadline = Instant::now() + FTP_IO_TIMEOUT;
    let mut buffer = [0; 4096];
    loop {
        let remaining = deadline.saturating_duration_since(Instant::now());
        if remaining.is_zero() {
            return Err(io::Error::new(
                io::ErrorKind::TimedOut,
                "Serwer FTPS nie zamknął kanału danych.",
            ));
        }
        socket.set_read_timeout(Some(remaining.max(Duration::from_millis(1))))?;
        if socket.read(&mut buffer)? == 0 {
            return Ok(());
        }
    }
}

fn connect_ftp_data_socket(address: SocketAddr) -> suppaftp::FtpResult<TcpStream> {
    let stream = TcpStream::connect_timeout(&address, FTP_IO_TIMEOUT)
        .map_err(suppaftp::FtpError::ConnectionError)?;
    set_ftp_socket_timeout(&stream).map_err(suppaftp::FtpError::ConnectionError)?;
    Ok(stream)
}

fn set_ftp_socket_timeout(stream: &TcpStream) -> io::Result<()> {
    stream.set_read_timeout(Some(FTP_IO_TIMEOUT))?;
    stream.set_write_timeout(Some(FTP_IO_TIMEOUT))
}

fn connect_remote_client(resource: &NetworkResource) -> io::Result<RemoteClient> {
    connect_remote_client_with_limit(resource, SSH_IDLE_LIMIT)
}

fn connect_remote_client_unless_canceled(
    resource: &NetworkResource,
    cancel: &AtomicBool,
) -> io::Result<RemoteClient> {
    let client = connect_remote_client(resource);
    ensure_not_canceled(cancel)?;
    client
}

fn connect_remote_client_with_limit(
    resource: &NetworkResource,
    ssh_idle_limit: Duration,
) -> io::Result<RemoteClient> {
    match resource.protocol {
        NetworkProtocol::Ftp | NetworkProtocol::Ftps => {
            // Explicit FTPS upgrades an FTP control connection with AUTH TLS.
            let (host, port) = parse_host_and_port(&resource.host, FTP_CONTROL_PORT);
            if host.is_empty() {
                return Err(io::Error::other("brak hosta połączenia"));
            }
            let mut client = FtpFs::new(&host, port).passive_stream_builder(connect_ftp_data_socket);
            if !resource.anonymous && !resource.username.trim().is_empty() {
                client = client.username(resource.username.trim());
            }
            if !resource.anonymous && !resource.password.is_empty() {
                client = client.password(&resource.password);
            }
            if resource.protocol == NetworkProtocol::Ftps {
                client = client.secure(false, false);
            }
            let mut client = RemoteClient::Ftp(client);
            client.connect()?;
            Ok(client)
        }
        NetworkProtocol::Sftp => {
            let (host, port) = parse_host_and_port(&resource.host, 22);
            if host.is_empty() {
                return Err(io::Error::other("brak hosta połączenia"));
            }
            let runtime = Arc::new(
                tokio::runtime::Builder::new_current_thread()
                    .enable_all()
                    .build()
                    .map_err(|error| io::Error::other(error.to_string()))?,
            );
            let mut opts = SshOpts::new(&host)
                .port(port)
                .connection_timeout(ssh_idle_limit);
            if !resource.username.trim().is_empty() {
                opts = opts.username(resource.username.trim());
            }
            if !resource.password.is_empty() {
                opts = opts.password(&resource.password);
            }
            if !resource.ssh_key.trim().is_empty() {
                opts = opts.key_storage(Box::new(FixedSshKeyStorage {
                    path: PathBuf::from(resource.ssh_key.trim()),
                }));
            }
            let mut client = RemoteClient::Sftp(SftpFs::russh(opts, runtime));
            client.connect()?;
            Ok(client)
        }
        NetworkProtocol::WebDav => {
            let base_url = normalize_webdav_base_url(&resource.host);
            if base_url == "http://" {
                return Err(io::Error::other("brak hosta połączenia"));
            }
            let username = if resource.anonymous {
                ""
            } else {
                resource.username.trim()
            };
            let password = if resource.anonymous {
                ""
            } else {
                resource.password.as_str()
            };
            let transfer = HttpSession {
                resource: resource.clone(),
                client: HttpClient::builder()
                    .connect_timeout(Duration::from_secs(15))
                    .timeout(None)
                    .build()
                    .map_err(reqwest_error_to_io)?,
                base_url: Url::parse(&format!("{}/", base_url.trim_end_matches('/')))
                    .map_err(io::Error::other)?,
            };
            let mut client =
                RemoteClient::WebDav(WebDAVFs::new(username, password, &base_url), transfer);
            client.connect()?;
            Ok(client)
        }
        NetworkProtocol::Http | NetworkProtocol::Https => {
            let mut client = RemoteClient::Http(HttpSession::new(resource.clone())?);
            client.connect()?;
            Ok(client)
        }
        NetworkProtocol::Smb => Err(io::Error::other(
            "SMB jest obsługiwane przez ścieżkę sieciową Windows",
        )),
        NetworkProtocol::Nfs => Ok(RemoteClient::Nfs(NfsSession::new(resource.clone())?)),
    }
}

fn read_remote_entries(remote: &RemoteLocation) -> io::Result<Vec<PanelEntry>> {
    if is_sftp_sudo_location(remote) {
        return read_sftp_entries_via_sudo(remote);
    }
    let mut client = connect_remote_client(&remote.resource)?;
    let entries = client
        .list_dir(&remote.path)?
        .into_iter()
        .filter(|file| {
            let name = file.name();
            name != "." && name != ".."
        })
        .map(PanelEntry::from_remote_file)
        .collect::<Vec<_>>();
    client.disconnect();
    Ok(entries)
}

#[derive(Clone)]
struct ArchiveListItem {
    path: PathBuf,
    is_dir: bool,
    size: Option<u64>,
    created_label: Option<String>,
    modified_label: Option<String>,
    checksum: Option<String>,
    safe_local_member: bool,
    has_relative_name: bool,
}

#[derive(Clone)]
struct ArchiveExtractJob {
    archive_path: PathBuf,
    items: Vec<PathBuf>,
    destination: PathBuf,
}

enum ProcessOutputEvent {
    Stdout(Vec<u8>),
    Stderr(Vec<u8>),
}

const ARCHIVE_REQUIRES_7ZIP: &str = "Do obsługi archiwów potrzebny jest 7-Zip. Amiga FM obsługuje też przenośny 7-Zip w swoim folderze narzędzi";

fn seven_zip_executable() -> io::Result<PathBuf> {
    let standard = ["ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"].into_iter()
        .filter_map(std::env::var_os)
        .map(|path| PathBuf::from(path).join("7-Zip").join("7z.exe"));
    let path = std::env::var_os("PATH").unwrap_or_default();
    standard.chain(std::env::split_paths(&path).map(|path| path.join("7z.exe")))
        .find(|path| path.is_absolute() && path.is_file())
        .or_else(|| {
            std::env::var_os("LOCALAPPDATA")
                .and_then(|directory| private_seven_zip_executable(Path::new(&directory)))
        })
        .ok_or_else(|| io::Error::new(io::ErrorKind::NotFound, ARCHIVE_REQUIRES_7ZIP))
}

fn private_seven_zip_executable(local_app_data: &Path) -> Option<PathBuf> {
    let tools = local_app_data.join("AmigaFmNative").join("tools").join("7-Zip");
    let executable = tools.join("7z.exe");
    (tools.is_absolute() && executable.is_file() && tools.join("7z.dll").is_file())
        .then_some(executable)
}

fn archive_can_be_updated(archive: &ArchiveLocation) -> bool {
    archive.archive_path.extension().and_then(OsStr::to_str)
        .is_some_and(|ext| matches!(ext.to_ascii_lowercase().as_str(), "7z" | "zip" | "tar" | "wim"))
        && fs::metadata(&archive.archive_path).is_ok_and(|metadata| !metadata.permissions().readonly())
}

fn archive_folder_unavailable(archive: &ArchiveLocation) -> Option<&'static str> {
    if seven_zip_executable().is_err() {
        Some(ARCHIVE_REQUIRES_7ZIP)
    } else if !archive_can_be_updated(archive) {
        Some("Archiwum jest tylko do odczytu")
    } else if !archive.inside_path.iter().all(|name| file_apps::validate_filename(&name.to_string_lossy()).is_ok()) {
        Some("Bieżąca ścieżka w archiwum zawiera nazwę niedozwoloną w Windows")
    } else {
        None
    }
}

fn seven_zip_command() -> io::Result<Command> {
    let mut command = Command::new(seven_zip_executable()?);
    command
        .arg("-sccUTF-8")
        .creation_flags(CREATE_NO_WINDOW_FLAG)
        .stdout(Stdio::piped())
        .stderr(Stdio::piped());
    Ok(command)
}

fn run_7z<I, S>(args: I) -> io::Result<Output>
where
    I: IntoIterator<Item = S>,
    S: AsRef<OsStr>,
{
    seven_zip_command()?.args(args).output()
}

fn run_7z_checked<I, S>(args: I) -> io::Result<String>
where
    I: IntoIterator<Item = S>,
    S: AsRef<OsStr>,
{
    checked_7z_output(run_7z(args)?)
}

fn checked_7z_output(output: Output) -> io::Result<String> {
    check_7z_status(&output)?;
    Ok(String::from_utf8(output.stdout)
        .unwrap_or_else(|error| String::from_utf8_lossy(error.as_bytes()).into_owned()))
}

fn check_7z_status(output: &Output) -> io::Result<()> {
    if output.status.success() {
        Ok(())
    } else {
        let stderr = String::from_utf8_lossy(&output.stderr);
        let stdout = String::from_utf8_lossy(&output.stdout);
        Err(io::Error::other(if !stderr.trim().is_empty() {
            stderr.trim().to_string()
        } else if !stdout.trim().is_empty() {
            stdout.trim().to_string()
        } else {
            format!("7-Zip zakończył pracę kodem {}", output.status)
        }))
    }
}

fn spawn_process_output_reader<R>(
    mut reader: R,
    sender: Sender<ProcessOutputEvent>,
    stderr: bool,
) -> thread::JoinHandle<()>
where
    R: Read + Send + 'static,
{
    thread::spawn(move || {
        let mut buffer = [0u8; 4096];
        loop {
            let Ok(read) = reader.read(&mut buffer) else {
                break;
            };
            if read == 0 {
                break;
            }
            let chunk = buffer[..read].to_vec();
            let event = if stderr {
                ProcessOutputEvent::Stderr(chunk)
            } else {
                ProcessOutputEvent::Stdout(chunk)
            };
            if sender.send(event).is_err() {
                break;
            }
        }
    })
}

fn last_7z_progress_ratio(text: &str) -> Option<f64> {
    for (percent_index, _) in text.match_indices('%').rev() {
        let before = &text[..percent_index];
        let mut digits_reversed = String::new();
        let mut found_digit = false;
        for ch in before.chars().rev() {
            if ch.is_ascii_digit() {
                digits_reversed.push(ch);
                found_digit = true;
                continue;
            }
            if found_digit {
                break;
            }
            if ch.is_whitespace() || ch == '\r' || ch == '\n' {
                continue;
            }
            break;
        }
        if digits_reversed.is_empty() {
            continue;
        }
        let digits = digits_reversed.chars().rev().collect::<String>();
        if let Ok(value) = digits.parse::<u8>() {
            if value <= 100 {
                return Some(value as f64 / 100.0);
            }
        }
    }
    None
}

fn trim_progress_tail(text: &mut String) {
    const MAX_CHARS: usize = 2048;
    if text.chars().count() <= MAX_CHARS {
        return;
    }
    let tail = text
        .chars()
        .rev()
        .take(MAX_CHARS)
        .collect::<String>()
        .chars()
        .rev()
        .collect::<String>();
    *text = tail;
}

fn update_7z_progress_from_chunk(
    chunk: &[u8],
    progress_tail: &mut String,
    progress: &mut ProgressReporter,
    status: &str,
    current: Option<&Path>,
    destination: Option<&Path>,
    base_counts: ItemCounts,
    phase_counts: ItemCounts,
) {
    progress_tail.push_str(&String::from_utf8_lossy(chunk));
    trim_progress_tail(progress_tail);
    if let Some(ratio) = last_7z_progress_ratio(progress_tail) {
        let counts = base_counts.added(phase_counts.scaled(ratio));
        progress.set_processed(counts, status, current, destination);
    }
}

fn run_7z_checked_with_progress<I, S>(
    args: I,
    progress: &mut ProgressReporter,
    status: &str,
    current: Option<&Path>,
    destination: Option<&Path>,
    base_counts: ItemCounts,
    phase_counts: ItemCounts,
) -> io::Result<()>
where
    I: IntoIterator<Item = S>,
    S: AsRef<OsStr>,
{
    let mut progress_tail = String::new();
    progress.set_processed(base_counts, status, current, destination);
    progress.force_update();
    let cancel = progress.cancel_flag.clone();
    let output = run_cancelable_7z(seven_zip_command()?.args(args), &cancel, None, |chunk| {
        if let Some(chunk) = chunk {
            update_7z_progress_from_chunk(
                chunk,
                &mut progress_tail,
                progress,
                status,
                current,
                destination,
                base_counts,
                phase_counts,
            );
        } else {
            progress.send_update_if_due(false);
        }
    })?;
    check_7z_status(&output)?;
    progress.set_processed(base_counts.added(phase_counts), status, current, destination);
    progress.force_update();
    Ok(())
}

fn run_cancelable_7z(
    command: &mut Command,
    cancel: &AtomicBool,
    stdout_limit: Option<usize>,
    mut on_output: impl FnMut(Option<&[u8]>),
) -> io::Result<Output> {
    if cancel.load(Ordering::Relaxed) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    let mut child = command.stdin(Stdio::null()).spawn()?;

    let stdout = child.stdout.take();
    let stderr = child
        .stderr
        .take()
        .ok_or_else(|| io::Error::other("nie udało się odczytać błędów 7-Zip"))?;
    let (sender, receiver) = mpsc::channel();
    let stdout_reader = stdout.map(|stdout| {
        let stdout = stdout.take(stdout_limit.map_or(u64::MAX, |limit| limit as u64));
        spawn_process_output_reader(stdout, sender.clone(), false)
    });
    let stderr_reader = spawn_process_output_reader(stderr, sender, true);

    let mut stdout_bytes = Vec::new();
    let mut stderr_bytes = Vec::new();
    let mut read_output = |mut next: Option<ProcessOutputEvent>, on_output: &mut dyn FnMut(Option<&[u8]>)| {
        while let Some(event) = next.take().or_else(|| receiver.try_recv().ok()) {
            match event {
                ProcessOutputEvent::Stdout(chunk) => {
                    on_output(Some(&chunk));
                    stdout_bytes.extend(chunk);
                }
                ProcessOutputEvent::Stderr(chunk) => stderr_bytes.extend(chunk),
            }
        }
        stdout_limit == Some(stdout_bytes.len())
    };
    let mut next = None;
    let status = loop {
        let reached_limit = read_output(next.take(), &mut on_output);
        if cancel.load(Ordering::Relaxed) {
            break Err(io::ErrorKind::Interrupted.into());
        }
        if reached_limit {
            let _ = child.kill();
            break child.wait();
        }
        match child.try_wait() {
            Ok(Some(status)) => break Ok(status),
            Err(error) => break Err(error),
            Ok(None) => {}
        }
        on_output(None);
        // Wake for new output or for the end of the process, not at a fixed interval.
        next = match receiver.recv_timeout(Duration::from_millis(50)) {
            Ok(event) => Some(event),
            Err(mpsc::RecvTimeoutError::Timeout) => None,
            Err(mpsc::RecvTimeoutError::Disconnected) => {
                unsafe { WaitForSingleObject(child.as_raw_handle(), 50) };
                None
            }
        };
    };
    if status.is_err() {
        let _ = child.kill();
        let _ = child.wait();
    }
    if let Some(reader) = stdout_reader {
        let _ = reader.join();
    }
    let _ = stderr_reader.join();
    read_output(None, &mut on_output);
    Ok(Output {
        status: status?,
        stdout: stdout_bytes,
        stderr: stderr_bytes,
    })
}

fn read_7z_item_prefix(
    archive_path: &Path,
    item: &Path,
    expected_size: Option<u64>,
    limit: usize,
    cancel: &AtomicBool,
) -> io::Result<Vec<u8>> {
    // Keep an extra byte so the renderer can distinguish complete text from a prefix.
    let capture_limit = limit + 1;
    let mut command = seven_zip_item_command(archive_path, item)?;
    let output = run_cancelable_7z(&mut command, cancel, Some(capture_limit), |_| {})?;
    if output.stdout.len() < capture_limit {
        check_7z_status(&output)?;
    }
    if expected_size.is_some_and(|size| size.min(capture_limit as u64) != output.stdout.len() as u64) {
        return Err(io::Error::other("Zawartość pliku w archiwum różni się od bieżącej listy. Odśwież panel"));
    }
    Ok(output.stdout)
}

fn seven_zip_item_command(archive: &Path, item: &Path) -> io::Result<Command> {
    let mut command = seven_zip_command()?;
    command.args(["x", "-so", "-spd", "-ssc", "-bso0", "-bsp0", "--"])
        .arg(archive)
        .arg(archive_inner_to_7z_arg(item));
    Ok(command)
}

// 7-Zip can also unpack these, but Windows installs or displays them.
fn enter_opens_archive(path: &Path) -> bool {
    is_archive_file_path(path)
        && !path.extension().and_then(OsStr::to_str).is_some_and(|extension| {
            ["msi", "msp", "chm", "appx", "msix", "appxbundle", "msixbundle"]
                .iter().any(|kind| extension.eq_ignore_ascii_case(kind))
        })
}

fn is_archive_file_path(path: &Path) -> bool {
    let Some(name) = path
        .file_name()
        .map(|name| name.to_string_lossy().to_lowercase())
    else {
        return false;
    };
    if name.ends_with(".tar.gz")
        || name.ends_with(".tar.bz2")
        || name.ends_with(".tar.xz")
        || name.ends_with(".tar.zst")
        || name.ends_with(".tar.lzma")
        || name.ends_with(".tar.lz")
        || name.ends_with(".tar.z")
        || name.ends_with(".cpio.gz")
        || name.ends_with(".part1.rar")
    {
        return true;
    }
    const EXTENSIONS: &[&str] = &[
        "7z",
        "zip",
        "zipx",
        "rar",
        "r00",
        "tar",
        "gz",
        "gzip",
        "tgz",
        "tpz",
        "bz2",
        "bzip2",
        "tbz",
        "tbz2",
        "xz",
        "txz",
        "zst",
        "tzst",
        "z",
        "taz",
        "lzma",
        "lzma86",
        "wim",
        "swm",
        "esd",
        "ppkg",
        "cab",
        "iso",
        "udf",
        "img",
        "ima",
        "vhd",
        "vhdx",
        "avhdx",
        "vdi",
        "vmdk",
        "qcow",
        "qcow2",
        "qcow2c",
        "dmg",
        "hfs",
        "hfsx",
        "apfs",
        "fat",
        "ntfs",
        "mbr",
        "gpt",
        "simg",
        "lpimg",
        "xar",
        "pkg",
        "xip",
        "ar",
        "a",
        "arj",
        "lha",
        "lzh",
        "chm",
        "msi",
        "msp",
        "nsis",
        "deb",
        "udeb",
        "rpm",
        "cpio",
        "squashfs",
        "cramfs",
        "apk",
        "jar",
        "xpi",
        "ipa",
        "appx",
        "msix",
        "appxbundle",
        "msixbundle",
        "b64",
        "pmd",
        "001",
    ];
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| EXTENSIONS.contains(&extension.to_ascii_lowercase().as_str()))
        .unwrap_or(false)
}

fn normalize_archive_inner_path(path: &Path) -> PathBuf {
    let text = path.to_string_lossy().replace('\\', "/");
    let mut parts = Vec::new();
    for part in text.split('/') {
        match part {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            value => parts.push(value.to_string()),
        }
    }
    PathBuf::from(parts.join("/"))
}

fn archive_inner_to_7z_arg(path: &Path) -> String {
    normalize_archive_inner_path(path)
        .to_string_lossy()
        .replace('\\', "/")
}

fn archive_internal_display_path(path: &Path) -> String {
    if path.as_os_str().is_empty() {
        String::new()
    } else {
        format!(": /{}", archive_inner_to_7z_arg(path))
    }
}

fn archive_entry_name(path: &Path) -> String {
    let text = archive_inner_to_7z_arg(path);
    text.rsplit('/')
        .next()
        .filter(|name| !name.is_empty())
        .unwrap_or(&text)
        .to_string()
}

fn archive_output_folder_name(path: &Path) -> String {
    let name = display_name(path);
    let lowered = name.to_lowercase();
    for suffix in [
        ".tar.gz",
        ".tar.bz2",
        ".tar.xz",
        ".tar.zst",
        ".tar.lzma",
        ".tar.lz",
        ".tar.z",
        ".part1.rar",
    ] {
        if lowered.ends_with(suffix) {
            return name[..name.len() - suffix.len()].to_string();
        }
    }
    path.file_stem()
        .map(|value| value.to_string_lossy().to_string())
        .filter(|value| !value.is_empty())
        .unwrap_or_else(|| "wypakowane".to_string())
}

fn extract_archive_copy(archive: &Path, item: &Path, size: Option<u64>, target: &Path, cancel: &AtomicBool)
    -> io::Result<()>
{
    let archive = fs::canonicalize(archive)?;
    let before = transfer_io::LocalPathState::regular_file(&archive)?
        .ok_or_else(|| io::Error::other("Źródło archiwum nie jest zwykłym plikiem"))?;
    let size = if size.is_none_or(|size| size == 0) {
        // 7-Zip can return success with zero output for either an empty or a missing member.
        let requested = archive_inner_to_7z_arg(item);
        let mut matches = parse_archive_list(&archive)?.into_iter()
            .filter(|entry| !entry.is_dir && archive_inner_to_7z_arg(&entry.path) == requested);
        match (matches.next(), matches.next()) {
            (Some(member), None) => size.or(member.size),
            _ => return Err(io::Error::other("Nie można jednoznacznie znaleźć pliku w archiwum. Odśwież panel")),
        }
    } else {
        size
    };
    transfer_io::stage_converted_file(target, false, cancel, |payload| {
        let file = fs::File::create(payload)?;
        let mut command = seven_zip_item_command(&archive, item)?;
        command.stdout(Stdio::from(file));
        let output = run_cancelable_7z(&mut command, cancel, None, |_| {})?;
        check_7z_status(&output)?;
        let size_on_disk = payload.metadata()?.len();
        if size.is_some_and(|size| size != size_on_disk)
            || transfer_io::LocalPathState::regular_file(&archive)?.as_ref() != Some(&before)
        {
            return Err(io::Error::other("Zawartość pliku w archiwum różni się od bieżącej listy. Odśwież panel"));
        }
        Ok(())
    })?;
    Ok(())
}

fn extract_archive_items_to_dir_progress(
    job: &ArchiveExtractJob,
    base_counts: ItemCounts,
    phase_counts: ItemCounts,
    progress: &mut ProgressReporter,
    tally: &mut transfer_io::ExtractionTally,
) -> io::Result<()> {
    unsafe {
        transfer_io::extract_to_stage(&job.destination, progress, tally, |temporary, progress| {
            let mut args = vec![
                OsStringLike::from("x"),
                OsStringLike::from("-bsp1"),
                OsStringLike::from("-y"),
                OsStringLike::from("-spd"),
                OsStringLike::from(format!("-o{}", temporary.display())),
                OsStringLike::from("--"),
                OsStringLike::from_path(&job.archive_path),
            ];
            for item in &job.items {
                args.push(OsStringLike::from(archive_inner_to_7z_arg(item)));
            }
            run_7z_checked_with_progress(
                args.iter().map(|arg| arg.as_os_str()),
                progress,
                "Trwa wypakowywanie archiwum.",
                Some(&job.archive_path),
                Some(&job.destination),
                base_counts,
                phase_counts,
            )
        })
    }
}

fn archive_extraction_summary(status: &str, tally: transfer_io::ExtractionTally) -> String {
    let mut result = status.to_owned();
    if tally.saved > 0 {
        result.push_str(&format!(" Zapisano {}.", pluralized_elements(tally.saved)));
    }
    if tally.skipped > 0 {
        result.push_str(&format!(" Pominięto {}.", pluralized_elements(tally.skipped)));
    }
    result
}

fn archive_write_path(path: &Path) -> io::Result<PathBuf> {
    if fs::symlink_metadata(path).is_ok_and(|metadata| metadata.file_type().is_symlink()) {
        fs::canonicalize(path)
    } else {
        Ok(path.to_path_buf())
    }
}

#[cfg(test)]
fn add_files_to_archive(
    archive: &ArchiveLocation,
    targets: &[PathBuf],
    base_dir: &Path,
    cancel: &AtomicBool,
) -> io::Result<()> {
    archive_incoming::add_without_history(archive, targets, base_dir, cancel)
}

fn stage_archive_update(
    destination: &Path,
    cancel: &AtomicBool,
    write: impl FnOnce(Option<&Path>, &Path) -> io::Result<()>,
) -> io::Result<()> {
    let before = if transfer_io::path_exists(destination)? {
        Some(
            transfer_io::LocalPathState::regular_file(destination)?
                .ok_or_else(|| io::Error::other("Archiwum docelowe nie jest zwykłym plikiem"))?,
        )
    } else {
        None
    };
    let original = before.as_ref().map(|_| destination);
    let extension = destination.extension()
        .ok_or_else(|| io::Error::other("Nie można określić formatu archiwum docelowego"))?;
    let prepare = |payload: &Path| {
        if cancel.load(Ordering::Relaxed) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        let output = payload.with_extension(extension);
        write(original, &output)?;
        transfer_io::rename_new(&output, payload)?;
        if cancel.load(Ordering::Relaxed) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        Ok(())
    };
    match &before {
        Some(expected) => transfer_io::stage_existing_local_file(destination, expected, prepare),
        None => transfer_io::stage_local_file(destination, None, prepare),
    }
}

fn archive_add_from_directory(
    original: Option<&Path>,
    output: &Path,
    base_dir: &Path,
    inputs: &[&Path],
    cancel: &AtomicBool,
) -> io::Result<()> {
    let mut command = archive_add_command(original, output, base_dir, &[])?;
    for input in inputs {
        command.arg(Path::new(".").join(input));
    }
    checked_7z_output(run_cancelable_7z(&mut command, cancel, None, |_| {})?).map(|_| ())
}

fn archive_add_command(
    original: Option<&Path>, output: &Path, base_dir: &Path, options: &[&str],
) -> io::Result<Command> {
    let mut command = seven_zip_command()?;
    command.current_dir(base_dir);
    command.arg("a").arg("-sse").args(options);
    if let Some(original) = original {
        // Write the updated archive to a separate file without modifying the base archive.
        let mut output_spec = std::ffi::OsString::from("-u!");
        output_spec.push(output.as_os_str());
        command.arg("-u-").arg(output_spec).arg("--").arg(original);
    } else {
        command.arg("--").arg(output);
    }
    Ok(command)
}

fn default_archive_name(targets: &[PathBuf]) -> String {
    match targets {
        [single] => format!("{}.7z", display_name(single)),
        [] => "archiwum.7z".to_string(),
        _ => "archiwum.7z".to_string(),
    }
}

fn ensure_archive_create_extension(mut path: PathBuf, format: ArchiveFormat) -> PathBuf {
    let Some(file_name) = path
        .file_name()
        .map(|value| value.to_string_lossy().to_string())
    else {
        return path;
    };
    let desired_suffix = format!(".{}", format.extension());
    let lowered = file_name.to_ascii_lowercase();
    if lowered.ends_with(&desired_suffix) {
        return path;
    }
    for known in ArchiveFormat::ALL {
        let known_suffix = format!(".{}", known.extension());
        if lowered.ends_with(&known_suffix) {
            let prefix_len = file_name.len().saturating_sub(known_suffix.len());
            path.set_file_name(format!("{}{}", &file_name[..prefix_len], desired_suffix));
            return path;
        }
    }
    path.set_file_name(format!("{file_name}{desired_suffix}"));
    path
}

fn archive_output_path(base_dir: &Path, options: &ArchiveCreateOptions) -> PathBuf {
    let mut path = PathBuf::from(options.name.trim());
    if path.as_os_str().is_empty() {
        path = PathBuf::from(format!("archiwum.{}", options.format.extension()));
    }
    path = ensure_archive_create_extension(path, options.format);
    if path.is_absolute() {
        path
    } else {
        base_dir.join(path)
    }
}

fn archive_create_option_error(
    format: ArchiveFormat,
    single_file_source: bool,
    encrypted: bool,
) -> Option<&'static str> {
    if format.is_single_file_compressor() && !single_file_source {
        return Some(
            "Ten format kompresuje pojedynczy plik. Dla folderu lub wielu plików wybierz tar.gz.",
        );
    }
    if encrypted && !format.supports_encryption() {
        return Some("Szyfrowanie jest dostępne dla 7z i zip.");
    }
    None
}

fn archive_password_error(encrypted: bool, has_password: bool) -> Option<&'static str> {
    match (encrypted, has_password) {
        (true, false) => Some("Podaj hasło albo odznacz Szyfruj archiwum."),
        (false, true) => Some("Zaznacz Szyfruj archiwum albo wyczyść hasło."),
        _ => None,
    }
}

// 7-Zip would update an archive that already has this name.
fn archive_name_error(output: &Path, split: bool) -> Option<String> {
    let mut first_part = output.as_os_str().to_owned();
    first_part.push(".001");
    for path in [Some(output), split.then_some(Path::new(&first_part))].into_iter().flatten() {
        match transfer_io::path_exists(path) {
            Ok(false) => {}
            Ok(true) => return Some(format!("Nazwa {} jest zajęta. Wpisz inną nazwę.", display_name(path))),
            Err(error) => return Some(format!("Nie można użyć tej nazwy. {error}")),
        }
    }
    None
}

fn create_archive_with_7z_progress(
    output_path: &Path,
    targets: &[PathBuf],
    options: &ArchiveCreateOptions,
    source_counts: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<()> {
    if targets.is_empty() {
        return Err(io::Error::other("brak elementów do archiwizacji"));
    }
    let single_file_source = matches!(targets, [path] if path.is_file());
    if let Some(reason) =
        archive_create_option_error(options.format, single_file_source, options.encrypted)
    {
        return Err(io::Error::other(reason));
    }
    if let Some(reason) = archive_name_error(output_path, !options.volume_size.trim().is_empty()) {
        return Err(io::Error::new(io::ErrorKind::AlreadyExists, reason));
    }
    if let Some(parent) = output_path.parent() {
        fs::create_dir_all(parent)?;
    }
    if options.format.compressed_tar_codec().is_some() {
        return create_compressed_tar_archive_progress(
            output_path,
            targets,
            options,
            source_counts,
            progress,
        );
    }
    create_direct_7z_archive_progress(
        output_path,
        targets,
        options,
        ItemCounts::default(),
        source_counts,
        progress,
        "Trwa tworzenie archiwum.",
    )
}

fn archive_create_progress_total(source_counts: ItemCounts, format: ArchiveFormat) -> ItemCounts {
    if format.compressed_tar_codec().is_some() {
        ItemCounts {
            bytes: source_counts.bytes.saturating_mul(2),
            ..source_counts
        }
    } else {
        source_counts
    }
}

fn create_direct_7z_archive_progress(
    output_path: &Path,
    targets: &[PathBuf],
    options: &ArchiveCreateOptions,
    base_counts: ItemCounts,
    phase_counts: ItemCounts,
    progress: &mut ProgressReporter,
    status: &str,
) -> io::Result<()> {
    let mut args = vec![
        OsStringLike::from("a"),
        OsStringLike::from("-bsp1"),
        OsStringLike::from(format!("-t{}", options.format.seven_zip_type())),
        OsStringLike::from(format!("-mx={}", options.compression_level)),
    ];
    if options.encrypted {
        args.push(OsStringLike::from(format!("-p{}", options.password)));
        if options.format == ArchiveFormat::SevenZip {
            args.push(OsStringLike::from("-mhe=on"));
        }
        if options.format == ArchiveFormat::Zip && options.encryption.contains("AES") {
            args.push(OsStringLike::from("-mem=AES256"));
        }
    }
    if !options.volume_size.trim().is_empty() {
        args.push(OsStringLike::from(format!(
            "-v{}",
            options.volume_size.trim()
        )));
    }
    args.push(OsStringLike::from("--"));
    args.push(OsStringLike::from_path(output_path));
    for target in targets {
        args.push(OsStringLike::from_path(target));
    }
    run_7z_checked_with_progress(
        args.iter().map(|arg| arg.as_os_str()),
        progress,
        status,
        targets.first().map(PathBuf::as_path),
        Some(output_path),
        base_counts,
        phase_counts,
    )
}

fn create_compressed_tar_archive_progress(
    output_path: &Path,
    targets: &[PathBuf],
    options: &ArchiveCreateOptions,
    source_counts: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<()> {
    let codec = options
        .format
        .compressed_tar_codec()
        .ok_or_else(|| io::Error::other("nieobsługiwany format archiwum tar"))?;
    let temp_root = unique_temp_file_path("AmigaFmNativeArchiveCreate", "tar")?;
    fs::create_dir_all(&temp_root)?;
    let tar_name = compressed_tar_inner_name(output_path);
    let temp_tar = temp_root.join(tar_name);
    let result = (|| {
        let tar_options = ArchiveCreateOptions {
            format: ArchiveFormat::Tar,
            name: String::new(),
            compression_level: 0,
            encrypted: false,
            encryption: String::new(),
            password: String::new(),
            volume_size: String::new(),
        };
        create_direct_7z_archive_progress(
            &temp_tar,
            targets,
            &tar_options,
            ItemCounts::default(),
            source_counts,
            progress,
            "Trwa tworzenie tymczasowego archiwum tar.",
        )?;

        let mut compress_args = vec![
            OsStringLike::from("a"),
            OsStringLike::from("-bsp1"),
            OsStringLike::from(format!("-t{codec}")),
            OsStringLike::from(format!("-mx={}", options.compression_level)),
        ];
        if !options.volume_size.trim().is_empty() {
            compress_args.push(OsStringLike::from(format!(
                "-v{}",
                options.volume_size.trim()
            )));
        }
        compress_args.push(OsStringLike::from("--"));
        compress_args.push(OsStringLike::from_path(output_path));
        compress_args.push(OsStringLike::from_path(&temp_tar));
        run_7z_checked_with_progress(
            compress_args.iter().map(|arg| arg.as_os_str()),
            progress,
            "Trwa kompresowanie archiwum tar.",
            Some(&temp_tar),
            Some(output_path),
            source_counts,
            ItemCounts {
                files: 0,
                directories: 0,
                bytes: source_counts.bytes,
            },
        )
    })();
    let _ = fs::remove_dir_all(&temp_root);
    result
}

fn compressed_tar_inner_name(output_path: &Path) -> String {
    let name = display_name(output_path);
    let lowered = name.to_ascii_lowercase();
    for suffix in [".gz", ".bz2", ".xz"] {
        if lowered.ends_with(suffix) {
            let prefix_len = name.len().saturating_sub(suffix.len());
            return name[..prefix_len].to_string();
        }
    }
    format!("{name}.tar")
}

fn split_part_number(path: &Path) -> Option<u64> {
    path.extension()?.to_str().filter(|extension| extension.bytes().all(|byte| byte.is_ascii_digit()))?.parse().ok()
}

fn are_split_archive_parts<'a>(mut paths: impl Iterator<Item = &'a PathBuf>) -> bool {
    let Some(first) = paths.next().filter(|path| split_part_number(path).is_some()) else { return false; };
    let mut paths = paths.peekable();
    paths.peek().is_some()
        && paths.all(|path| split_part_number(path).is_some()
            && path.with_extension("").as_os_str().eq_ignore_ascii_case(first.with_extension("")))
}

fn joined_archive_default_name(first_part: &Path) -> String {
    let name = display_name(first_part);
    let lowered = name.to_lowercase();
    for suffix in [".001", ".002", ".003"] {
        if lowered.ends_with(suffix) {
            return name[..name.len() - suffix.len()].to_string();
        }
    }
    format!("{name}.joined")
}

fn join_split_files(parts: &[PathBuf], output: &Path, cancel: &AtomicBool) -> io::Result<()> {
    if parts.len() < 2 {
        return Err(io::Error::other("zaznacz co najmniej dwie części"));
    }
    if let Some(parent) = output.parent() {
        fs::create_dir_all(parent)?;
    }
    transfer_io::stage_local_file(output, None, |temporary| {
        let mut writer = fs::File::create(temporary)?;
        let mut buffer = vec![0u8; 1024 * 1024];
        for part in parts {
            let mut reader = fs::File::open(part)?;
            loop {
                if cancel.load(Ordering::Relaxed) {
                    return Err(io::ErrorKind::Interrupted.into());
                }
                let read = reader.read(&mut buffer)?;
                if read == 0 {
                    break;
                }
                writer.write_all(&buffer[..read])?;
            }
        }
        writer.sync_all()?;
        if cancel.load(Ordering::Relaxed) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        Ok(())
    })
}

#[derive(Clone)]
struct ChecksumVerifyReport;

impl ChecksumVerifyReport {
    fn success_message(&self) -> String {
        "Suma kontrolna jest poprawna".to_string()
    }
}

fn checksum_output_path(base_dir: &Path, targets: &[PathBuf]) -> PathBuf {
    match targets {
        [single] => {
            let parent = single.parent().unwrap_or(base_dir);
            parent.join(format!("{}.sha256", display_name(single)))
        }
        _ => base_dir.join("checksums.sha256"),
    }
}

fn is_sha256_checksum_path(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| extension.eq_ignore_ascii_case("sha256"))
        .unwrap_or(false)
}

fn resolve_checksum_file_for_target(target: &Path) -> Result<PathBuf, String> {
    if is_sha256_checksum_path(target) {
        return Ok(target.to_path_buf());
    }
    let parent = target.parent().unwrap_or_else(|| Path::new("."));
    let candidate = parent.join(format!("{}.sha256", display_name(target)));
    if candidate.exists() {
        Ok(candidate)
    } else {
        Err(format!(
            "Nie znaleziono pliku sumy kontrolnej. Oczekiwany plik to {}. Możesz też zaznaczyć bezpośrednio plik .sha256.",
            candidate.display()
        ))
    }
}

fn collect_checksum_files(path: &Path, out: &mut Vec<PathBuf>, cancel: &AtomicBool) -> io::Result<()> {
    if cancel.load(Ordering::Relaxed) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    let metadata = fs::metadata(path)?;
    if metadata.is_file() {
        out.push(path.to_path_buf());
    } else if metadata.is_dir() {
        for child in fs::read_dir(path)? {
            collect_checksum_files(&child?.path(), out, cancel)?;
        }
    }
    Ok(())
}

fn compute_sha256(path: &Path, buffer: &mut [u8], cancel: &AtomicBool) -> io::Result<String> {
    use sha2::{Digest, Sha256};
    let mut hash = Sha256::new();
    let mut file = fs::File::open(path)?;
    loop {
        if cancel.load(Ordering::Relaxed) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        let read = file.read(buffer)?;
        if read == 0 {
            break;
        }
        hash.update(&buffer[..read]);
    }
    Ok(format!("{:x}", hash.finalize()))
}

fn checksum_output_in_sources(output: &Path, sources: &[PathBuf]) -> io::Result<bool> {
    let output = fs::canonicalize(output)?;
    for source in sources {
        if output.starts_with(fs::canonicalize(source)?) {
            return Ok(true);
        }
    }
    Ok(false)
}

fn create_sha256_file(
    targets: &[PathBuf],
    output: &Path,
    replace: Option<transfer_io::LocalPathState>,
    cancel: &AtomicBool,
) -> io::Result<()> {
    let mut files = Vec::new();
    for target in targets {
        collect_checksum_files(target, &mut files, cancel)?;
    }
    if files.is_empty() {
        return Err(io::Error::other("brak plików do policzenia sumy"));
    }
    if replace.is_some() && checksum_output_in_sources(output, &files)? {
        return Err(io::Error::other("Plik sum znajduje się wśród danych wejściowych. Wybierz inną nazwę."));
    }
    let base = output.parent().unwrap_or_else(|| Path::new("."));
    let mut contents = String::new();
    let mut buffer = vec![0u8; 1024 * 1024];
    for file in files {
        let hash = compute_sha256(&file, &mut buffer, cancel)?;
        let name = file
            .strip_prefix(base)
            .unwrap_or(file.as_path())
            .to_string_lossy()
            .replace('\\', "/");
        contents.push_str(&format!("{hash} *{name}\n"));
    }
    transfer_io::stage_local_file(output, replace, |temporary| {
        let mut writer = fs::File::create(temporary)?;
        writer.write_all(contents.as_bytes())?;
        writer.sync_all()?;
        if cancel.load(Ordering::Relaxed) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        Ok(())
    })
}

fn verify_sha256_file(checksum_file: &Path, cancel: &AtomicBool) -> io::Result<ChecksumVerifyReport> {
    let contents = fs::read_to_string(checksum_file).map_err(|error| {
        io::Error::other(format!(
            "Nie można odczytać pliku sumy kontrolnej {}: {error}",
            checksum_file.display()
        ))
    })?;
    let base = checksum_file.parent().unwrap_or_else(|| Path::new("."));
    let mut checked = 0usize;
    let mut failed = Vec::new();
    let mut missing = Vec::new();
    let mut unreadable = Vec::new();
    let mut buffer = vec![0u8; 1024 * 1024];
    for line in contents.lines() {
        if cancel.load(Ordering::Relaxed) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        let trimmed = line.trim();
        if trimmed.is_empty() || trimmed.starts_with('#') {
            continue;
        }
        let mut parts = trimmed.splitn(2, char::is_whitespace);
        let expected = parts.next().unwrap_or("").to_ascii_lowercase();
        let name = parts.next().unwrap_or("").trim().trim_start_matches('*');
        if expected.len() != 64 || name.is_empty() {
            continue;
        }
        let path = base.join(name);
        if !path.exists() {
            missing.push(name.to_string());
            continue;
        }
        let actual = match compute_sha256(&path, &mut buffer, cancel) {
            Ok(hash) => hash,
            Err(error) if is_canceled_io_error(&error) => return Err(error),
            Err(error) => {
                unreadable.push(format!("{name}: {error}"));
                continue;
            }
        };
        checked += 1;
        if actual != expected {
            failed.push(name.to_string());
        }
    }
    if checked == 0 && missing.is_empty() && unreadable.is_empty() {
        return Err(io::Error::other(
            "Ten plik nie zawiera sum SHA-256. Wybierz plik .sha256 albo plik, obok którego znajduje się odpowiadający mu plik .sha256.",
        ));
    }
    if !failed.is_empty() || !missing.is_empty() || !unreadable.is_empty() {
        let mut parts = Vec::new();
        if !failed.is_empty() {
            let mut names = failed.iter().take(5).map(String::as_str).collect::<Vec<_>>().join(", ");
            if failed.len() > 5 {
                names.push_str(&format!(" i jeszcze {}", failed.len() - 5));
            }
            parts.push(format!("Suma kontrolna jest niezgodna: {names}"));
        }
        if !missing.is_empty() {
            parts.push(format!("Nie znaleziono plików: {}", missing.join(", ")));
        }
        if !unreadable.is_empty() {
            parts.push(format!(
                "Nie udało się odczytać plików: {}",
                unreadable.join(", ")
            ));
        }
        return Err(io::Error::other(parts.join(". ")));
    }
    Ok(ChecksumVerifyReport)
}

struct OsStringLike(std::ffi::OsString);

impl OsStringLike {
    fn from<T: Into<std::ffi::OsString>>(value: T) -> Self {
        Self(value.into())
    }

    fn from_path(path: &Path) -> Self {
        Self(path.as_os_str().to_os_string())
    }

    fn as_os_str(&self) -> &OsStr {
        self.0.as_os_str()
    }
}

fn parse_archive_list(archive: &Path) -> io::Result<Vec<ArchiveListItem>> {
    parse_archive_list_with_cancel(archive, None)
}

fn parse_archive_list_with_cancel(archive: &Path, cancel: Option<&AtomicBool>) -> io::Result<Vec<ArchiveListItem>> {
    list_archive(archive, cancel).map(|(items, _)| items)
}

fn list_archive(archive: &Path, cancel: Option<&AtomicBool>) -> io::Result<(Vec<ArchiveListItem>, bool)> {
    let list = |option: &str| {
        let args = [OsStr::new("l"), OsStr::new(option), OsStr::new("--"), archive.as_os_str()];
        if let Some(cancel) = cancel {
            let mut command = seven_zip_command()?;
            command.args(args);
            checked_7z_output(run_cancelable_7z(&mut command, cancel, None, |_| {})?)
        } else {
            run_7z_checked(args)
        }
    };
    let output = list("-slt")?;
    let mut items = Vec::new();
    let mut record = HashMap::<String, String>::new();
    let flush = |record: &mut HashMap<String, String>, items: &mut Vec<ArchiveListItem>| {
        let Some(raw_path) = record.remove("Path") else {
            record.clear();
            return;
        };
        if raw_path == archive.display().to_string() || raw_path.trim().is_empty() {
            record.clear();
            return;
        }
        let path = normalize_archive_inner_path(Path::new(&raw_path));
        if path.as_os_str().is_empty() {
            record.clear();
            return;
        }
        let is_dir = archive_entry_is_directory(
            record.get("Folder").map(String::as_str),
            record.get("Attributes").map(String::as_str),
        );
        let safe_local_member = archive_move::is_regular_member(&raw_path, &record);
        let has_relative_name = archive_move::has_relative_name(&raw_path);
        let checksum = ["CRC", "SHA-1"].into_iter().filter_map(|key| record.get(key))
            .find(|value| !value.trim().is_empty()).cloned();
        let size = record
            .get("Size")
            .and_then(|value| value.trim().parse::<u64>().ok());
        let modified_label = record
            .get("Modified")
            .map(|value| value.trim().to_string())
            .filter(|value| !value.is_empty());
        items.push(ArchiveListItem {
            path,
            is_dir,
            size,
            created_label: record
                .get("Created")
                .filter(|s| !s.trim().is_empty())
                .cloned(),
            modified_label,
            checksum,
            safe_local_member,
            has_relative_name,
        });
        record.clear();
    };

    for line in output.lines() {
        let line = line.trim_end();
        if line.is_empty() {
            flush(&mut record, &mut items);
            continue;
        }
        if let Some((key, value)) = line.split_once(" = ") {
            record.insert(key.to_string(), value.to_string());
        }
    }
    flush(&mut record, &mut items);
    if items.is_empty() && let Some(size) = unnamed_archive_size(&output) {
        // The technical listing can omit the member name of a single compressed stream.
        // The ordinary listing shows the name 7-Zip uses when it extracts that stream.
        let listing = list("-ba")?;
        let path = unnamed_archive_path(&listing)
            .ok_or_else(|| io::Error::other("7-Zip nie podał nazwy wypakowywanego pliku"))?;
        items.push(ArchiveListItem {
            path,
            is_dir: false,
            size,
            modified_label: None,
            checksum: None,
            safe_local_member: true,
            has_relative_name: true,
            created_label: None,
        });
    }
    Ok((items, archive_listing::is_single_file(&output)))
}

fn archive_entry_is_directory(folder: Option<&str>, attributes: Option<&str>) -> bool {
    match folder.map(str::trim) {
        Some("+") => true,
        Some("-") => false,
        // The 7z format can report only the Windows attributes, without Folder.
        _ => attributes
            .and_then(|value| value.split_ascii_whitespace().next())
            .is_some_and(|flags| flags.contains('D')),
    }
}

fn unnamed_archive_size(technical_listing: &str) -> Option<Option<u64>> {
    let (header, entry) = technical_listing.split_once("\n----------")?;
    if !header
        .lines()
        .any(|line| matches!(line.trim_end(), "Type = gzip" | "Type = bzip2" | "Type = xz"))
    {
        return None;
    }
    entry.lines().find_map(|line| {
        line.strip_prefix("Size =")
            .map(|size| size.trim().parse::<u64>().ok())
    })
}

fn unnamed_archive_path(listing: &str) -> Option<PathBuf> {
    // The ordinary 7-Zip listing starts Name after the 53 ASCII bytes of date,
    // attributes, unpacked length, packed length and separator spaces.
    const NAME_COLUMN: usize = 53;
    let mut lines = listing.lines().filter(|line| !line.trim().is_empty());
    let line = lines.next()?;
    if lines.next().is_some() || !line.get(..NAME_COLUMN)?.is_ascii() {
        return None;
    }
    let name = line.get(NAME_COLUMN..)?;
    let path = Path::new(name);
    (path.file_name() == Some(path.as_os_str()) && file_apps::validate_filename(name).is_ok())
        .then(|| path.to_path_buf())
}

fn read_archive_entries(
    archive: &ArchiveLocation,
    listing: &archive_listing::Cache,
    cancel: &AtomicBool,
) -> io::Result<Vec<PanelEntry>> {
    let inside = normalize_archive_inner_path(&archive.inside_path);
    let prefix = archive_inner_to_7z_arg(&inside);
    let prefix = prefix.trim_matches('/').to_string();
    let wanted_prefix = format!("{prefix}/");
    let mut direct = HashMap::<String, ArchiveListItem>::new();

    for item in listing.read(&archive.archive_path, cancel)?.iter() {
        let item_text = archive_inner_to_7z_arg(&item.path);
        let item_text = item_text.trim_matches('/').to_string();
        if !prefix.is_empty() {
            if item_text == prefix {
                continue;
            }
            if !item_text.starts_with(&wanted_prefix) {
                continue;
            }
        }
        let rest = if prefix.is_empty() {
            item_text.as_str()
        } else {
            item_text[prefix.len() + 1..].trim_start_matches('/')
        };
        if rest.is_empty() {
            continue;
        }
        if let Some((first, _)) = rest.split_once('/') {
            let child_path = if prefix.is_empty() {
                PathBuf::from(first)
            } else {
                PathBuf::from(format!("{prefix}/{first}"))
            };
            direct
                .entry(archive_inner_to_7z_arg(&child_path))
                .or_insert(ArchiveListItem {
                    path: child_path,
                    is_dir: true,
                    size: None,
                    created_label: None,
                    modified_label: None,
                    checksum: None,
                    safe_local_member: true,
                    has_relative_name: true,
                });
        } else {
            direct.insert(
                item_text.clone(),
                ArchiveListItem {
                    path: PathBuf::from(item_text),
                    ..item.clone()
                },
            );
        }
    }

    let mut entries = Vec::with_capacity(direct.len());
    for item in direct.into_values() {
        let name = archive_entry_name(&item.path);
        let entry = PanelEntry {
            name: name.clone(),
            path: Some(item.path),
            link_target: None,
            network_resource: None,
            partition_row: None,
            partition_target: None,
            kind: if item.is_dir {
                EntryKind::Directory
            } else {
                EntryKind::File
            },
            size_bytes: if !item.is_dir { item.size } else { None },
            type_label: if item.is_dir {
                Some("katalog".to_string())
            } else {
                Some(infer_file_type(&name))
            },
            created_label: item.created_label.map(EntryDate::Archive),
            modified_label: item.modified_label.map(EntryDate::Archive),
        };
        entries.push(entry);
    }
    Ok(entries)
}

fn archive_item_matches_selection(item_path: &Path, selected_items: &[PathBuf]) -> bool {
    if selected_items.is_empty() {
        return true;
    }
    let item_text = archive_inner_to_7z_arg(item_path)
        .trim_matches('/')
        .to_string();
    selected_items.iter().any(|selected| {
        let selected_text = archive_inner_to_7z_arg(selected)
            .trim_matches('/')
            .to_string();
        item_text == selected_text || item_text.starts_with(&format!("{selected_text}/"))
    })
}

fn archive_extract_counts(listing: &[ArchiveListItem], selected_items: &[PathBuf]) -> ItemCounts {
    let mut counts = ItemCounts::default();
    for item in listing {
        if !archive_item_matches_selection(&item.path, selected_items) {
            continue;
        }
        if item.is_dir {
            counts.directories += 1;
        } else {
            counts.files += 1;
            counts.bytes = counts.bytes.saturating_add(item.size.unwrap_or(0));
        }
    }
    counts
}

fn download_remote_application_payload(
    remote: &RemoteLocation,
    client: Option<RemoteClient>,
    path: &Path,
    staged: &Path,
    destination: &Path,
    canceled: &AtomicBool,
    progress: &mut ProgressReporter,
) -> io::Result<()> {
    check_summary_canceled(canceled)?;
    if remote.uses_sftp_sudo() {
        let (kind, size) = stat_sftp_path_via_sudo(remote, path)?;
        if kind != SudoItemKind::File {
            return Err(io::Error::other("Wskazana pozycja na serwerze nie jest plikiem"));
        }
        let temporary = download_sftp_file_via_sudo_to_temp(remote, path, progress)?;
        let result = (|| {
            if fs::metadata(&temporary)?.len() != size {
                return Err(io::Error::other("Rozmiar pobranego pliku różni się od rozmiaru na serwerze"));
            }
            transfer_io::copy_staged_file(&temporary, staged, canceled)
        })();
        let _ = fs::remove_file(temporary);
        return result;
    }
    let mut client = match client {
        Some(client) => client,
        None => connect_remote_client(&remote.resource)?,
    };
    let result = (|| {
        let entry = client.stat(path)?;
        if entry.is_dir() {
            return Err(io::Error::other("Wskazana pozycja na serwerze nie jest plikiem"));
        }
        let expected = entry.metadata().size;
        progress.total = ItemCounts {
            files: 1,
            directories: 0,
            bytes: expected,
        };
        progress.update("Pobieranie pliku z zasobu.", Some(path), Some(destination));
        let output = fs::OpenOptions::new().write(true).create_new(true).open(staged)?;
        let bytes = client.download_to(path, Box::new(progress.meter(output)))?;
        if expected != 0 && expected != bytes {
            return Err(io::Error::other("Rozmiar pobranego pliku różni się od rozmiaru na serwerze"));
        }
        progress.add_counts(
            ItemCounts { files: 1, directories: 0, bytes },
            "Plik pobrany.", Some(path), Some(destination),
        );
        Ok(())
    })();
    client.disconnect();
    result
}

fn download_remote_file_to_temp_for_preview(
    remote: &RemoteLocation,
    path: &Path,
    cancel_flag: Arc<AtomicBool>,
) -> io::Result<PathBuf> {
    if remote.uses_sftp_sudo() {
        return download_sftp_file_via_sudo_to_temp_for_preview(remote, path, cancel_flag);
    }
    if cancel_flag.load(Ordering::Relaxed) {
        return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
    }
    let mut client = connect_remote_client(&remote.resource)?;
    let file_name = path
        .file_name()
        .map(|item| item.to_string_lossy().to_string())
        .filter(|name| !name.is_empty())
        .unwrap_or_else(|| "remote-media.bin".to_string());
    let local_path = unique_temp_file_path(
        "AmigaFmPreview",
        &format!("{}_{}", remote.resource.effective_display_name(), file_name),
    )?;
    let writer = CancelableFileWriter::new(fs::File::create(&local_path)?, cancel_flag.clone());
    let result = client.download_to(path, Box::new(writer));
    client.disconnect();
    match result {
        _ if cancel_flag.load(Ordering::Relaxed) => {
            let _ = fs::remove_file(&local_path);
            Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"))
        }
        Ok(_) => Ok(local_path),
        Err(error) => {
            let _ = fs::remove_file(&local_path);
            Err(error)
        }
    }
}

fn download_sftp_file_via_sudo_to_temp_for_preview(
    remote: &RemoteLocation,
    path: &Path,
    cancel_flag: Arc<AtomicBool>,
) -> io::Result<PathBuf> {
    if cancel_flag.load(Ordering::Relaxed) {
        return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
    }
    let file_name = path
        .file_name()
        .map(|item| item.to_string_lossy().to_string())
        .filter(|name| !name.is_empty())
        .unwrap_or_else(|| "remote-media.bin".to_string());
    let local_path = unique_temp_file_path(
        "AmigaFmPreview",
        &format!("{}_{}", remote.resource.effective_display_name(), file_name),
    )?;

    let remote_temp = exec_remote_command(&remote.resource, "mktemp")
        .map(|(_, output)| output.trim().to_string())
        .and_then(|output| {
            if output.is_empty() {
                Err(io::Error::other(
                    "nie udało się przygotować pliku tymczasowego na serwerze",
                ))
            } else {
                Ok(PathBuf::from(output))
            }
        })?;

    let source = shell_quote_posix(&remote_shell_path(path));
    let temp = shell_quote_posix(&remote_shell_path(&remote_temp));
    exec_long_sftp_sudo_command(
        &remote.resource,
        &format!("cp -- {source} {temp} && chmod 0644 {temp}"),
    )?;

    if cancel_flag.load(Ordering::Relaxed) {
        let _ = exec_remote_command(
            &remote.resource,
            &format!(
                "rm -f -- {}",
                shell_quote_posix(&remote_shell_path(&remote_temp))
            ),
        );
        return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
    }

    let mut client = connect_remote_client(&remote.resource)?;
    let writer = CancelableFileWriter::new(fs::File::create(&local_path)?, cancel_flag.clone());
    let result = client.download_to(&remote_temp, Box::new(writer));
    let _ = client.remove_file(&remote_temp);
    client.disconnect();
    match result {
        _ if cancel_flag.load(Ordering::Relaxed) => {
            let _ = fs::remove_file(&local_path);
            Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"))
        }
        Ok(_) => Ok(local_path),
        Err(error) => {
            let _ = fs::remove_file(&local_path);
            Err(error)
        }
    }
}

const SUDO_NAME_TAKEN: &str = "amigafm-name-taken";

// A failed sudo command asks for another password, so a taken name is reported as output.
fn sudo_create_dir_command(path: &Path) -> String {
    let path = shell_quote_posix(&remote_shell_path(path));
    format!("if [ -e {path} ] || [ -L {path} ]; then echo {SUDO_NAME_TAKEN}; else mkdir -- {path}; fi")
}

fn remote_create_dir(remote: &RemoteLocation, path: &Path, cancel: &AtomicBool) -> io::Result<()> {
    if remote.uses_sftp_sudo() {
        let output = exec_sftp_sudo_command(&remote.resource, &sudo_create_dir_command(path))?;
        return if output.trim_end().ends_with(SUDO_NAME_TAKEN) {
            Err(io::Error::new(io::ErrorKind::AlreadyExists, NAME_TAKEN))
        } else {
            Ok(())
        };
    }
    let mut client = connect_remote_client_unless_canceled(&remote.resource, cancel)?;
    let result = client.create_dir(path);
    client.disconnect();
    result
}

fn remote_rename(remote: &RemoteLocation, src: &Path, dest: &Path, cancel: &AtomicBool) -> io::Result<()> {
    if remote.uses_sftp_sudo() {
        return sftp_sudo_transfer::rename(remote, src, dest);
    }
    let mut client = connect_remote_client_unless_canceled(&remote.resource, cancel)?;
    let result = client.rename(src, dest);
    client.disconnect();
    result
}

fn delete_target_via_sftp_sudo(
    remote: &RemoteLocation,
    path: &Path,
    deleted: &mut PermanentDeletion,
) -> io::Result<()> {
    let result = exec_long_sftp_sudo_command(
        &remote.resource,
        &format!("rm -rf -- {}", shell_quote_posix(&remote_shell_path(path))),
    );
    if result.is_err() {
        deleted.uncertain = true;
    } else {
        deleted.changed = true;
    }
    result.map(|_| ())
}

fn remote_delete_targets_with_sftp_fallback(
    remote: &RemoteLocation,
    fallback: Option<&RemoteLocation>,
    targets: &[(PathBuf, Option<EntryKind>)],
    deleted: &mut PermanentDeletion,
    cancel: &AtomicBool,
) -> io::Result<()> {
    if remote.uses_sftp_sudo() {
        for (target, _) in targets {
            if !deleted.removed.contains(target) {
                ensure_not_canceled(cancel)?;
                delete_target_via_sftp_sudo(remote, target, deleted)?;
                deleted.removed.insert(target.clone());
            }
        }
        return Ok(());
    }
    let mut client = connect_remote_client_unless_canceled(&remote.resource, cancel)?;
    let result = (|| {
        for (target, kind) in targets {
            if deleted.removed.contains(target) {
                continue;
            }
            ensure_not_canceled(cancel)?;
            let result = match kind {
                Some(EntryKind::Directory) => delete_remote_path_recursive_with_client(&mut client, target, deleted, cancel),
                Some(EntryKind::File) => track_remote_removal(client.remove_file(target), deleted),
                _ => continue,
            };
            if let Err(error) = result {
                if is_sftp_retry_error(&error) && let Some(fallback) = fallback {
                    ensure_not_canceled(cancel)?;
                    delete_target_via_sftp_sudo(fallback, target, deleted)?;
                } else {
                    return Err(error);
                }
            }
            deleted.removed.insert(target.clone());
        }
        Ok(())
    })();
    client.disconnect();
    result
}

fn build_discovery_progress_lines(
    status: &str,
    current_host: Option<&str>,
    processed_hosts: usize,
    total_hosts: usize,
    found_services: usize,
    cache_hits: usize,
    elapsed: Duration,
) -> Vec<String> {
    let safe_total = if total_hosts == 0 {
        processed_hosts.max(1)
    } else {
        total_hosts
    };
    let percent = ((processed_hosts as f64 / safe_total as f64) * 100.0).clamp(0.0, 100.0);
    let mut lines = vec![
        "Operacja: wyszukiwanie serwerów".to_string(),
        status.to_string(),
        format!("Postęp: {percent:.0}%"),
        format!("Hosty: {} z {}", processed_hosts, safe_total),
        format!("Trafienia z cache: {}", cache_hits),
        format!("Znalezione usługi: {}", found_services),
        format!("Czas trwania: {}", format_duration(elapsed)),
    ];
    if let Some(host) = current_host {
        lines.insert(2, format!("Aktualny host: {host}"));
    }
    lines
}

fn discover_local_servers_with_progress<F>(
    cancel_flag: Arc<AtomicBool>,
    cache: DiscoveryCache,
    on_update: &mut F,
) -> io::Result<DiscoveryScanResult>
where
    F: FnMut(Vec<String>),
{
    let started_at = Instant::now();
    let mut discovered = Vec::new();
    let mut seen = HashSet::new();
    let mut candidates = Vec::new();
    let mut candidate_seen = HashSet::new();
    let mut probed_hosts = Vec::new();
    let mut cache_hits = 0usize;
    let mut processed_hosts = 0usize;

    for host in local_discovery_hosts() {
        push_host_candidate(&mut candidates, &mut candidate_seen, &host);
    }

    on_update(build_discovery_progress_lines(
        "Pobieranie listy hostów z Windows API.",
        None,
        0,
        0,
        0,
        0,
        started_at.elapsed(),
    ));
    for server in discover_windows_network_servers()? {
        push_host_candidate(&mut candidates, &mut candidate_seen, &server.host);
        push_discovered_server(&mut discovered, &mut seen, server);
    }

    for server in parse_net_view_servers()? {
        push_host_candidate(&mut candidates, &mut candidate_seen, &server.host);
        push_discovered_server(&mut discovered, &mut seen, server);
    }
    for host in parse_arp_candidates()? {
        push_host_candidate(&mut candidates, &mut candidate_seen, &host);
    }

    let direct_total_hosts = candidates.len();
    on_update(build_discovery_progress_lines(
        "Przygotowano listę aktywnych hostów do szybkiego skanowania.",
        None,
        processed_hosts,
        direct_total_hosts,
        discovered.len(),
        cache_hits,
        started_at.elapsed(),
    ));

    let mut hosts_to_probe = Vec::new();
    for host in candidates {
        if let Some(cached) = cache.lookup_fresh(&host) {
            processed_hosts += 1;
            cache_hits += 1;
            for service in cached.services.iter().cloned() {
                push_discovered_server(&mut discovered, &mut seen, service);
            }
            on_update(build_discovery_progress_lines(
                "Wykorzystano wynik z cache.",
                Some(&host),
                processed_hosts,
                direct_total_hosts,
                discovered.len(),
                cache_hits,
                started_at.elapsed(),
            ));
        } else {
            hosts_to_probe.push(host);
        }
    }

    for chunk in hosts_to_probe.chunks(DISCOVERY_CONCURRENCY) {
        if cancel_flag.load(Ordering::Relaxed) {
            return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
        }
        let (sender, receiver) = mpsc::channel();
        for host in chunk {
            let sender = sender.clone();
            let host = host.clone();
            thread::spawn(move || {
                let services = probe_host_services(&host);
                let _ = sender.send((host, services));
            });
        }
        drop(sender);

        for _ in 0..chunk.len() {
            if cancel_flag.load(Ordering::Relaxed) {
                return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
            }
            if let Ok((host, services)) = receiver.recv() {
                processed_hosts += 1;
                for service in services.iter().cloned() {
                    push_discovered_server(&mut discovered, &mut seen, service);
                }
                probed_hosts.push((host.clone(), services));
                on_update(build_discovery_progress_lines(
                    "Skanowanie aktywnych hostów.",
                    Some(&host),
                    processed_hosts,
                    direct_total_hosts,
                    discovered.len(),
                    cache_hits,
                    started_at.elapsed(),
                ));
            }
        }
    }

    let should_run_fallback = discovered.len() <= DISCOVERY_MIN_RESULTS_BEFORE_FALLBACK
        || (direct_total_hosts == 0 && cache_hits == 0);
    let total_hosts = if should_run_fallback {
        direct_total_hosts + DISCOVERY_MAX_HOSTS_PER_INTERFACE
    } else {
        direct_total_hosts.max(processed_hosts)
    };

    if should_run_fallback {
        on_update(build_discovery_progress_lines(
            "Szybki skan dał mało wyników, uruchamianie skanu podsieci.",
            None,
            processed_hosts,
            total_hosts,
            discovered.len(),
            cache_hits,
            started_at.elapsed(),
        ));

        for host in parse_nbtstat_candidates()? {
            push_host_candidate(&mut hosts_to_probe, &mut candidate_seen, &host);
        }
        for host in discover_subnet_candidates(DISCOVERY_MAX_HOSTS_PER_INTERFACE) {
            push_host_candidate(&mut hosts_to_probe, &mut candidate_seen, &host);
        }

        let fallback_hosts = hosts_to_probe
            .into_iter()
            .filter(|host| {
                !probed_hosts
                    .iter()
                    .any(|(probed_host, _)| probed_host.eq_ignore_ascii_case(host))
                    && cache.lookup_fresh(host).is_none()
            })
            .collect::<Vec<_>>();

        for chunk in fallback_hosts.chunks(DISCOVERY_CONCURRENCY) {
            if cancel_flag.load(Ordering::Relaxed) {
                return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
            }
            let (sender, receiver) = mpsc::channel();
            for host in chunk {
                let sender = sender.clone();
                let host = host.clone();
                thread::spawn(move || {
                    let services = probe_host_services(&host);
                    let _ = sender.send((host, services));
                });
            }
            drop(sender);

            for _ in 0..chunk.len() {
                if cancel_flag.load(Ordering::Relaxed) {
                    return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
                }
                if let Ok((host, services)) = receiver.recv() {
                    processed_hosts += 1;
                    for service in services.iter().cloned() {
                        push_discovered_server(&mut discovered, &mut seen, service);
                    }
                    probed_hosts.push((host.clone(), services));
                    on_update(build_discovery_progress_lines(
                        "Dogłębne skanowanie podsieci.",
                        Some(&host),
                        processed_hosts,
                        total_hosts,
                        discovered.len(),
                        cache_hits,
                        started_at.elapsed(),
                    ));
                }
            }
        }
    }

    on_update(build_discovery_progress_lines(
        "Przeglądanie usług mDNS w sieci lokalnej.",
        None,
        processed_hosts,
        total_hosts,
        discovered.len(),
        cache_hits,
        started_at.elapsed(),
    ));
    for service in discover_mdns_services(cancel_flag.clone(), on_update)? {
        push_discovered_server(&mut discovered, &mut seen, service);
    }

    discovered.sort_by(|left, right| {
        left.host
            .to_lowercase()
            .cmp(&right.host.to_lowercase())
            .then_with(|| left.protocol.label().cmp(right.protocol.label()))
            .then_with(|| {
                left.default_directory
                    .to_lowercase()
                    .cmp(&right.default_directory.to_lowercase())
            })
    });
    Ok(DiscoveryScanResult {
        servers: discovered,
        probed_hosts,
        cache_hits,
        processed_hosts,
        total_hosts,
        elapsed: started_at.elapsed(),
    })
}

fn push_discovered_server(
    discovered: &mut Vec<DiscoveredServer>,
    seen: &mut HashSet<String>,
    server: DiscoveredServer,
) {
    let key = format!(
        "{}:{}:{}",
        server.protocol.label(),
        server.host.to_lowercase(),
        server.default_directory.to_lowercase()
    );
    if seen.insert(key.clone()) {
        discovered.push(server);
    } else if let Some(existing) = discovered.iter_mut().find(|existing| {
        format!(
            "{}:{}:{}",
            existing.protocol.label(),
            existing.host.to_lowercase(),
            existing.default_directory.to_lowercase()
        ) == key
    }) {
        if existing.resolved_name.is_none() {
            existing.resolved_name = server.resolved_name;
        }
        if existing.detail.is_none() {
            existing.detail = server.detail;
        } else if let (Some(existing_detail), Some(new_detail)) =
            (&mut existing.detail, server.detail)
        {
            if !existing_detail.contains(&new_detail) {
                existing_detail.push_str(", ");
                existing_detail.push_str(&new_detail);
            }
        }
    }
}

const MDNS_BROWSE_SPECS: &[MdnsBrowseSpec] = &[
    MdnsBrowseSpec {
        service_type: "_sftp-ssh._tcp.local.",
        protocol: NetworkProtocol::Sftp,
        detail: "wykryto przez mDNS",
    },
    MdnsBrowseSpec {
        service_type: "_ftp._tcp.local.",
        protocol: NetworkProtocol::Ftp,
        detail: "wykryto przez mDNS",
    },
    MdnsBrowseSpec {
        service_type: "_ftps._tcp.local.",
        protocol: NetworkProtocol::Ftps,
        detail: "wykryto przez mDNS",
    },
    MdnsBrowseSpec {
        service_type: "_ftp-ssl._tcp.local.",
        protocol: NetworkProtocol::Ftps,
        detail: "wykryto przez mDNS",
    },
    MdnsBrowseSpec {
        service_type: "_nfs._tcp.local.",
        protocol: NetworkProtocol::Nfs,
        detail: "wykryto przez mDNS",
    },
    MdnsBrowseSpec {
        service_type: "_smb._tcp.local.",
        protocol: NetworkProtocol::Smb,
        detail: "wykryto przez mDNS",
    },
    MdnsBrowseSpec {
        service_type: "_webdav._tcp.local.",
        protocol: NetworkProtocol::WebDav,
        detail: "wykryto przez mDNS",
    },
    MdnsBrowseSpec {
        service_type: "_webdavs._tcp.local.",
        protocol: NetworkProtocol::WebDav,
        detail: "wykryto przez mDNS",
    },
];

fn discover_mdns_services<F>(
    cancel_flag: Arc<AtomicBool>,
    on_update: &mut F,
) -> io::Result<Vec<DiscoveredServer>>
where
    F: FnMut(Vec<String>),
{
    let daemon = ServiceDaemon::new().map_err(|error| io::Error::other(error.to_string()))?;
    let mut browsers = Vec::new();
    for spec in MDNS_BROWSE_SPECS {
        if let Ok(receiver) = daemon.browse(spec.service_type) {
            browsers.push((*spec, receiver));
        }
    }
    if browsers.is_empty() {
        let _ = daemon.shutdown();
        return Ok(Vec::new());
    }

    let started_at = Instant::now();
    let mut discovered = Vec::new();
    let mut seen = HashSet::new();
    let mut resolved_services = HashSet::new();

    while started_at.elapsed() < MDNS_DISCOVERY_TIMEOUT {
        if cancel_flag.load(Ordering::Relaxed) {
            let _ = daemon.shutdown();
            return Err(io::Error::new(io::ErrorKind::Interrupted, "anulowano"));
        }

        let mut current_service = None::<String>;
        for (spec, receiver) in &browsers {
            while let Ok(event) = receiver.try_recv() {
                if let ServiceEvent::ServiceResolved(resolved) = event {
                    let instance_key = resolved.get_fullname().to_string();
                    if !resolved_services.insert(instance_key.clone()) {
                        continue;
                    }
                    current_service = Some(instance_key);
                    let name = normalized_mdns_hostname(resolved.get_hostname());
                    let secure = spec.service_type.starts_with("_webdavs.");
                    let mut hosts = resolved.get_addresses_v4().iter().map(ToString::to_string).collect::<Vec<_>>();
                    // A certificate names the server, not its IP address.
                    if let Some(name) = name.clone().filter(|_| secure || hosts.is_empty()) {
                        hosts = vec![name];
                    }
                    for host in hosts {
                        push_discovered_server(
                            &mut discovered,
                            &mut seen,
                            DiscoveredServer {
                                host: discovered_address(spec.protocol, &host, resolved.get_port(), secure),
                                resolved_name: name.clone(),
                                protocol: spec.protocol,
                                default_directory: mdns_default_directory(spec.protocol, &resolved),
                                detail: Some(format!(
                                    "{}, port {}",
                                    spec.detail,
                                    resolved.get_port()
                                )),
                            },
                        );
                    }
                }
            }
        }

        if !discovered.is_empty() || current_service.is_some() {
            on_update(build_discovery_progress_lines(
                "Przeglądanie usług mDNS w sieci lokalnej.",
                current_service.as_deref(),
                discovered.len(),
                discovered.len(),
                discovered.len(),
                0,
                started_at.elapsed(),
            ));
        }

        thread::sleep(Duration::from_millis(150));
    }

    let _ = daemon.shutdown();
    Ok(discovered)
}

/// Names the port only when a connection would not use it by default.
fn discovered_address(protocol: NetworkProtocol, host: &str, port: u16, secure: bool) -> String {
    let default_port = match protocol {
        NetworkProtocol::Sftp => 22,
        NetworkProtocol::Ftp | NetworkProtocol::Ftps => FTP_CONTROL_PORT,
        NetworkProtocol::WebDav => if secure { 443 } else { 80 },
        // Windows shares and NFS do not take the service port from the address.
        _ => return host.to_owned(),
    };
    let scheme = if secure { "https://" } else { "" };
    // Port 990 encrypts from the first byte. Our FTPS starts with AUTH TLS on the usual port.
    if port == default_port || protocol == NetworkProtocol::Ftps && port == 990 {
        format!("{scheme}{host}")
    } else {
        format!("{scheme}{host}:{port}")
    }
}

fn mdns_default_directory(
    protocol: NetworkProtocol,
    resolved: &mdns_sd::ResolvedService,
) -> String {
    let path = resolved
        .get_property_val_str("path")
        .unwrap_or_default()
        .trim()
        .to_string();
    if path.is_empty() {
        String::new()
    } else if protocol == NetworkProtocol::Smb {
        path.trim_matches('/').replace('\\', "/")
    } else {
        path
    }
}

fn normalized_mdns_hostname(hostname: &str) -> Option<String> {
    let normalized = hostname.trim().trim_end_matches('.').to_string();
    if normalized.is_empty() {
        None
    } else {
        Some(normalized)
    }
}

fn push_host_candidate(candidates: &mut Vec<String>, seen: &mut HashSet<String>, host: &str) {
    let host = host.trim();
    if host.is_empty() {
        return;
    }
    let key = host.to_ascii_lowercase();
    if seen.insert(key) {
        candidates.push(host.to_string());
    }
}

fn discover_windows_network_servers() -> io::Result<Vec<DiscoveredServer>> {
    let mut servers = Vec::new();
    let mut buffer: *mut u8 = null_mut();
    let mut entries_read = 0u32;
    let mut total_entries = 0u32;
    let mut resume_handle = 0u32;
    loop {
        let status = unsafe {
            NetServerEnum(
                null(),
                101,
                &mut buffer,
                MAX_PREFERRED_LENGTH,
                &mut entries_read,
                &mut total_entries,
                SV_TYPE_WORKSTATION | SV_TYPE_SERVER | SV_TYPE_SERVER_NT | SV_TYPE_SERVER_UNIX,
                null(),
                &mut resume_handle,
            )
        };
        if !buffer.is_null() && entries_read > 0 {
            let entries = unsafe {
                std::slice::from_raw_parts(buffer as *const SERVER_INFO_101, entries_read as usize)
            };
            for entry in entries {
                let host = widestr_ptr_to_string(entry.sv101_name);
                if host.is_empty() {
                    continue;
                }
                let detail = if (entry.sv101_type & SV_TYPE_SERVER_UNIX) != 0 {
                    "wykryto przez NetServerEnum, serwer UNIX"
                } else if (entry.sv101_type & SV_TYPE_SERVER_NT) != 0 {
                    "wykryto przez NetServerEnum, serwer Windows"
                } else if (entry.sv101_type & SV_TYPE_SERVER) != 0 {
                    "wykryto przez NetServerEnum, serwer"
                } else {
                    "wykryto przez NetServerEnum, stacja robocza"
                };
                servers.push(DiscoveredServer {
                    host,
                    resolved_name: None,
                    protocol: NetworkProtocol::Smb,
                    default_directory: String::new(),
                    detail: Some(detail.to_string()),
                });
            }
            unsafe {
                NetApiBufferFree(buffer as _);
            }
            buffer = null_mut();
        }

        if status == 0 {
            break;
        }
        if status != 234 {
            if !buffer.is_null() {
                unsafe {
                    NetApiBufferFree(buffer as _);
                }
            }
            break;
        }
    }
    Ok(servers)
}

fn local_discovery_hosts() -> Vec<String> {
    let mut hosts = Vec::new();
    let mut seen = HashSet::new();
    if let Ok(name) = std::env::var("COMPUTERNAME") {
        push_host_candidate(&mut hosts, &mut seen, &name);
    }
    for interface in get_interfaces() {
        if !is_discovery_interface_candidate(&interface) {
            continue;
        }
        for network in interface.ipv4 {
            let address = network.addr();
            if is_private_ipv4_addr(address) {
                push_host_candidate(&mut hosts, &mut seen, &address.to_string());
            }
        }
    }
    hosts
}

fn enumerate_remote_smb_shares(host: &str) -> io::Result<Vec<String>> {
    let target = format!("\\\\{host}");
    let output =
        run_command_with_timeout("cmd", &["/C", "net view", &target], SMB_SHARE_ENUM_TIMEOUT)?;
    Ok(output
        .as_ref()
        .map(|output| parse_share_listing_lines(&String::from_utf8_lossy(&output.stdout)))
        .unwrap_or_default())
}

fn parse_share_listing_lines(text: &str) -> Vec<String> {
    let mut shares = Vec::new();
    let mut seen = HashSet::new();
    let mut in_table = false;
    for line in text.lines() {
        let trimmed = line.trim();
        if trimmed.is_empty() {
            continue;
        }
        if trimmed.chars().all(|ch| ch == '-' || ch == '=') {
            in_table = true;
            continue;
        }
        if !in_table {
            continue;
        }
        let lowered = trimmed.to_ascii_lowercase();
        if lowered.starts_with("the command completed")
            || lowered.starts_with("polecenie zosta")
            || lowered.starts_with("wystąpił błąd systemu")
        {
            break;
        }
        let Some(name) = trimmed.split_whitespace().next() else {
            continue;
        };
        if name.ends_with('$')
            || matches!(
                name.to_ascii_uppercase().as_str(),
                "IPC$" | "ADMIN$" | "PRINT$"
            )
        {
            continue;
        }
        if seen.insert(name.to_ascii_lowercase()) {
            shares.push(name.to_string());
        }
    }
    shares
}

fn run_command_with_timeout(
    program: &str,
    args: &[&str],
    timeout: Duration,
) -> io::Result<Option<Output>> {
    let mut child = Command::new(program)
        .args(args)
        .creation_flags(CREATE_NO_WINDOW_FLAG)
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()?;
    let started_at = Instant::now();
    loop {
        if child.try_wait()?.is_some() {
            return child.wait_with_output().map(Some);
        }
        if started_at.elapsed() >= timeout {
            let _ = child.kill();
            let _ = child.wait();
            return Ok(None);
        }
        thread::sleep(Duration::from_millis(50));
    }
}

fn parse_net_view_servers() -> io::Result<Vec<DiscoveredServer>> {
    let output = Command::new("cmd")
        .args(["/C", "net view"])
        .creation_flags(CREATE_NO_WINDOW_FLAG)
        .output()?;
    let text = String::from_utf8_lossy(&output.stdout);
    let mut servers = Vec::new();
    for line in text.lines() {
        let trimmed = line.trim();
        if let Some(server) = trimmed.strip_prefix("\\\\") {
            let host = server
                .split_whitespace()
                .next()
                .unwrap_or_default()
                .trim()
                .to_string();
            if !host.is_empty() {
                servers.push(DiscoveredServer {
                    host,
                    resolved_name: None,
                    protocol: NetworkProtocol::Smb,
                    default_directory: String::new(),
                    detail: Some("wykryto przez net view".to_string()),
                });
            }
        }
    }
    Ok(servers)
}

fn parse_arp_candidates() -> io::Result<Vec<String>> {
    let output = Command::new("arp")
        .arg("-a")
        .creation_flags(CREATE_NO_WINDOW_FLAG)
        .output()?;
    let text = String::from_utf8_lossy(&output.stdout);
    let ipv4 = Regex::new(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")
        .map_err(|error| io::Error::other(error.to_string()))?;
    let mut hosts = Vec::new();
    let mut seen = HashSet::new();
    for capture in ipv4.find_iter(&text) {
        let candidate = capture.as_str().to_string();
        if is_private_ipv4(&candidate) && seen.insert(candidate.clone()) {
            hosts.push(candidate);
        }
    }
    hosts.sort_by_key(|host| ipv4_sort_key(host));
    Ok(hosts)
}

fn parse_nbtstat_candidates() -> io::Result<Vec<String>> {
    let mut hosts = Vec::new();
    let mut seen = HashSet::new();
    for host in parse_arp_candidates()? {
        let output = match Command::new("nbtstat")
            .args(["-A", &host])
            .creation_flags(CREATE_NO_WINDOW_FLAG)
            .output()
        {
            Ok(output) => output,
            Err(_) => continue,
        };
        let text = String::from_utf8_lossy(&output.stdout);
        if text.contains("<20>") || text.contains("UNIQUE") || text.contains("GROUP") {
            if seen.insert(host.clone()) {
                hosts.push(host);
            }
        }
    }
    Ok(hosts)
}

fn discover_subnet_candidates(max_hosts: usize) -> Vec<String> {
    let mut networks = Vec::new();
    for interface in get_interfaces() {
        if !is_discovery_interface_candidate(&interface) {
            continue;
        }
        let priority = discovery_interface_priority(&interface);
        for network in interface.ipv4 {
            let address = network.addr();
            if !is_private_ipv4_addr(address) {
                continue;
            }
            let scan_prefix = network.prefix_len().clamp(24, 30);
            let mask = ipv4_prefix_mask(scan_prefix);
            let address_u32 = u32::from(address);
            let network_u32 = address_u32 & mask;
            let broadcast_u32 = network_u32 | !mask;
            if broadcast_u32 <= network_u32 + 1 {
                continue;
            }
            let mut subnet_hosts = Vec::new();
            for candidate_u32 in (network_u32 + 1)..broadcast_u32 {
                if candidate_u32 == address_u32 {
                    continue;
                }
                let candidate = Ipv4Addr::from(candidate_u32);
                subnet_hosts.push(candidate.to_string());
                if subnet_hosts.len() >= max_hosts {
                    break;
                }
            }
            networks.push((priority, address, subnet_hosts));
        }
    }
    networks.sort_by(|left, right| left.0.cmp(&right.0).then_with(|| left.1.cmp(&right.1)));

    let mut hosts = Vec::new();
    let mut seen = HashSet::new();
    for (_, _, subnet_hosts) in networks {
        for host in subnet_hosts {
            if seen.insert(host.clone()) {
                hosts.push(host);
            }
        }
    }
    hosts
}

fn is_discovery_interface_candidate(interface: &netdev::Interface) -> bool {
    if interface.ipv4.is_empty() {
        return false;
    }
    !matches!(
        interface.oper_state,
        OperState::Down | OperState::LowerLayerDown | OperState::NotPresent
    )
}

fn discovery_interface_priority(interface: &netdev::Interface) -> u8 {
    let mut label = interface.name.to_ascii_lowercase();
    if let Some(friendly) = &interface.friendly_name {
        label.push(' ');
        label.push_str(&friendly.to_ascii_lowercase());
    }
    if let Some(description) = &interface.description {
        label.push(' ');
        label.push_str(&description.to_ascii_lowercase());
    }

    if contains_any(
        &label,
        &[
            "virtual",
            "vmware",
            "hyper-v",
            "loopback",
            "tunnel",
            "teredo",
            "isatap",
            "npcap",
            "bluetooth",
            "docker",
            "wsl",
            "vethernet",
        ],
    ) {
        3
    } else if contains_any(&label, &["ethernet", "wi-fi", "wifi", "wlan", "lan"]) {
        0
    } else {
        1
    }
}

fn contains_any(text: &str, needles: &[&str]) -> bool {
    needles.iter().any(|needle| text.contains(needle))
}

fn ipv4_sort_key(host: &str) -> u32 {
    host.parse::<Ipv4Addr>().map(u32::from).unwrap_or(u32::MAX)
}

fn ipv4_prefix_mask(prefix_len: u8) -> u32 {
    if prefix_len == 0 {
        0
    } else {
        u32::MAX << (32 - prefix_len)
    }
}

fn is_private_ipv4(candidate: &str) -> bool {
    candidate
        .parse::<Ipv4Addr>()
        .map(is_private_ipv4_addr)
        .unwrap_or(false)
}

fn is_private_ipv4_addr(candidate: Ipv4Addr) -> bool {
    let [a, b, ..] = candidate.octets();
    match a {
        10 => true,
        172 => (16..=31).contains(&b),
        192 => b == 168,
        _ => false,
    }
}

fn probe_host_services(host: &str) -> Vec<DiscoveredServer> {
    let mut services = Vec::new();
    let open_ports = probe_open_ports(host, &[22, FTP_CONTROL_PORT, 445, 139, 80, 8080, 443, 2049, 111]);

    if open_ports.contains(&22) || probe_sftp(host) {
        services.push(DiscoveredServer {
            host: host.to_string(),
            resolved_name: None,
            protocol: NetworkProtocol::Sftp,
            default_directory: String::new(),
            detail: Some("port 22".to_string()),
        });
    }
    if open_ports.contains(&FTP_CONTROL_PORT) || probe_ftp(host, FTP_CONTROL_PORT) {
        services.push(DiscoveredServer {
            host: host.to_string(),
            resolved_name: None,
            protocol: NetworkProtocol::Ftp,
            default_directory: String::new(),
            detail: Some("port 21".to_string()),
        });
    }
    if open_ports.contains(&FTP_CONTROL_PORT) && probe_ftps(host, FTP_CONTROL_PORT) {
        services.push(DiscoveredServer {
            host: host.to_string(),
            resolved_name: None,
            protocol: NetworkProtocol::Ftps,
            default_directory: String::new(),
            detail: Some("port 21, AUTH TLS".to_string()),
        });
    }
    if open_ports.contains(&2049) || open_ports.contains(&111) {
        let nfs_services = probe_nfs_services(host);
        if nfs_services.is_empty() {
            services.push(DiscoveredServer {
                host: host.to_string(),
                resolved_name: None,
                protocol: NetworkProtocol::Nfs,
                default_directory: String::new(),
                detail: Some("port 2049 lub 111".to_string()),
            });
        } else {
            services.extend(nfs_services);
        }
    }
    if open_ports.contains(&445) || open_ports.contains(&139) {
        let mut added_share = false;
        if let Ok(shares) = enumerate_remote_smb_shares(host) {
            for share in shares {
                added_share = true;
                services.push(DiscoveredServer {
                    host: host.to_string(),
                    resolved_name: None,
                    protocol: NetworkProtocol::Smb,
                    default_directory: share.clone(),
                    detail: Some("udział SMB".to_string()),
                });
            }
        }
        services.push(DiscoveredServer {
            host: host.to_string(),
            resolved_name: None,
            protocol: NetworkProtocol::Smb,
            default_directory: String::new(),
            detail: if added_share {
                Some("host SMB z udziałami".to_string())
            } else if open_ports.contains(&445) && open_ports.contains(&139) {
                Some("porty 445 i 139".to_string())
            } else if open_ports.contains(&445) {
                Some("port 445".to_string())
            } else {
                Some("port 139".to_string())
            },
        });
    }
    if let Some(port) = probe_webdav_from_open_ports(host, &open_ports) {
        services.push(DiscoveredServer {
            // The probe does not encrypt, so its answer means plain HTTP even on port 443.
            host: discovered_address(NetworkProtocol::WebDav, host, port, false),
            resolved_name: None,
            protocol: NetworkProtocol::WebDav,
            default_directory: String::new(),
            detail: Some(format!("port {port}")),
        });
    }
    services
}

fn can_connect(host: &str, port: u16) -> bool {
    let address = format!("{host}:{port}");
    let socket = resolve_first_socket_address(&address);
    let Some(socket) = socket else {
        return false;
    };
    port_open_with_retry(&socket, 2)
}

fn port_open_with_retry(socket: &SocketAddr, attempts: usize) -> bool {
    for _ in 0..attempts.max(1) {
        if TcpStream::connect_timeout(socket, DISCOVERY_CONNECT_TIMEOUT).is_ok() {
            return true;
        }
    }
    false
}

fn probe_open_ports(host: &str, ports: &[u16]) -> HashSet<u16> {
    let mut open_ports = HashSet::new();
    for port in ports {
        let address = format!("{host}:{port}");
        let Some(socket) = resolve_first_socket_address(&address) else {
            continue;
        };
        if port_open_with_retry(&socket, 2) {
            open_ports.insert(*port);
        }
    }
    open_ports
}

fn resolve_first_socket_address(target: &str) -> Option<SocketAddr> {
    target.to_socket_addrs().ok()?.next()
}

fn probe_sftp(host: &str) -> bool {
    probe_banner(host, 22, None)
        .map(|banner| banner.starts_with("SSH-"))
        .unwrap_or(false)
}

fn probe_ftp(host: &str, port: u16) -> bool {
    probe_banner(host, port, None)
        .map(|banner| banner.starts_with("220"))
        .unwrap_or(false)
}

const FTP_CONTROL_PORT: u16 = 21;

fn probe_ftps(host: &str, port: u16) -> bool {
    fn check_replies(host: &str, port: u16) -> io::Result<bool> {
        let socket = (host, port)
            .to_socket_addrs()?
            .next()
            .ok_or_else(|| io::Error::other("brak adresu serwera FTP"))?;
        let stream = TcpStream::connect_timeout(&socket, DISCOVERY_CONNECT_TIMEOUT)?;
        stream.set_read_timeout(Some(DISCOVERY_IO_TIMEOUT))?;
        stream.set_write_timeout(Some(DISCOVERY_IO_TIMEOUT))?;
        let mut reader = BufReader::new(stream.take(8192));
        if !ftp_reply_is(&mut reader, b"220")? {
            return Ok(false);
        }
        reader.get_mut().get_mut().write_all(b"AUTH TLS\r\n")?;
        ftp_reply_is(&mut reader, b"234")
    }

    check_replies(host, port).unwrap_or(false)
}

fn ftp_reply_is(reader: &mut impl BufRead, code: &[u8; 3]) -> io::Result<bool> {
    let mut line = Vec::new();
    reader.read_until(b'\n', &mut line)?;
    if !line.starts_with(code) {
        return Ok(false);
    }
    if line.get(3) != Some(&b'-') {
        return Ok(line.get(3) == Some(&b' '));
    }
    loop {
        line.clear();
        if reader.read_until(b'\n', &mut line)? == 0 {
            return Ok(false);
        }
        if line.starts_with(code) && line.get(3) == Some(&b' ') {
            return Ok(true);
        }
    }
}

fn probe_nfs_services(host: &str) -> Vec<DiscoveredServer> {
    let (raw_host, portmapper_port) = parse_host_and_port(host, 111);
    if !can_connect(host, 2049) && !can_connect(host, portmapper_port) {
        return Vec::new();
    }
    let resolved_host = resolve_nfs_host(&raw_host).ok();
    let exports = resolved_host
        .as_deref()
        .and_then(|resolved_host| list_nfs_exports(resolved_host, portmapper_port).ok())
        .unwrap_or_default();
    if !exports.is_empty() {
        return exports
            .into_iter()
            .map(|export| DiscoveredServer {
                host: host.to_string(),
                resolved_name: None,
                protocol: NetworkProtocol::Nfs,
                default_directory: export.clone(),
                detail: None,
            })
            .collect();
    }
    if can_connect(host, 2049) || can_connect(host, portmapper_port) {
        return vec![DiscoveredServer {
            host: host.to_string(),
            resolved_name: None,
            protocol: NetworkProtocol::Nfs,
            default_directory: String::new(),
            detail: Some("nie udało się odczytać eksportów".to_string()),
        }];
    }
    Vec::new()
}

fn probe_webdav_from_open_ports(host: &str, open_ports: &HashSet<u16>) -> Option<u16> {
    [80u16, 8080, 443]
        .into_iter()
        .find(|port| open_ports.contains(port) && probe_webdav_on_port(host, *port))
}

fn probe_webdav_on_port(host: &str, port: u16) -> bool {
    probe_banner(
        host,
        port,
        Some(format!(
            "OPTIONS / HTTP/1.1\r\nHost: {host}\r\nConnection: close\r\n\r\n"
        )),
    )
    .map(|text| {
        let lowered = text.to_ascii_lowercase();
        lowered.contains("\rdav:")
            || lowered.contains("\ndav:")
            || lowered.contains("ms-author-via: dav")
            || lowered.contains("allow:") && lowered.contains("propfind")
    })
    .unwrap_or(false)
}

fn probe_banner(host: &str, port: u16, request: Option<String>) -> Option<String> {
    let address = format!("{host}:{port}");
    let socket = resolve_first_socket_address(&address)?;
    let mut stream = TcpStream::connect_timeout(&socket, DISCOVERY_CONNECT_TIMEOUT).ok()?;
    let _ = stream.set_read_timeout(Some(DISCOVERY_IO_TIMEOUT));
    let _ = stream.set_write_timeout(Some(DISCOVERY_IO_TIMEOUT));
    if let Some(request) = request {
        stream.write_all(request.as_bytes()).ok()?;
    }
    let mut buffer = [0u8; 1024];
    let read = stream.read(&mut buffer).ok()?;
    if read == 0 {
        return None;
    }
    Some(String::from_utf8_lossy(&buffer[..read]).to_string())
}

fn read_filesystem_entries(
    root: &Path,
    show_hidden: bool,
    cancel: &AtomicBool,
) -> io::Result<Vec<PanelEntry>> {
    let mut entries = Vec::new();
    let mut interrupted = None;
    walk_filesystem_entries(root, false, show_hidden, cancel, |path, metadata| {
        entries.push(PanelEntry::with_metadata(path, metadata));
        true
    }, |path, error| if path == root {
        interrupted = Some(error.raw_os_error().map_or_else(|| error.kind().into(), io::Error::from_raw_os_error));
    })?;
    if cancel.load(Ordering::Relaxed) {
        entries.clear();
    } else if let Some(error) = interrupted {
        // Do not show an incomplete folder as if it were whole.
        return Err(error);
    }
    Ok(entries)
}

fn search_name_matches(query: &search_pattern::Pattern, path: &Path) -> bool {
    path.file_name().is_some_and(|name| query.matches(&name.to_string_lossy()))
}

fn file_extension_for_navigation(name: &str) -> Option<String> {
    Path::new(name).extension().filter(|extension| !extension.is_empty())
        .map(|extension| extension.to_string_lossy().to_lowercase())
}

fn walk_filesystem_entries(
    root: &Path,
    recursive: bool,
    show_hidden: bool,
    cancel: &AtomicBool,
    entry: impl FnMut(PathBuf, fs::Metadata) -> bool,
    skipped: impl FnMut(&Path, &io::Error),
) -> io::Result<()> {
    walk_entries_skipping(root, recursive, show_hidden, cancel, 0, entry, skipped)
}

fn walk_entries_skipping(
    root: &Path,
    recursive: bool,
    show_hidden: bool,
    cancel: &AtomicBool,
    exclude_dir_attributes: u32,
    mut entry: impl FnMut(PathBuf, fs::Metadata) -> bool,
    mut skipped: impl FnMut(&Path, &io::Error),
) -> io::Result<()> {
    use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_HIDDEN, FILE_ATTRIBUTE_REPARSE_POINT};
    let mut pending = VecDeque::from([root.to_owned()]);
    while let Some(dir) = pending.pop_front() {
        if cancel.load(Ordering::Relaxed) {
            break;
        }
        let mut listing = match fs::read_dir(&dir) {
            Ok(listing) => listing,
            Err(error) if dir == root => return Err(error),
            Err(error) => {
                skipped(&dir, &error);
                continue;
            }
        };
        loop {
            if cancel.load(Ordering::Relaxed) {
                return Ok(());
            }
            let Some(item) = listing.next() else { break };
            let item = match item {
                Ok(item) => item,
                Err(error) => {
                    // The listing repeats the same error forever, for example after a drive is unplugged.
                    skipped(&dir, &error);
                    break;
                }
            };
            let metadata = match item.metadata() {
                Ok(metadata) => metadata,
                Err(error) => {
                    skipped(&item.path(), &error);
                    continue;
                }
            };
            let attributes = metadata.file_attributes();
            if !show_hidden && attributes & FILE_ATTRIBUTE_HIDDEN != 0 {
                continue;
            }
            let path = item.path();
            if recursive && metadata.is_dir() {
                if attributes & (FILE_ATTRIBUTE_REPARSE_POINT | exclude_dir_attributes) == 0 {
                    pending.push_back(path.clone());
                } else {
                    skipped(&path, &io::Error::new(io::ErrorKind::Unsupported, "powiązany folder"));
                }
            }
            if !entry(path, metadata) {
                return Ok(());
            }
        }
    }
    Ok(())
}

fn summarize_path(path: &Path) -> io::Result<ItemCounts> {
    summarize_path_with_cancel(path, &AtomicBool::new(false))
}

fn summarize_path_with_cancel(path: &Path, canceled: &AtomicBool) -> io::Result<ItemCounts> {
    check_summary_canceled(canceled)?;
    let metadata = fs::symlink_metadata(path)?;
    if metadata.file_type().is_symlink() || metadata.is_file() {
        return Ok(ItemCounts {
            files: 1,
            directories: 0,
            bytes: metadata.len(),
        });
    }
    if metadata.is_dir() {
        check_summary_canceled(canceled)?;
        let mut counts = ItemCounts {
            files: 0,
            directories: 1,
            bytes: 0,
        };
        for child in fs::read_dir(path)? {
            check_summary_canceled(canceled)?;
            let child = child?;
            // Windows supplies size and attributes in the directory listing.
            // Recheck directories and reparse points before deciding to descend.
            let info = child.metadata()?;
            if info.is_file()
                && info.file_attributes() & windows_sys::Win32::Storage::FileSystem::FILE_ATTRIBUTE_REPARSE_POINT == 0
            {
                counts.add(ItemCounts { files: 1, directories: 0, bytes: info.len() });
            } else {
                counts.add(summarize_path_with_cancel(&child.path(), canceled)?);
            }
        }
        check_summary_canceled(canceled)?;
        return Ok(counts);
    }
    Ok(ItemCounts::default())
}

/// Uses the folder listing for ordinary files. Folders and reparse points are read
/// again, because the caller decides on this basis whether to enter them.
fn child_metadata(child: &fs::DirEntry) -> io::Result<fs::Metadata> {
    let listed = child.metadata()?;
    if listed.is_file()
        && listed.file_attributes() & windows_sys::Win32::Storage::FileSystem::FILE_ATTRIBUTE_REPARSE_POINT == 0
    {
        Ok(listed)
    } else {
        fs::symlink_metadata(child.path())
    }
}

fn check_summary_canceled(canceled: &AtomicBool) -> io::Result<()> {
    if canceled.load(Ordering::Relaxed) {
        Err(io::ErrorKind::Interrupted.into())
    } else {
        Ok(())
    }
}

fn counts_description(counts: ItemCounts) -> String {
    match (counts.files, counts.directories) {
        (0, 0) => "brak elementów".to_string(),
        (files, 0) => pluralized_files(files),
        (0, directories) => pluralized_directories(directories),
        (files, directories) => format!(
            "{}, {}",
            pluralized_files(files),
            pluralized_directories(directories)
        ),
    }
}

fn format_bytes(bytes: u64) -> String {
    const UNITS: [&str; 5] = ["B", "KB", "MB", "GB", "TB"];
    let mut value = bytes as f64;
    let mut unit_index = 0usize;
    while value >= 1024.0 && unit_index + 1 < UNITS.len() {
        value /= 1024.0;
        unit_index += 1;
    }
    if unit_index == 0 {
        format!("{bytes} {}", UNITS[unit_index])
    } else {
        format!("{value:.1} {}", UNITS[unit_index])
    }
}

fn speak_mark_change(nvda: &NvdaController, options: ViewOptions, status: &str) {
    if options.speak_mark_changes {
        nvda.speak_non_interrupting(status);
    }
    if options.braille_mark_changes {
        nvda.braille_message(status);
    }
}

fn after_result(result: Option<String>, message: &str) -> String {
    match result {
        Some(result) => format!("{}. {message}", result.trim_end_matches('.')),
        None => message.to_owned(),
    }
}

// Complete transfers are confirmed separately. This tells what a canceled,
// failed or partly skipped one has done.
fn partial_transfer_summary(move_mode: bool, canceled: bool, done: usize, skipped: usize, failed: usize, total: usize) -> Option<String> {
    if done == total {
        return None;
    }
    let mut parts = Vec::new();
    if canceled {
        parts.push("Anulowano".to_owned());
    } else if done > 0 && done + skipped + failed < total {
        parts.push("Przerwano przez błąd".to_owned());
    }
    if done > 0 {
        parts.push(format!("{} {done} z {total}", if move_mode { "Przeniesiono" } else { "Skopiowano" }));
    }
    if skipped > 0 {
        parts.push(format!("Pominięto {}", pluralized_elements(skipped)));
    }
    if failed > 0 {
        parts.push(format!("Z powodu błędu pominięto {}", pluralized_elements(failed)));
    }
    (!parts.is_empty()).then(|| parts.join(". "))
}

fn pluralized_elements(count: usize) -> String {
    if count == 1 {
        "1 element".to_string()
    } else if (2..=4).contains(&(count % 10)) && !(12..=14).contains(&(count % 100)) {
        format!("{count} elementy")
    } else {
        format!("{count} elementów")
    }
}

fn pluralized_files(count: usize) -> String {
    if count == 1 {
        "1 plik".to_string()
    } else if (2..=4).contains(&(count % 10)) && !(12..=14).contains(&(count % 100)) {
        format!("{count} pliki")
    } else {
        format!("{count} plików")
    }
}

fn pluralized_directories(count: usize) -> String {
    if count == 1 {
        "1 katalog".to_string()
    } else if (2..=4).contains(&(count % 10)) && !(12..=14).contains(&(count % 100)) {
        format!("{count} katalogi")
    } else {
        format!("{count} katalogów")
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum ConflictChoice {
    Replace,
    Merge,
    KeepBoth,
    Skip,
    Cancel,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum OperationResult {
    Done,
    Skipped,
    Canceled,
}

unsafe fn copy_item(
    source: &Path,
    destination: &Path,
    displayed_parent: &Path,
    counts: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<(OperationResult, Option<file_undo::UndoStep>)> {
    transfer_io::cloud_move::check_destination(destination)
        .inspect_err(|_| progress.replacement_requires_bin = true)?;
    let parent = file_undo::CopyStep::capture_parent(destination);
    let mode = if parent.is_some() { transfer_io::LocalCopyMode::TrackCopy } else { transfer_io::LocalCopyMode::Ask };
    let (result, publication) = transfer_io::stage_from_source(Some(source), destination, progress, mode, |temporary, progress| {
        copy_local_payload(source, temporary, destination, progress)
    })?;
    let undo = parent.zip(publication).and_then(|(parent, publication)| {
        file_undo::CopyStep::published(publication, displayed_parent, parent, counts)
    });
    Ok((result, undo))
}

unsafe fn copy_local_payload(
    source: &Path,
    temporary: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    copy_local_entry(source, &fs::symlink_metadata(source)?, temporary, destination, progress)
}

unsafe fn copy_local_entry(
    source: &Path,
    metadata: &fs::Metadata,
    temporary: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if metadata.file_type().is_symlink() || metadata.is_file() {
        return copy_file_with_progress(source, temporary, destination, progress);
    }

    if metadata.is_dir() {
        progress.update("Tworzenie katalogu.", Some(source), Some(destination));
        fs::create_dir(temporary)?;
        match transfer_io::copy_directory_streams(source, temporary, Some(&progress.cancel_flag)) {
            Err(error) if is_canceled_io_error(&error) && progress.is_canceled() => return Ok(OperationResult::Canceled),
            result => result?,
        }
        progress.add_counts(
            ItemCounts {
                files: 0,
                directories: 1,
                bytes: 0,
            },
            "Przygotowano kopię katalogu.",
            Some(source),
            Some(destination),
        );
        for child in fs::read_dir(source)? {
            if progress.is_canceled() {
                return Ok(OperationResult::Canceled);
            }
            let child = child?;
            let child_source = child.path();
            let name = child.file_name();
            let child_destination = destination.join(&name);
            let metadata = child_metadata(&child)?;
            match copy_local_entry(&child_source, &metadata, &temporary.join(name), &child_destination, progress)
                .inspect_err(|_| progress.note_failure(&child_source))? {
                OperationResult::Done | OperationResult::Skipped => {}
                OperationResult::Canceled => return Ok(OperationResult::Canceled),
            }
        }
        return Ok(OperationResult::Done);
    }

    Err(io::Error::other("Typ elementu nie obsługuje kopiowania"))
}

unsafe fn move_item(
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
    undo: Option<&mut Option<file_undo::UndoStep>>,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    progress.update("Przenoszenie elementu.", Some(source), Some(destination));
    let origin = undo.as_ref().and_then(|_| file_undo::Origin::capture(source, summary));
    use transfer_io::cloud_move::{self, Route};
    let route = cloud_move::route(&progress.transfer_roots, source, destination)
        .inspect_err(|_| progress.replacement_requires_bin = true)?;
    let renamed = if route != Route::Across && !transfer_io::path_exists(destination)? {
        match cloud_move::rename_vacant(source, destination, &progress.cancel_flag) {
            Ok(()) => true,
            Err(_) if progress.is_canceled() => return Ok(OperationResult::Canceled),
            Err(e) if route == Route::Ordinary &&
                e.raw_os_error() == Some(windows_sys::Win32::Foundation::ERROR_NOT_SAME_DEVICE as i32) => false,
            Err(e) => {
                progress.replacement_requires_bin = route != Route::Ordinary || cloud_move::is_busy(&e);
                return Err(e);
            }
        }
    } else { false };
    if renamed {
        if let Some(entry) = undo {
            *entry = origin.and_then(|origin| origin.renamed(destination)).map(file_undo::UndoStep::Relocate);
        }
        progress.add_counts(summary, "Element przeniesiony.", Some(source), Some(destination));
        return Ok(OperationResult::Done);
    }
    if route != Route::Across {
        match cloud_move::move_if_cloud(source, destination, summary, progress) {
            Ok(Some(done)) => return Ok(done),
            Ok(None) => {}
            Err(e) if progress.is_canceled() && e.kind() == io::ErrorKind::Interrupted =>
                return Ok(OperationResult::Canceled),
            Err(e) => return Err(e),
        }
    }
    if route != Route::Ordinary { progress.replacement_requires_bin = true; }
    progress.update("Sprawdzanie stanu źródła przed przeniesieniem.", Some(source), Some(destination));
    let before = transfer_io::MoveSourceSnapshot::capture(None, source)?;
    let previous_numbered_copies = progress.numbered_copies.len();
    let track_copy = origin.is_some() && before.can_copy_for_undo()
        && !(before.has_streams() && destination.parent().is_some_and(transfer_io::lacks_streams))
        && destination.parent().is_some_and(file_undo::is_local_folder);
    let mode = if track_copy { transfer_io::LocalCopyMode::TrackNew } else { transfer_io::LocalCopyMode::Ask };
    let (copied, publication) = transfer_io::stage_from_source(Some(source), destination, progress, mode, |temporary, progress| {
        if track_copy {
            file_undo::copy_with_metadata(source, temporary, destination, summary, progress)
        } else {
            copy_local_payload(source, temporary, destination, progress)
        }
    })?;
    if copied == OperationResult::Done {
        let saved = progress.copied_destination(destination, previous_numbered_copies);
        if route != Route::Ordinary {
            progress.update("Porównywanie kopii z oryginałem.", Some(source), Some(&saved));
            cloud_move::verify_copy(&before, source, &saved, &progress.cancel_flag)
                .and_then(|_| {
                    if cloud_move::route(&progress.transfer_roots, source, &saved)? == route { Ok(()) }
                    else { Err(io::Error::other("Zmienił się folder chmury.")) }
                })
                .map_err(|error| {
                    progress.partial_move_destination = Some(saved.clone());
                    let reason = if progress.is_canceled() { "Weryfikacja przerwana.".into() }
                        else { cloud_move::reason(&error) };
                    io::Error::other(format!("{reason} Nie usunięto źródła. Sprawdź kopię w folderze docelowym."))
                })?;
        }
        finish_local_move_from_copy(source, &saved, &before, progress)?;
        if let (Some(entry), Some(origin), Some(publication)) = (undo, origin, publication) {
            *entry = origin.moved_publication(publication);
        }
    }
    Ok(copied)
}

fn finish_local_move_from_copy(
    source: &Path,
    saved: &Path,
    before: &transfer_io::MoveSourceSnapshot,
    progress: &mut ProgressReporter,
) -> io::Result<()> {
    progress.update("Sprawdzanie źródła przed usunięciem.", Some(source), Some(saved));
    remove_local_source_after_copy(source, before, &progress.cancel_flag).inspect_err(|_| {
        progress.partial_move_destination = Some(saved.to_path_buf());
    })
}

fn remove_local_source_after_copy(
    source: &Path,
    before: &transfer_io::MoveSourceSnapshot,
    cancel: &AtomicBool,
) -> io::Result<()> {
    transfer_io::remove_local_move_source(
        source, before, cancel, "Źródło zmieniło się podczas przenoszenia",
    ).map_err(|error| {
        let reason = if error.kind() == io::ErrorKind::Interrupted {
            "Przenoszenie anulowano po zapisaniu kopii".to_owned()
        } else {
            error.to_string()
        };
        io::Error::other(format!("{reason}. Kopia jest w folderze docelowym. Przenoszenie nie zostało zakończone."))
    })
}

unsafe fn copy_file_with_progress(
    source: &Path,
    temporary: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    progress.update("Otwieram plik źródłowy.", Some(source), Some(destination));
    let mut input = transfer_io::cloud_move::retry_busy(&progress.cancel_flag, || fs::File::open(source))?;
    let source_before = input.metadata()?;
    let streams = ntfs_streams::Snapshot::capture(&input)?;
    let omit_mark = streams.requires_consent(streams.has_streams() && temporary.parent().is_some_and(transfer_io::lacks_streams))?;
    if omit_mark && !progress.confirm_download_mark_loss(destination) {
        return Ok(OperationResult::Canceled);
    }
    let mut output = fs::OpenOptions::new().write(true).create_new(true).open(temporary)?;
    // Small files do not need the whole 4 MiB block.
    let mut buffer = vec![0u8; source_before.len().saturating_add(1).clamp(64 * 1024, 4 * 1024 * 1024) as usize];
    let mut copied = 0u64;

    loop {
        if progress.is_canceled() {
            return Ok(OperationResult::Canceled);
        }
        let read = input.read(&mut buffer)?;
        if read == 0 {
            break;
        }
        output.write_all(&buffer[..read])?;
        copied += read as u64;
        progress.add_counts(
            ItemCounts {
                files: 0,
                directories: 0,
                bytes: read as u64,
            },
            "Trwa kopiowanie danych.",
            Some(source),
            Some(destination),
        );
    }
    let source_after = input.metadata()?;
    if source_before.len() != copied || source_before.len() != source_after.len()
        || source_before.modified().ok() != source_after.modified().ok()
    {
        return Err(io::Error::other("Plik źródłowy zmienił się podczas kopiowania"));
    }
    progress.update("Kończę zapis kopii.", Some(source), Some(destination));
    output.sync_all()?;
    if omit_mark {
        use std::io::Seek;
        drop(output);
        input.rewind()?;
        let mut staged = fs::File::open(temporary)?;
        let mut check = vec![0; buffer.len()];
        if staged.metadata()?.len() != copied {
            return Err(io::Error::other("Nie zgadza się rozmiar kopii pliku."));
        }
        while copied > 0 {
            if progress.is_canceled() {
                return Ok(OperationResult::Canceled);
            }
            let n = copied.min(buffer.len() as u64) as usize;
            input.read_exact(&mut buffer[..n])?;
            staged.read_exact(&mut check[..n])?;
            if buffer[..n] != check[..n] {
                return Err(io::Error::other("Treść kopii różni się od oryginału."));
            }
            copied -= n as u64;
        }
        streams.verify_source(&input)?;
    } else {
        match streams.copy_to(source, &input, temporary, Some(&progress.cancel_flag)) {
            Err(error) if is_canceled_io_error(&error) && progress.is_canceled() => return Ok(OperationResult::Canceled),
            result => result?,
        }
    }

    progress.add_counts(
        ItemCounts {
            files: 1,
            directories: 0,
            bytes: 0,
        },
        "Przygotowano kopię pliku.",
        Some(source),
        Some(destination),
    );
    Ok(OperationResult::Done)
}

fn remote_metadata_from_local(metadata: &fs::Metadata) -> RemoteMetadata {
    let mut remote = RemoteMetadata::default()
        .file_type(RemoteFileType::File)
        .size(metadata.len());
    if let Ok(modified) = metadata.modified() {
        remote = remote.modified(modified);
    }
    remote
}

fn ensure_not_canceled(cancel: &AtomicBool) -> io::Result<()> {
    if cancel.load(Ordering::Relaxed) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    Ok(())
}

fn is_canceled_io_error(error: &io::Error) -> bool {
    error.kind() == io::ErrorKind::Interrupted
}

fn remote_temp_dir(name: &str) -> io::Result<PathBuf> {
    let path = std::env::temp_dir().join(name);
    fs::create_dir_all(&path)?;
    Ok(path)
}

fn unique_temp_file_path(prefix: &str, display_name: &str) -> io::Result<PathBuf> {
    let temp_dir = remote_temp_dir(prefix)?;
    let stamp = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_nanos();
    let file_name = display_name.trim();
    let sanitized = if file_name.is_empty() {
        "element".to_string()
    } else {
        sanitize_file_component(file_name)
    };
    Ok(temp_dir.join(format!("{stamp}_{sanitized}")))
}

fn unique_staging_destination(
    staging_root: &Path,
    target: &Path,
    used_names: &mut HashSet<String>,
) -> io::Result<PathBuf> {
    let original_name = target
        .file_name()
        .map(|name| name.to_string_lossy().to_string())
        .filter(|name| !name.is_empty())
        .unwrap_or_else(|| "element".to_string());
    let candidate = if file_apps::validate_filename(&original_name).is_ok() {
        original_name
    } else {
        let sanitized = sanitize_file_component(&original_name);
        format!("_{}", sanitized.trim_end_matches('.'))
    };
    if used_names.insert(candidate.to_lowercase()) {
        return Ok(staging_root.join(candidate));
    }

    let candidate = Path::new(&candidate);
    let stem = candidate.file_stem().unwrap_or_else(|| OsStr::new("element"));
    for index in 2..=u64::MAX {
        let name = transfer_io::filename_with_suffix(stem, &format!("-{index}"), candidate.extension())?;
        if used_names.insert(name.to_string_lossy().to_lowercase()) {
            return Ok(staging_root.join(name));
        }
    }
    Err(io::Error::other("Nie znaleziono wolnej nazwy dla kopii roboczej"))
}

fn current_unix_timestamp() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs()
}

fn copy_local_item(
    source: &Path,
    destination: &Path,
    cancel: Option<&AtomicBool>,
    failed: &mut Option<PathBuf>,
) -> io::Result<()> {
    if cancel.is_some_and(|flag| flag.load(Ordering::Relaxed)) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    let metadata = fs::symlink_metadata(source)?;
    if (metadata.file_type().is_symlink() || metadata.is_file())
        && let Some(parent) = destination.parent()
    {
        fs::create_dir_all(parent)?;
    }
    copy_local_item_entry(source, &metadata, destination, cancel, failed)
}

fn copy_local_item_entry(
    source: &Path,
    metadata: &fs::Metadata,
    destination: &Path,
    cancel: Option<&AtomicBool>,
    failed: &mut Option<PathBuf>,
) -> io::Result<()> {
    if metadata.file_type().is_symlink() || metadata.is_file() {
        return match cancel {
            Some(flag) => transfer_io::copy_staged_file(source, destination, flag),
            None => transfer_io::copy_staged_file(source, destination, &AtomicBool::new(false)),
        };
    }

    if metadata.is_dir() {
        fs::create_dir_all(destination)?;
        transfer_io::copy_directory_streams(source, destination, cancel)?;
        for child in fs::read_dir(source)? {
            if cancel.is_some_and(|flag| flag.load(Ordering::Relaxed)) {
                return Err(io::ErrorKind::Interrupted.into());
            }
            let child = child?;
            let child_destination = destination.join(child.file_name());
            let path = child.path();
            copy_local_item_entry(&path, &child_metadata(&child)?, &child_destination, cancel, failed)
                .inspect_err(|_| { failed.get_or_insert(path); })?;
        }
        return Ok(());
    }

    Err(io::Error::other("nieobsługiwany typ elementu"))
}

fn execute_elevated_local_operation(
    operation: ElevatedLocalOperation,
    deleted: &mut PermanentDeletion,
    transferred: &mut Vec<(PathBuf, PathBuf)>,
) -> io::Result<()> {
    match operation {
        ElevatedLocalOperation::Rename {
            source,
            destination,
        } => transfer_io::rename_new(&source, &destination),
        ElevatedLocalOperation::CreateDir { path } => fs::create_dir_all(path),
        ElevatedLocalOperation::DeleteTargets { targets } => {
            let mut problems = Vec::new();
            for target in targets {
                if transfer_io::path_exists(&target)?
                    && let Err(error) = delete_local_path(&target, &mut None, deleted)
                {
                    problems.push(failed_items::describe(&target, deleted.failed.as_deref(), &error));
                    if transfer_io::cloud_move::is_busy(&error) { continue; }
                    break;
                }
                deleted.removed.insert(target);
            }
            if problems.is_empty() { Ok(()) } else { Err(io::Error::other(problems.join(" "))) }
        }
        ElevatedLocalOperation::CopyMove { items, move_mode } => elevated_transfer::run(items, move_mode, transferred),
    }
}

fn maybe_handle_elevated_local_request() -> Option<i32> {
    let mut args = std::env::args_os();
    let _ = args.next();
    let flag = args.next()?;
    if flag != "--elevated-op" {
        return None;
    }
    let path = PathBuf::from(args.next()?);
    let mut request = match fs::read_to_string(&path)
        .ok()
        .and_then(|text| serde_json::from_str::<ElevatedLocalRequestFile>(&text).ok())
    {
        Some(request) => request,
        None => return Some(1),
    };

    match execute_elevated_local_operation(request.operation.clone(), &mut request.deletion, &mut request.transferred) {
        Ok(()) => {
            request.success = Some(true);
            request.error = None;
        }
        Err(error) => {
            request.success = Some(false);
            request.error = Some(error.to_string());
        }
    }

    let _ = serde_json::to_string_pretty(&request)
        .map_err(|error| io::Error::other(error.to_string()))
        .and_then(|text| fs::write(&path, text));
    Some(if request.success == Some(true) { 0 } else { 1 })
}

unsafe fn run_elevated_local_operation(operation: ElevatedLocalOperation) -> io::Result<()> {
    elevated_result(run_elevated_local_request(operation)?)
}

unsafe fn run_elevated_local_request(operation: ElevatedLocalOperation) -> io::Result<Option<ElevatedLocalRequestFile>> {
    let request_path = unique_temp_file_path("AmigaFmNativeElevated", "request.json")?;
    let request = ElevatedLocalRequestFile {
        operation,
        success: None,
        error: None,
        deletion: PermanentDeletion::default(),
        transferred: Vec::new(),
    };
    let contents = serde_json::to_string_pretty(&request)
        .map_err(|error| io::Error::other(error.to_string()))?;
    fs::write(&request_path, contents)?;

    let executable = std::env::current_exe()?;
    let verb = wide("runas");
    let file = path_wide(&executable);
    let parameters = wide(&format!("--elevated-op \"{}\"", request_path.display()));
    let mut execute_info = SHELLEXECUTEINFOW {
        cbSize: std::mem::size_of::<SHELLEXECUTEINFOW>() as u32,
        fMask: SEE_MASK_NOCLOSEPROCESS,
        hwnd: null_mut(),
        lpVerb: verb.as_ptr(),
        lpFile: file.as_ptr(),
        lpParameters: parameters.as_ptr(),
        lpDirectory: null(),
        nShow: SW_SHOW,
        hInstApp: null_mut(),
        ..unsafe { std::mem::zeroed() }
    };

    if ShellExecuteExW(&mut execute_info) == 0 {
        let error = io::Error::last_os_error();
        let _ = fs::remove_file(&request_path);
        return Err(error);
    }

    if !execute_info.hProcess.is_null() {
        WaitForSingleObject(execute_info.hProcess, INFINITE);
        let mut exit_code = 1u32;
        let _ = GetExitCodeProcess(execute_info.hProcess, &mut exit_code);
        CloseHandle(execute_info.hProcess);
    }

    let result = fs::read_to_string(&request_path)
        .ok()
        .and_then(|text| serde_json::from_str::<ElevatedLocalRequestFile>(&text).ok());
    let _ = fs::remove_file(&request_path);

    Ok(result.filter(|response| response.success.is_some()))
}

fn elevated_result(result: Option<ElevatedLocalRequestFile>) -> io::Result<()> {
    match result {
        Some(result) if result.success == Some(true) => Ok(()),
        Some(result) if result.success == Some(false) => {
            Err(io::Error::other(result.error.unwrap_or_else(|| {
                "operacja podniesiona nie powiodła się".to_string()
            })))
        }
        _ => Err(io::Error::other(
            "nie udało się odczytać wyniku operacji z podniesionymi uprawnieniami",
        )),
    }
}

fn summarize_sudo_path_with_cancel(
    remote: &RemoteLocation,
    path: &Path,
    canceled: &AtomicBool,
) -> io::Result<ItemCounts> {
    check_summary_canceled(canceled)?;
    // One command for the whole tree. A separate connection for each entry took minutes.
    let each = format!("for f do {SUDO_ITEM_METADATA}; printf '%s %s\\n' \"$kind\" \"$size\" || exit 1; done");
    let output = exec_long_sftp_sudo_command(&remote.resource, &format!(
        "f={}; if [ -e \"$f\" ] || [ -L \"$f\" ]; then find \"$f\" -exec sh -c {} sh {{}} + || exit 1; \
         else echo 'M 0'; fi; echo AMIGAFM_END",
        shell_quote_posix(&remote_shell_path(path)), shell_quote_posix(&each),
    ))?;
    check_summary_canceled(canceled)?;
    parse_sudo_counts(path, &output)
}

fn parse_sudo_counts(path: &Path, output: &str) -> io::Result<ItemCounts> {
    let incomplete = || io::Error::other("Serwer nie potwierdził pełnej listy katalogu.");
    let mut counts = ItemCounts::default();
    for line in output.trim_end().strip_suffix("AMIGAFM_END").ok_or_else(incomplete)?.lines() {
        let (kind, size) = line.split_once(' ').ok_or_else(incomplete)?;
        let bytes = size.trim().parse().map_err(|_| incomplete())?;
        match SudoItemKind::from_listing(kind.as_bytes()).ok_or_else(incomplete)? {
            SudoItemKind::Missing => return Err(io::Error::new(io::ErrorKind::NotFound,
                format!("Pozycja „{}” lub jej część zniknęła z serwera.", display_name(path)))),
            SudoItemKind::Directory => counts.add(ItemCounts { files: 0, directories: 1, bytes: 0 }),
            _ => counts.add(ItemCounts { files: 1, directories: 0, bytes }),
        }
    }
    if counts.files + counts.directories == 0 { Err(incomplete()) } else { Ok(counts) }
}

fn summarize_remote_entry(
    client: &mut RemoteClient,
    entry: &RemoteFile,
    canceled: &AtomicBool,
) -> io::Result<ItemCounts> {
    check_summary_canceled(canceled)?;
    if entry.is_dir() {
        let mut counts = ItemCounts {
            files: 0,
            directories: 1,
            bytes: 0,
        };
        for child in client.list_dir(entry.path())? {
            if !matches!(child.name().as_str(), "." | "..") {
                counts.add(summarize_remote_entry(client, &child, canceled)?);
            }
        }
        Ok(counts)
    } else {
        let bytes = if entry.is_symlink() {
            client.stat(entry.path()).ok().filter(RemoteFile::is_file)
                .map_or(0, |target| target.metadata().size)
        } else {
            entry.metadata().size
        };
        Ok(ItemCounts {
            files: 1,
            directories: 0,
            bytes,
        })
    }
}

fn delete_remote_path_recursive_with_client(
    client: &mut RemoteClient,
    path: &Path,
    deleted: &mut PermanentDeletion,
    cancel: &AtomicBool,
) -> io::Result<()> {
    let entry = match client.stat_for_tree(path) {
        Ok(entry) => entry,
        Err(error) if is_not_found_error(&error) => return Ok(()),
        Err(error) => return Err(error),
    };

    if entry.is_dir() {
        let children = match client.list_dir(path) {
            Ok(children) => children,
            Err(error) if is_not_found_error(&error) => return Ok(()),
            Err(error) => return Err(error),
        };
        for child in children {
            let name = child.name();
            if name == "." || name == ".." {
                continue;
            }
            ensure_not_canceled(cancel)?;
            if child.is_dir() {
                delete_remote_path_recursive_with_client(client, child.path(), deleted, cancel)?;
            } else {
                track_remote_removal(client.remove_file(child.path()), deleted)?;
            }
        }
        ensure_not_canceled(cancel)?;
        track_remote_removal(client.remove_dir(path), deleted)
    } else {
        track_remote_removal(client.remove_file(path), deleted)
    }
}

fn track_remote_removal(result: io::Result<()>, deleted: &mut PermanentDeletion) -> io::Result<()> {
    match &result {
        Ok(()) => deleted.changed = true,
        Err(error) if !is_not_found_error(error) && !is_permission_denied_error(error) => {
            deleted.uncertain = true;
        }
        _ => {}
    }
    ignore_missing_remote_entry(result)
}

fn ignore_missing_remote_entry(result: io::Result<()>) -> io::Result<()> {
    match result {
        Err(error) if is_not_found_error(&error) => Ok(()),
        result => result,
    }
}

fn remove_existing_remote_with_client(client: &mut RemoteClient, path: &Path) -> io::Result<()> {
    delete_remote_path_recursive_with_client(client, path, &mut PermanentDeletion::default(), &AtomicBool::new(false))
}

unsafe fn copy_remote_to_local_via_sudo(
    remote: &RemoteLocation,
    source: &Path,
    destination: &Path,
    _summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    transfer_io::stage_local_item(destination, progress, |temporary, progress| {
        copy_remote_sudo_payload(remote, source, temporary, destination, progress)
    })
}

unsafe fn copy_remote_sudo_payload(
    remote: &RemoteLocation,
    source: &Path,
    temporary: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    let (kind, size) = stat_sftp_path_via_sudo(remote, source)?;
    if kind == SudoItemKind::DirectoryLink {
        return Err(remote_copy_directory_link(&display_name(source)));
    }
    if kind == SudoItemKind::Directory {
        progress.update("Tworzenie katalogu.", Some(source), Some(destination));
        fs::create_dir(temporary)?;
        progress.add_counts(
            ItemCounts {
                files: 0,
                directories: 1,
                bytes: 0,
            },
            "Przygotowano kopię katalogu.",
            Some(source),
            Some(destination),
        );
        for entry in list_sftp_children_via_sudo(remote, source)? {
            if progress.is_canceled() {
                return Ok(OperationResult::Canceled);
            }
            let child_destination = transfer_io::local_child(destination, &entry.name)?;
            let child_temporary = transfer_io::local_child(temporary, &entry.name)?;
            match copy_remote_sudo_payload(
                remote,
                &entry.path,
                &child_temporary,
                &child_destination,
                progress,
            ).inspect_err(|_| progress.note_failure(&entry.path))? {
                OperationResult::Done | OperationResult::Skipped => {}
                OperationResult::Canceled => return Ok(OperationResult::Canceled),
            }
        }
        return Ok(OperationResult::Done);
    }
    if kind == SudoItemKind::DanglingLink {
        return Err(broken_sudo_link(source));
    }
    if kind != SudoItemKind::File {
        return Err(io::Error::new(
            io::ErrorKind::Unsupported,
            format!("Typ pliku „{}” nie obsługuje kopiowania.", display_name(source)),
        ));
    }

    progress.update("Kopiowanie pliku.", Some(source), Some(destination));
    let temp_path = download_sftp_file_via_sudo_to_temp(remote, source, progress)?;
    let copied = (|| {
        let input = fs::File::open(&temp_path)?;
        let output = fs::OpenOptions::new().write(true).create_new(true).open(temporary)?;
        progress_io::copy_sized(input, &output, size)?;
        output.sync_all()
    })();
    let _ = fs::remove_file(&temp_path);
    copied?;
    Ok(OperationResult::Done)
}

unsafe fn copy_local_to_remote_with_sftp_fallback(
    remote: &RemoteLocation,
    fallback: Option<&RemoteLocation>,
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if remote.uses_sftp_sudo() {
        return sftp_sudo_transfer::copy_local_to_remote(remote, source, destination, progress);
    }

    let mut client = progress.connections.take(&remote.resource)?;
    let result =
        copy_local_to_remote_with_client(&mut client, source, destination, summary, progress);
    progress.connections.give_back(&remote.resource, client, remote_connections::item_finished(&result));
    match result {
        Err(error) if is_sftp_retry_error(&error) => {
            if let Some(fallback) = fallback {
                progress.failed = None;
                progress.update(
                    "Element wymaga sudo, ponawianie tylko dla tego elementu.",
                    Some(source),
                    Some(destination),
                );
                sftp_sudo_transfer::copy_local_to_remote(fallback, source, destination, progress)
            } else {
                Err(error)
            }
        }
        other => other,
    }
}

unsafe fn copy_remote_to_local_with_sftp_fallback(
    remote: &RemoteLocation,
    fallback: Option<&RemoteLocation>,
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if remote.uses_sftp_sudo() {
        return copy_remote_to_local_via_sudo(remote, source, destination, summary, progress);
    }

    let mut client = progress.connections.take(&remote.resource)?;
    let result =
        copy_remote_to_local_with_client(&mut client, source, destination, summary, progress);
    progress.connections.give_back(&remote.resource, client, remote_connections::item_finished(&result));
    match result {
        Err(error) if is_sftp_retry_error(&error) => {
            if let Some(fallback) = fallback {
                progress.failed = None;
                progress.update(
                    "Element wymaga sudo, ponawianie tylko dla tego elementu.",
                    Some(source),
                    Some(destination),
                );
                copy_remote_to_local_via_sudo(fallback, source, destination, summary, progress)
            } else {
                Err(error)
            }
        }
        other => other,
    }
}

unsafe fn move_remote_with_sftp_fallback(
    remote: &RemoteLocation,
    fallback: Option<&RemoteLocation>,
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
    undo: &mut Option<file_undo::UndoStep>,
) -> io::Result<OperationResult> {
    if remote.uses_sftp_sudo() {
        return sftp_sudo_transfer::move_on_server(remote, source, destination, summary, progress);
    }

    let mut client = progress.connections.take(&remote.resource)?;
    let result = (|| {
        let webdav_file = remote.resource.protocol == NetworkProtocol::WebDav
            && summary.files == 1 && summary.directories == 0 && !client.exists(destination)?;
        if webdav_file && let RemoteClient::WebDav(_, session) = &client {
            progress.update("Przenoszenie pliku na serwerze.", Some(source), Some(destination));
            match file_undo::WebDavRelocation::apply(session, &remote.resource, source, destination, &progress.cancel_flag) {
                Ok(receipt) => {
                    *undo = receipt;
                    progress.add_counts(summary, "Element przeniesiony.", Some(source), Some(destination));
                    Ok(OperationResult::Done)
                }
                Err(error) if error.kind() == io::ErrorKind::Interrupted && progress.is_canceled() => {
                    Ok(OperationResult::Canceled)
                }
                Err(error) => Err(error),
            }
        } else {
            move_remote_with_client(&mut client, source, destination, summary, progress)
        }
    })();
    progress.connections.give_back(&remote.resource, client, remote_connections::item_finished(&result));
    match result {
        Err(error) if is_sftp_retry_error(&error) => {
            if let Some(fallback) = fallback {
                progress.failed = None;
                progress.update(
                    "Element wymaga sudo, przenoszenie tylko tego elementu.",
                    Some(source),
                    Some(destination),
                );
                sftp_sudo_transfer::move_on_server(fallback, source, destination, summary, progress)
            } else {
                Err(error)
            }
        }
        other => other,
    }
}

unsafe fn verify_network_move_source(
    remote: &RemoteLocation,
    before: &transfer_io::MoveSourceSnapshot,
    source: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<()> {
    let verification_issue = if !progress.is_canceled() {
        progress.update(
            "Sprawdzanie źródła przed usunięciem.",
            Some(source),
            Some(destination),
        );
        match transfer_io::MoveSourceSnapshot::capture(Some(remote), source) {
            Ok(current) if before == &current => None,
            Ok(_) => Some("Źródło zmieniło się podczas przenoszenia"),
            Err(_) => Some("Nie udało się potwierdzić stanu źródła"),
        }
    } else {
        None
    };
    let reason = if progress.is_canceled() {
        Some("Przenoszenie anulowano po zapisaniu kopii")
    } else {
        verification_issue
    };
    if let Some(reason) = reason {
        return Err(io::Error::other(format!(
            "{reason}. Kopia jest w folderze docelowym. Pominięto usuwanie źródła."
        )));
    }

    Ok(())
}

fn finish_remote_move_from_copy(
    remote: &RemoteLocation,
    source: &Path,
    destination: &Path,
    before: &transfer_io::MoveSourceSnapshot,
    progress: &mut ProgressReporter,
) -> io::Result<()> {
    progress.update("Sprawdzanie źródła przed usunięciem.", Some(source), Some(destination));
    let result = (|| {
        let mut client = progress.connections.take(&remote.resource)?;
        let result = before.remove_remote_after_copy(&mut client, source, progress);
        progress.connections.give_back(&remote.resource, client, result.is_ok());
        result
    })();
    result.map_err(|error| incomplete_remote_move(destination, progress, error))
}

fn incomplete_remote_move(
    destination: &Path,
    progress: &mut ProgressReporter,
    error: io::Error,
) -> io::Error {
    progress.partial_move_destination = Some(destination.to_path_buf());
    let message = "Kopia jest w folderze docelowym. Nie potwierdzono usunięcia źródła.";
    // Permission and authentication errors may trigger SFTP retries before publication.
    // The destination is already committed here, so the transfer must end visibly.
    if is_sftp_retry_message(&error.to_string()) || is_sftp_retry_error(&error) {
        io::Error::other(format!("{message} Serwer odmówił wykonania tego kroku."))
    } else {
        io::Error::other(format!("{message} {error}"))
    }
}

unsafe fn copy_remote_to_remote_with_sftp_fallback(
    source_remote: &RemoteLocation,
    destination_remote: &RemoteLocation,
    source_fallback: Option<&RemoteLocation>,
    destination_fallback: Option<&RemoteLocation>,
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if source_remote.resource.protocol == NetworkProtocol::Sftp
        || destination_remote.resource.protocol == NetworkProtocol::Sftp
        || source_remote.uses_sftp_sudo()
        || destination_remote.uses_sftp_sudo()
        || source_fallback.is_some()
        || destination_fallback.is_some()
    {
        return progress.publish_copy(|progress| {
            copy_remote_to_remote_via_temp_with_fallbacks(
                source_remote,
                destination_remote,
                source_fallback.or(Some(source_remote)),
                destination_fallback.or(Some(destination_remote)),
                source,
                destination,
                summary,
                progress,
            )
        });
    }

    let mut source_client = progress.connections.take(&source_remote.resource)?;
    let mut destination_client = progress.connections.take(&destination_remote.resource)?;
    let result = copy_remote_to_remote_with_clients(
        &mut source_client,
        &mut destination_client,
        source,
        destination,
        summary,
        progress,
    );
    let finished = remote_connections::item_finished(&result);
    progress.connections.give_back(&destination_remote.resource, destination_client, finished);
    progress.connections.give_back(&source_remote.resource, source_client, finished);
    match result {
        Err(error)
            if is_sftp_retry_error(&error)
                && (source_fallback.is_some() || destination_fallback.is_some()) =>
        {
            progress.publish_copy(|progress| {
                copy_remote_to_remote_via_temp_with_fallbacks(
                    source_remote,
                    destination_remote,
                    source_fallback,
                    destination_fallback,
                    source,
                    destination,
                    summary,
                    progress,
                )
            })
        }
        other => other,
    }
}

unsafe fn copy_remote_to_remote_via_temp_with_fallbacks(
    source_remote: &RemoteLocation,
    destination_remote: &RemoteLocation,
    source_fallback: Option<&RemoteLocation>,
    destination_fallback: Option<&RemoteLocation>,
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    let file_name = source
        .file_name()
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_else(|| "remote-item".to_string());
    let temp_path = unique_temp_file_path("AmigaFmNativeRemoteBridge", &file_name)?;
    let download_result = progress.staged(false, |progress| {
        copy_remote_to_local_with_sftp_fallback(
            source_remote,
            source_fallback,
            source,
            &temp_path,
            summary,
            progress,
        )
    });
    match download_result {
        Ok(OperationResult::Done) | Ok(OperationResult::Skipped) => {}
        Ok(OperationResult::Canceled) => {
            let _ = remove_existing(&temp_path);
            return Ok(OperationResult::Canceled);
        }
        Err(error) => {
            let _ = remove_existing(&temp_path);
            return Err(io::Error::new(
                error.kind(),
                format!("źródło SFTP: {error}"),
            ));
        }
    }

    let upload_summary = summarize_path(&temp_path).unwrap_or(summary);
    let upload_result = progress.staged(true, |progress| {
        copy_local_to_remote_with_sftp_fallback(
            destination_remote,
            destination_fallback,
            &temp_path,
            destination,
            upload_summary,
            progress,
        )
    });
    // The user knows the item on the source server, not the working copy.
    progress.failed = progress.failed.take().and_then(|failed| {
        let inside = failed.strip_prefix(&temp_path).ok()?;
        Some(inside.iter().fold(source.to_path_buf(), |path, name| remote_child_path(&path, &name.to_string_lossy())))
    });
    let _ = remove_existing(&temp_path);
    upload_result.map_err(|error| io::Error::new(error.kind(), format!("cel SFTP: {error}")))
}

unsafe fn move_remote_with_client(
    client: &mut RemoteClient,
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    progress.update("Przenoszenie elementu.", Some(source), Some(destination));
    let result = transfer_io::move_with_remote_replacement(client, source, destination, progress)?;
    if result == OperationResult::Done {
        progress.add_counts(
        summary,
        "Element przeniesiony.",
        Some(source),
        Some(destination),
    );
    }
    Ok(result)
}

unsafe fn copy_local_to_remote_with_client(
    client: &mut RemoteClient,
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    let version = progress.local_transfer_source.is_some().then(|| transfer_io::cloud_move::local_version("Źródło", source)).flatten();
    transfer_io::copy_with_remote_replacement(client, destination, version, progress, |client, staged, progress| {
        copy_local_payload_to_remote(client, source, staged, destination, summary, progress)
    })
}

unsafe fn copy_local_payload_to_remote(
    client: &mut RemoteClient,
    source: &Path,
    target: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    let metadata = fs::symlink_metadata(source)?;
    if metadata.file_type().is_symlink() || metadata.is_file() {
        progress.update("Kopiowanie pliku.", Some(source), Some(destination));
        let input = fs::File::open(source)?;
        let file_metadata = input.metadata()?;
        let result = client.create_file(target, &remote_metadata_from_local(&file_metadata), Box::new(progress.meter(input)));
        match result {
            Ok(bytes) => {
                if bytes != file_metadata.len() {
                    let _ = client.remove_file(target);
                    return Err(io::Error::other("Rozmiar zapisanego pliku różni się od rozmiaru źródła"));
                }
                progress.add_counts(
                    ItemCounts {
                        files: 1,
                        directories: 0,
                        bytes,
                    },
                    "Przygotowano kopię pliku.",
                    Some(source),
                    Some(destination),
                );
            }
            Err(error) if is_canceled_io_error(&error) || progress.is_canceled() => {
                let _ = client.remove_file(target);
                return Ok(OperationResult::Canceled);
            }
            Err(error) => {
                let _ = client.remove_file(target);
                return Err(error);
            }
        }
        return Ok(OperationResult::Done);
    }

    if metadata.is_dir() {
        progress.update("Tworzenie katalogu.", Some(source), Some(destination));
        client.create_dir(target)?;
        progress.add_counts(
            ItemCounts {
                files: 0,
                directories: 1,
                bytes: 0,
            },
            "Przygotowano kopię katalogu.",
            Some(source),
            Some(destination),
        );
        for child in fs::read_dir(source)? {
            if progress.is_canceled() {
                return Ok(OperationResult::Canceled);
            }
            let child = child?;
            let child_source = child.path();
            let name = child.file_name();
            let child_target = remote_child_path(target, &name.to_string_lossy());
            let child_destination = remote_child_path(destination, &name.to_string_lossy());
            let child_summary = summarize_path(&child_source)?;
            match copy_local_payload_to_remote(
                client,
                &child_source,
                &child_target,
                &child_destination,
                child_summary,
                progress,
            ).inspect_err(|_| progress.note_failure(&child_source))? {
                OperationResult::Done | OperationResult::Skipped => {}
                OperationResult::Canceled => return Ok(OperationResult::Canceled),
            }
        }
        return Ok(OperationResult::Done);
    }

    progress.add_counts(
        summary,
        "Element zakończony.",
        Some(source),
        Some(destination),
    );
    Ok(OperationResult::Done)
}

unsafe fn copy_remote_to_local_with_client(
    client: &mut RemoteClient,
    source: &Path,
    destination: &Path,
    _summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    let entry = match progress.connections.listings.source_entry(source) {
        Some(entry) => entry.clone(),
        None => client.stat_for_copy(source)?,
    };
    transfer_io::stage_local_item(destination, progress, |temporary, progress| {
        copy_remote_local_payload(client, entry, temporary, destination, progress)
    })
}

fn readable_remote_copy_entry(client: &mut RemoteClient, entry: RemoteFile) -> io::Result<RemoteFile> {
    if !entry.is_symlink() {
        return Ok(entry);
    }
    let target = client.stat(entry.path());
    match target {
        Ok(file) if file.is_file() => Ok(file),
        Ok(_) => Err(remote_copy_directory_link(&entry.name())),
        Err(error) if is_not_found_error(&error) => Err(io::Error::new(io::ErrorKind::InvalidData,
            format!("Uszkodzone dowiązanie symboliczne „{}”.", entry.name()))),
        Err(error) => Err(error),
    }
}

fn remote_copy_directory_link(name: &str) -> io::Error {
    io::Error::new(io::ErrorKind::Unsupported,
        format!("Nie można skopiować drzewa przez dowiązanie symboliczne „{name}”."))
}

unsafe fn copy_remote_local_payload(
    client: &mut RemoteClient,
    entry: RemoteFile,
    temporary: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    let entry = readable_remote_copy_entry(client, entry)?;
    let source = entry.path();
    if entry.is_dir() {
        progress.update("Tworzenie katalogu.", Some(source), Some(destination));
        fs::create_dir(temporary)?;
        progress.add_counts(
            ItemCounts {
                files: 0,
                directories: 1,
                bytes: 0,
            },
            "Przygotowano kopię katalogu.",
            Some(source),
            Some(destination),
        );
        for child in client.list_dir(source)? {
            if progress.is_canceled() {
                return Ok(OperationResult::Canceled);
            }
            let child_name = child.name();
            if matches!(child_name.as_str(), "." | "..") {
                continue;
            }
            let child_destination = transfer_io::local_child(destination, &child_name)?;
            let child_temporary = transfer_io::local_child(temporary, &child_name)?;
            match copy_remote_local_payload(
                client,
                child,
                &child_temporary,
                &child_destination,
                progress,
            ).inspect_err(|_| progress.note_failure(&remote_child_path(source, &child_name)))? {
                OperationResult::Done | OperationResult::Skipped => {}
                OperationResult::Canceled => return Ok(OperationResult::Canceled),
            }
        }
        return Ok(OperationResult::Done);
    }

    progress.update("Kopiowanie pliku.", Some(source), Some(destination));
    let output = fs::OpenOptions::new().write(true).create_new(true).open(temporary)?;
    let result = client.download_to(
        source,
        Box::new(progress.meter(output.try_clone()?)),
    );
    match result {
        Ok(bytes) => {
            if entry.metadata().size != 0 && bytes != entry.metadata().size {
                return Err(io::Error::other("Rozmiar pobranego pliku różni się od rozmiaru na serwerze"));
            }
            output.sync_all()?;
            progress.add_counts(
                ItemCounts {
                    files: 1,
                    directories: 0,
                    bytes,
                },
                "Przygotowano kopię pliku.",
                Some(source),
                Some(destination),
            );
        }
        Err(error) if is_canceled_io_error(&error) || progress.is_canceled() => {
            return Ok(OperationResult::Canceled);
        }
        Err(error) => {
            return Err(error);
        }
    }
    Ok(OperationResult::Done)
}

unsafe fn copy_remote_to_remote_with_clients(
    source_client: &mut RemoteClient,
    destination_client: &mut RemoteClient,
    source: &Path,
    destination: &Path,
    _summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    let entry = match progress.connections.listings.source_entry(source) {
        Some(entry) => entry.clone(),
        None => source_client.stat_for_tree(source)?,
    };
    let version = transfer_io::remote_version("Źródło", &entry);
    transfer_io::copy_with_remote_replacement(destination_client, destination, Some(version), progress, |client, staged, progress| {
        copy_remote_payload_to_remote(source_client, client, entry, staged, destination, progress)
    })
}

unsafe fn copy_remote_payload_to_remote(
    source_client: &mut RemoteClient,
    destination_client: &mut RemoteClient,
    entry: RemoteFile,
    target: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    let entry = readable_remote_copy_entry(source_client, entry)?;
    let source = entry.path();
    if entry.is_dir() {
        progress.update("Tworzenie katalogu.", Some(source), Some(destination));
        destination_client.create_dir(target)?;
        progress.add_counts(
            ItemCounts {
                files: 0,
                directories: 1,
                bytes: 0,
            },
            "Przygotowano kopię katalogu.",
            Some(source),
            Some(destination),
        );
        for child in source_client.list_dir(source)? {
            if progress.is_canceled() {
                return Ok(OperationResult::Canceled);
            }
            let name = child.name();
            if matches!(name.as_str(), "." | "..") {
                continue;
            }
            let child_target = remote_child_path(target, &name);
            let child_destination = remote_child_path(destination, &name);
            match copy_remote_payload_to_remote(
                source_client,
                destination_client,
                child,
                &child_target,
                &child_destination,
                progress,
            ).inspect_err(|_| progress.note_failure(&remote_child_path(source, &name)))? {
                OperationResult::Done | OperationResult::Skipped => {}
                OperationResult::Canceled => return Ok(OperationResult::Canceled),
            }
        }
        return Ok(OperationResult::Done);
    }

    progress.update(
        "Pobieranie pliku z zasobu źródłowego.",
        Some(source),
        Some(destination),
    );
    let temp_path = unique_temp_file_path("AmigaFmNativeTransfers", &entry.name())?;
    {
        let result = progress.staged(false, |p| -> io::Result<()> {
            let bytes = source_client
                .download_to(source, Box::new(p.meter(fs::File::create(&temp_path)?)))?;
            if entry.metadata().size != 0 && bytes != entry.metadata().size {
                return Err(io::Error::other("Rozmiar pobranego pliku różni się od rozmiaru na serwerze"));
            }
            p.add_counts(
                ItemCounts {
                    bytes,
                    ..Default::default()
                },
                "Plik pobrany z zasobu źródłowego.",
                Some(source),
                Some(destination),
            );
            Ok(())
        });
        if let Err(error) = result {
            let _ = fs::remove_file(&temp_path);
            if is_canceled_io_error(&error) || progress.is_canceled() {
                return Ok(OperationResult::Canceled);
            }
            return Err(error);
        }
    }

    progress.update(
        "Wysyłanie pliku do zasobu docelowego.",
        Some(source),
        Some(destination),
    );
    let upload_result = progress.staged(true, |progress| -> io::Result<()> {
        let staged = fs::File::open(&temp_path)?;
        let metadata = RemoteMetadata::default()
            .file_type(RemoteFileType::File)
            .size(staged.metadata()?.len());
        let bytes = destination_client.create_file(
            target,
            &metadata,
            Box::new(progress.meter(staged)),
        )?;
        if bytes != metadata.size {
            return Err(io::Error::other("Rozmiar zapisanego pliku różni się od rozmiaru źródła"));
        }
        progress.add_counts(
            ItemCounts {
                files: 1,
                directories: 0,
                bytes,
            },
            "Przygotowano kopię pliku.",
            Some(source),
            Some(destination),
        );
        Ok(())
    });
    let _ = fs::remove_file(&temp_path);
    match upload_result {
        Ok(()) => Ok(OperationResult::Done),
        Err(error) if is_canceled_io_error(&error) || progress.is_canceled() => {
            let _ = destination_client.remove_file(target);
            Ok(OperationResult::Canceled)
        }
        Err(error) => {
            let _ = destination_client.remove_file(target);
            Err(error)
        }
    }
}

fn delete_local_path(
    path: &Path,
    progress: &mut Option<&mut ProgressReporter>,
    deleted: &mut PermanentDeletion,
) -> io::Result<OperationResult> {
    if progress.as_ref().is_some_and(|reporter| reporter.is_canceled()) {
        return Ok(OperationResult::Canceled);
    }
    deleted.failed = None;
    delete_local_entry(path, &fs::symlink_metadata(path)?, progress, deleted)
}

fn delete_local_entry(
    path: &Path,
    metadata: &fs::Metadata,
    progress: &mut Option<&mut ProgressReporter>,
    deleted: &mut PermanentDeletion,
) -> io::Result<OperationResult> {
    use std::os::windows::fs::FileTypeExt;

    let link_to_directory = metadata.file_type().is_symlink_dir();
    let directory = metadata.is_dir() && !link_to_directory;
    if directory {
        for child in fs::read_dir(path)? {
            if progress.as_ref().is_some_and(|reporter| reporter.is_canceled()) {
                return Ok(OperationResult::Canceled);
            }
            let child = child?;
            let path = child.path();
            match delete_local_entry(&path, &child_metadata(&child)?, progress, deleted)
                .inspect_err(|_| { deleted.failed.get_or_insert(path); })? {
                OperationResult::Done | OperationResult::Skipped => {}
                OperationResult::Canceled => return Ok(OperationResult::Canceled),
            }
        }
    }
    if progress.as_ref().is_some_and(|reporter| reporter.is_canceled()) {
        return Ok(OperationResult::Canceled);
    }
    if let Some(reporter) = progress {
        reporter.update("Usuwanie elementu.", Some(path), None);
    }
    if directory || link_to_directory {
        remove_empty_local_dir(path, metadata)?;
    } else {
        fs::remove_file(path)?;
    }
    deleted.changed = true;
    let counts = if directory {
        ItemCounts { files: 0, directories: 1, bytes: 0 }
    } else {
        ItemCounts { files: 1, directories: 0, bytes: metadata.len() }
    };
    if let Some(reporter) = progress {
        reporter.add_counts(counts, "Element usunięty.", Some(path), None);
    }
    Ok(OperationResult::Done)
}

/// Windows refuses to remove a read-only folder, even an empty one or a link to a folder.
/// Changing the attributes of a link does not touch its target.
fn remove_empty_local_dir(path: &Path, metadata: &fs::Metadata) -> io::Result<()> {
    use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_READONLY, SetFileAttributesW};

    let error = match fs::remove_dir(path) {
        Err(error) if error.kind() == io::ErrorKind::PermissionDenied => error,
        result => return result,
    };
    let attributes = metadata.file_attributes();
    let name = path_wide(path);
    if attributes & FILE_ATTRIBUTE_READONLY == 0
        || unsafe { SetFileAttributesW(name.as_ptr(), attributes & !FILE_ATTRIBUTE_READONLY) } == 0
    {
        return Err(error);
    }
    fs::remove_dir(path).inspect_err(|_| {
        unsafe { SetFileAttributesW(name.as_ptr(), attributes); }
    })
}

fn delete_path_after_move(path: &Path) -> io::Result<()> {
    use std::os::windows::fs::FileTypeExt;

    let metadata = fs::symlink_metadata(path)?;
    if metadata.file_type().is_symlink_dir() {
        fs::remove_dir(path)
    } else if metadata.file_type().is_symlink() || metadata.is_file() {
        fs::remove_file(path)
    } else if metadata.is_dir() {
        fs::remove_dir_all(path)
    } else {
        fs::remove_file(path)
    }
}

fn remove_existing(path: &Path) -> io::Result<()> {
    if path.exists() {
        delete_path_after_move(path)?;
    }
    Ok(())
}

fn validate_path_removed(path: &Path) -> io::Result<()> {
    if transfer_io::path_exists(path)? {
        Err(io::Error::other(format!(
            "element nadal istnieje po usunięciu: {}",
            path.display()
        )))
    } else {
        Ok(())
    }
}

fn open_with_system(path: &Path) -> io::Result<()> {
    open_with_system_target(&path.display().to_string())
}

fn open_with_system_target(target: &str) -> io::Result<()> {
    match admin_launch::open(null_mut(), Path::new(target)) {
        Err(e) if admin_launch::no_association(&e) => choose_system_application(target),
        Err(e) if admin_launch::cancelled(&e) => Ok(()),
        result => result,
    }
}

fn try_open_with_system_target(target: &str) -> bool {
    admin_launch::open(null_mut(), Path::new(target)).is_ok()
}

fn choose_system_application(target: &str) -> io::Result<()> {
    if !target.contains("://") && !target.starts_with("\\\\") {
        let status = Command::new("rundll32.exe")
            .arg("shell32.dll,OpenAs_RunDLL")
            .arg(target)
            .creation_flags(CREATE_NO_WINDOW_FLAG)
            .status()?;

        if status.success() {
            return Ok(());
        }
    }

    Err(io::Error::other("system nie otworzył zasobu"))
}

fn exit_question(unsent: &[String]) -> Vec<String> {
    let mut lines = vec!["Czy zamknąć program?".to_string()];
    if !unsent.is_empty() {
        lines.push(format!("Serwer WebDAV nie potwierdził zapisu zmian w plikach: {}.", unsent.join(", ")));
        lines.push("Po zamknięciu programu zmiany zostaną w kopiach roboczych na tym komputerze. Znajdziesz je w menu Plik, „Kopie robocze WebDAV”. Aby wznowić wysyłanie, otwórz te pliki ponownie z serwera.".to_string());
    }
    lines
}

fn confirm_exit(hwnd: HWND) -> bool {
    unsafe {
        // A disabled owner already has a modal operation (possibly a copy).
        // A second WM_CLOSE must not nest a prompt or re-enable that owner.
        if windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled(hwnd) == 0 {
            return false;
        }
        let app = app_state_mut(hwnd);
        let unsent = app.as_ref().map(|app| app.remote_edits.unsent()).unwrap_or_default();
        let nvda = app.map(|app| &app.nvda);
        show_choice_prompt(
            hwnd,
            "Zamknij program",
            exit_question(&unsent),
            vec![
                DialogButton {
                    id: ID_DIALOG_YES,
                    label: "&Tak",
                    is_default: unsent.is_empty(),
                },
                DialogButton {
                    id: ID_DIALOG_NO,
                    label: "&Nie",
                    is_default: !unsent.is_empty(),
                },
            ],
            nvda,
        ) == ID_DIALOG_YES
    }
}

unsafe fn register_class(
    class_name: &str,
    window_proc: Option<unsafe extern "system" fn(HWND, u32, WPARAM, LPARAM) -> LRESULT>,
) -> Result<(), String> {
    let instance = GetModuleHandleW(null());
    let class_name_w = wide(class_name);
    let icon = LoadIconW(null_mut(), IDI_APPLICATION);
    let class = WNDCLASSEXW {
        cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
        style: CS_HREDRAW | CS_VREDRAW,
        lpfnWndProc: window_proc,
        hInstance: instance,
        hIcon: icon,
        hCursor: LoadCursorW(null_mut(), IDC_ARROW),
        hbrBackground: GetStockObject(COLOR_WINDOWFRAME) as HBRUSH,
        lpszClassName: class_name_w.as_ptr(),
        cbClsExtra: 0,
        cbWndExtra: 0,
        lpszMenuName: null(),
        hIconSm: icon,
    };

    let result = RegisterClassExW(&class);
    if result == 0 {
        let error = GetLastError();
        if error != 1410 {
            return Err(last_error_message("nie udało się zarejestrować klasy okna"));
        }
    }
    Ok(())
}

unsafe fn window_state_mut<T>(hwnd: HWND, expected_class: &str) -> Option<&'static mut T> {
    let mut name = [0; 128];
    let length = GetClassNameW(hwnd, name.as_mut_ptr(), name.len() as i32);
    if length <= 0 || !name[..length as usize].iter().copied().eq(expected_class.encode_utf16()) {
        return None;
    }
    let ptr = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as *mut T;
    ptr.as_mut()
}

unsafe fn app_state_mut(hwnd: HWND) -> Option<&'static mut AppState> {
    window_state_mut(hwnd, MAIN_CLASS)
}

unsafe fn input_dialog_state_mut(hwnd: HWND) -> Option<&'static mut InputDialogState> {
    window_state_mut(hwnd, INPUT_DIALOG_CLASS)
}

unsafe fn search_dialog_state_mut(hwnd: HWND) -> Option<&'static mut SearchDialogState> {
    window_state_mut(hwnd, SEARCH_DIALOG_CLASS)
}

unsafe fn network_dialog_state_mut(hwnd: HWND) -> Option<&'static mut NetworkDialogState> {
    window_state_mut(hwnd, NETWORK_DIALOG_CLASS)
}

unsafe fn discovery_dialog_state_mut(hwnd: HWND) -> Option<&'static mut DiscoveryDialogState> {
    window_state_mut(hwnd, DISCOVERY_DIALOG_CLASS)
}

unsafe fn sftp_permissions_dialog_state_mut(
    hwnd: HWND,
) -> Option<&'static mut SftpPermissionsDialogState> {
    window_state_mut(hwnd, SFTP_PERMISSIONS_DIALOG_CLASS)
}

unsafe fn archive_create_dialog_state_mut(
    hwnd: HWND,
) -> Option<&'static mut ArchiveCreateDialogState> {
    window_state_mut(hwnd, ARCHIVE_CREATE_DIALOG_CLASS)
}

unsafe fn operation_prompt_state_mut(hwnd: HWND) -> Option<&'static mut OperationPromptState> {
    window_state_mut(hwnd, OPERATION_PROMPT_DIALOG_CLASS)
}

unsafe fn progress_dialog_state_mut(hwnd: HWND) -> Option<&'static mut ProgressDialogState> {
    window_state_mut(hwnd, PROGRESS_DIALOG_CLASS)
}

fn wide(text: &str) -> Vec<u16> {
    std::ffi::OsStr::new(text)
        .encode_wide()
        .chain(std::iter::once(0))
        .collect()
}

fn path_wide(path: &Path) -> Vec<u16> {
    path.as_os_str()
        .encode_wide()
        .chain(std::iter::once(0))
        .collect()
}

unsafe fn choose_file_dialog(owner: HWND, title: &str, initial: &str) -> Option<PathBuf> {
    let mut file_buffer = vec![0u16; 32768];
    let initial_path = initial.trim();
    if !initial_path.is_empty() {
        let existing = path_wide(Path::new(initial_path));
        let len = existing.len().saturating_sub(1).min(file_buffer.len() - 1);
        file_buffer[..len].copy_from_slice(&existing[..len]);
    }

    let filter = wide("Wszystkie pliki\0*.*\0\0");
    let title = wide(title);
    let initial_dir = Path::new(initial_path)
        .parent()
        .filter(|path| !path.as_os_str().is_empty())
        .map(path_wide);

    let mut dialog: OPENFILENAMEW = std::mem::zeroed();
    dialog.lStructSize = std::mem::size_of::<OPENFILENAMEW>() as u32;
    dialog.hwndOwner = owner;
    dialog.lpstrFilter = filter.as_ptr();
    dialog.lpstrFile = file_buffer.as_mut_ptr();
    dialog.nMaxFile = file_buffer.len() as u32;
    dialog.lpstrInitialDir = initial_dir
        .as_ref()
        .map(|value| value.as_ptr())
        .unwrap_or_else(null);
    dialog.lpstrTitle = title.as_ptr();
    dialog.Flags =
        OFN_EXPLORER | OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY | OFN_NOCHANGEDIR;

    if GetOpenFileNameW(&mut dialog) == 0 {
        return None;
    }

    let len = file_buffer
        .iter()
        .position(|ch| *ch == 0)
        .unwrap_or(file_buffer.len());
    if len == 0 {
        None
    } else {
        Some(PathBuf::from(String::from_utf16_lossy(&file_buffer[..len])))
    }
}

fn loword(value: u32) -> u16 {
    (value & 0xffff) as u16
}

fn hiword(value: u32) -> u16 {
    ((value >> 16) & 0xffff) as u16
}

fn ctrl_pressed() -> bool {
    unsafe { GetKeyState(VK_CONTROL as i32) < 0 }
}

fn shift_pressed() -> bool {
    unsafe { GetKeyState(VK_SHIFT as i32) < 0 }
}

fn panel_key_modifiers() -> Modifiers {
    Modifiers {
        control: ctrl_pressed(),
        shift: shift_pressed(),
        alt: unsafe { GetKeyState(i32::from(VK_MENU)) < 0 },
    }
}

fn left_alt_only() -> bool {
    unsafe { GetKeyState(i32::from(VK_LMENU)) < 0 && GetKeyState(i32::from(VK_RMENU)) >= 0 }
}

unsafe fn read_window_text(hwnd: HWND) -> String {
    let len = GetWindowTextLengthW(hwnd);
    if len <= 0 {
        return String::new();
    }

    let mut buffer = vec![0u16; len as usize + 1];
    let copied = GetWindowTextW(hwnd, buffer.as_mut_ptr(), buffer.len() as i32);
    String::from_utf16_lossy(&buffer[..copied as usize])
}

fn widestr_ptr_to_string(ptr: *const u16) -> String {
    if ptr.is_null() {
        return String::new();
    }
    let mut len = 0usize;
    unsafe {
        while *ptr.add(len) != 0 {
            len += 1;
        }
        String::from_utf16_lossy(std::slice::from_raw_parts(ptr, len))
    }
}

fn display_name(path: &Path) -> String {
    path.file_name()
        .map(|name| name.to_string_lossy().to_string())
        .unwrap_or_else(|| path.display().to_string())
}

fn summarize_targets(targets: &[PathBuf]) -> String {
    match targets {
        [] => "brak elementów".to_string(),
        [single] => display_name(single),
        many => format!(
            "{}, pierwszy: {}",
            pluralized_elements(many.len()),
            display_name(&many[0])
        ),
    }
}

fn transfer_confirmation(move_mode: bool, targets: &[PathBuf], destination: &str) -> String {
    let action = if move_mode { "Przenieś" } else { "Skopiuj" };
    let items = confirmation_items(targets);
    format!("{action} {items} do {destination}")
}

fn confirmation_items(targets: &[PathBuf]) -> String {
    match targets {
        [_, _, _] | [_, _] => targets.iter()
            .map(|path| display_name(path))
            .collect::<Vec<_>>()
            .join(", "),
        [single] => display_name(single),
        many => pluralized_elements(many.len()),
    }
}
fn last_error_message(prefix: &str) -> String {
    format!("{prefix}: {}", io::Error::last_os_error())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unfinished_transfers_say_what_was_done() {
        for (move_mode, canceled, done, skipped, failed, total, expected) in [
            (false, false, 5, 0, 0, 5, None),
            (false, true, 0, 0, 0, 5, Some("Anulowano")),
            (false, true, 4, 0, 0, 10, Some("Anulowano. Skopiowano 4 z 10")),
            (true, false, 3, 2, 0, 5, Some("Przeniesiono 3 z 5. Pominięto 2 elementy")),
            (false, false, 0, 1, 0, 1, Some("Pominięto 1 element")),
            (false, false, 0, 0, 0, 3, None),
            (false, false, 3, 0, 0, 10, Some("Przerwano przez błąd. Skopiowano 3 z 10")),
            (false, false, 3, 0, 2, 5, Some("Skopiowano 3 z 5. Z powodu błędu pominięto 2 elementy")),
        ] {
            assert_eq!(partial_transfer_summary(move_mode, canceled, done, skipped, failed, total).as_deref(), expected);
        }
    }

    #[test]
    fn sudo_folder_creation_reports_a_taken_name_without_failing() {
        assert_eq!(
            sudo_create_dir_command(Path::new("/srv/Nowy folder")),
            "if [ -e '/srv/Nowy folder' ] || [ -L '/srv/Nowy folder' ]; then echo amigafm-name-taken; else mkdir -- '/srv/Nowy folder'; fi",
        );
    }

    #[test]
    fn startup_checks_only_local_folders_before_the_window_exists() {
        let missing = |root: &str| Path::new(root).join("amigafm-brak-takiego-folderu");
        let available = |path: PathBuf| {
            panel_location_available_for_startup(&PanelLocation::Archive(ArchiveLocation::root(path.join("a.zip"))))
        };
        assert!(available(missing(r"\\serwer.invalid\udzial")));
        let system = std::env::var("SystemDrive").unwrap() + "\\";
        assert!(!is_network_path(Path::new(&system)));
        assert!(!available(missing(&system)));
        assert!(!is_network_path(Path::new(r"folder\plik")));
    }

    #[test]
    fn transfer_cursor_keeps_the_current_or_nearest_surviving_visible_entry() {
        let root = PathBuf::from(r"C:\Próba");
        let mut panel = PanelModel::new("Próba", PanelLocation::Filesystem(root.clone()), root.clone(), false).unwrap();
        panel.entries = ["A.txt", "B.txt", "C.txt"].into_iter().map(|name| {
            let mut item = PanelEntry::loading();
            item.kind = EntryKind::File;
            item.name = name.to_owned();
            item.path = Some(root.join(name));
            item
        }).collect();
        panel.filter.rebuild(&panel.entries);
        panel.selected = 1;

        assert_eq!(panel.preferred_path_after_removal(&HashSet::from([root.join("A.txt")])), Some(root.join("B.txt")));
        assert_eq!(panel.preferred_path_after_removal(&HashSet::from([root.join("B.txt")])), Some(root.join("C.txt")));
        assert_eq!(panel.preferred_path_after_removal(&HashSet::from([root.join("B.txt"), root.join("C.txt")])), Some(root.join("A.txt")));
    }

    #[test]
    fn old_profiles_turn_on_confirmation_for_permanent_deletion() {
        let older: ViewOptions = serde_json::from_str(r#"{"confirm_recycle":false}"#).unwrap();
        assert!(older.confirm_permanent_delete);
        assert!(!older.confirm_recycle);

        let customized: ViewOptions =
            serde_json::from_str(r#"{"confirm_recycle":true,"confirm_permanent_delete":false}"#).unwrap();
        assert!(!customized.confirm_permanent_delete);
        assert!(customized.confirm_recycle);
    }

    #[test]
    fn reordering_a_loaded_panel_keeps_the_parent_row_selection_and_marks() {
        let root = PathBuf::from(r"C:\Próba");
        let mut panel = PanelModel::new("Próba", PanelLocation::Filesystem(root.clone()), root.clone(), false).unwrap();
        let mut a = PanelEntry::loading();
        a.name = "A.zip".to_owned();
        a.path = Some(root.join(&a.name));
        a.kind = EntryKind::File;
        let mut b = a.clone();
        b.name = "B.txt".to_owned();
        b.path = Some(root.join(&b.name));
        panel.entries = vec![PanelEntry::parent(root), a, b];
        panel.selected = 1;
        panel.marked.insert(panel.entries[1].path.clone().unwrap());
        panel.resort_entries(PanelSort::default().cycle(SortBy::Extension));
        assert_eq!(panel.entries[0].kind, EntryKind::Parent);
        assert_eq!(panel.entries[1].name, "B.txt");
        let selected = panel.selected_entry().unwrap();
        assert_eq!(selected.name, "A.zip");
        assert!(panel.marked.contains(selected.path.as_ref().unwrap()));
    }

    #[test]
    fn transfer_prompt_names_the_selection_and_destination_before_confirmation() {
        let file = PathBuf::from(r"C:\Źródło\Notatka.md");
        let destination = r"D:\Projekt żółć\Cel";
        assert_eq!(
            transfer_confirmation(false, std::slice::from_ref(&file), destination),
            format!("Skopiuj Notatka.md do {destination}")
        );
        assert!(transfer_confirmation(true, &[file.clone(), PathBuf::from("Raport.txt")], destination)
            .starts_with(&format!("Przenieś Notatka.md, Raport.txt do {destination}")));
        assert!(transfer_confirmation(false, &[file.clone(), file.clone(), file.clone(), file], destination)
            .starts_with(&format!("Skopiuj 4 elementy do {destination}")));
    }

    #[test]
    fn file_marks_use_words_and_optional_channel_defaults() {
        let view = serde_json::from_str::<ViewOptions>("{}").unwrap();
        assert!(view.speak_mark_changes);
        assert!(!view.braille_mark_changes);
        let mut file = PanelEntry::loading();
        file.name = "Próba.txt".into();
        file.kind = EntryKind::File;
        assert_eq!(file.visual_label(true, view, None), "zaznaczone Próba.txt");
        assert_eq!(file.visual_label(false, view, None), "Próba.txt");
    }

    #[test]
    fn local_search_and_listing_respect_hidden_attributes_and_legacy_settings() {
        use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_HIDDEN, SetFileAttributesW};

        let settings: ViewOptions = serde_json::from_str(r#"{"show_size":true}"#).unwrap();
        assert!(!settings.show_hidden);
        assert!(!settings.open_pdf_text_in_preview);
        assert!(settings.announce_panel_switches && settings.show_size);
        let root = unique_temp_file_path("AmigaFmTests", "hidden-entries").unwrap();
        fs::create_dir(&root).unwrap();
        let hidden = root.join("ukryty folder");
        fs::create_dir(&hidden).unwrap();
        fs::write(hidden.join("Raport w ukrytym folderze.txt"), b"sample").unwrap();
        let hidden_file = root.join("Raport ukryty.txt");
        fs::write(&hidden_file, b"sample").unwrap();
        let visible_file = root.join("Raport jawny.txt");
        fs::write(&visible_file, b"sample").unwrap();
        for path in [&hidden, &hidden_file] {
            assert_ne!(unsafe { SetFileAttributesW(path_wide(path).as_ptr(), FILE_ATTRIBUTE_HIDDEN) }, 0);
        }
        let canceled = AtomicBool::new(false);
        let search = wide_search::SearchDefinition {
            pattern: "Raport*".to_string(), roots: vec![root.clone()], recursive: true,
        };
        let query = search_pattern::Pattern::filename(&search.pattern).unwrap();
        let listed = read_filesystem_entries(&root, false, &canceled).unwrap();
        assert_eq!(listed.len(), 1);
        assert_eq!(listed[0].path.as_ref(), Some(&visible_file));
        let searched = search.scan(&query, false, &canceled).0;
        assert_eq!(searched.len(), 1);
        assert_eq!(searched[0].path.as_ref(), Some(&visible_file));
        assert_eq!(search.scan(&query, true, &canceled).0.len(), 3);
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn sftp_permission_boxes_and_the_typed_mode_describe_the_same_rights() {
        let boxes = |mode: &str| permissions_in_mode(mode).map(u8::from);
        assert_eq!(boxes("644"), [1, 1, 0, 1, 0, 0, 1, 0, 0]);
        assert_eq!(boxes("4755"), [1, 1, 1, 1, 0, 1, 1, 0, 1]);
        for partial in ["", "64", "9", "000"] {
            assert_eq!(boxes(partial), [0; 9], "{partial}");
        }
        for mode in ["0644", "4755", "0020"] {
            assert_eq!(mode_for_permissions(permissions_in_mode(mode), mode), mode);
        }
        let mut permissions = permissions_in_mode("4755");
        permissions[4] = true;
        assert_eq!(mode_for_permissions(permissions, "4755"), "4775");
        assert_eq!(mode_for_permissions([false; 9], "644"), "");
    }

    #[test]
    fn creating_an_archive_refuses_taken_names_and_unclear_passwords() {
        let dir = tempfile::tempdir().unwrap();
        let output = dir.path().join("Projekt.7z");
        assert_eq!(archive_name_error(&output, true), None);
        fs::write(dir.path().join("Projekt.7z.001"), b"").unwrap();
        assert_eq!(archive_name_error(&output, false), None);
        assert!(archive_name_error(&output, true).unwrap().contains("Projekt.7z.001"));
        fs::write(&output, b"").unwrap();
        assert!(archive_name_error(&output, false).unwrap().contains("Projekt.7z jest zajęta"));
        assert!(archive_password_error(true, false).is_some() && archive_password_error(false, true).is_some());
        assert!(archive_password_error(true, true).is_none() && archive_password_error(false, false).is_none());
    }

    #[test]
    fn enter_presses_the_focused_button_and_otherwise_the_default_one() {
        use windows_sys::Win32::UI::WindowsAndMessaging::{BS_AUTOCHECKBOX, BS_DEFPUSHBUTTON, BS_PUSHBUTTON};
        unsafe {
            let parent = CreateWindowExW(0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 100, 100,
                null_mut(), null_mut(), GetModuleHandleW(null()), null());
            let child = |class: &str, style: i32, id: usize| CreateWindowExW(0, wide(class).as_ptr(), null(),
                WS_CHILD | style as u32, 0, 0, 10, 10, parent, id as _, GetModuleHandleW(null()), null());
            for (class, style, id, expected) in [
                ("BUTTON", BS_DEFPUSHBUTTON, 11, 11), ("BUTTON", BS_PUSHBUTTON, 12, 12),
                ("BUTTON", BS_AUTOCHECKBOX, 13, 11), ("EDIT", 0, 14, 11), ("LISTBOX", 0, 15, 11),
            ] {
                let control = child(class, style, id);
                assert!(!control.is_null());
                assert_eq!(command_for_enter(control, 11), expected, "{class} {id}");
            }
            DestroyWindow(parent);
        }
    }

    #[test]
    fn search_checkbox_controls_native_dialog_submission() {
        unsafe {
            register_class(SEARCH_DIALOG_CLASS, Some(search_dialog_proc)).unwrap();
            for (toggle, command) in [(false, ID_DIALOG_SEARCH_LOCAL), (true, ID_DIALOG_SEARCH_LOCAL),
                (true, ID_DIALOG_SEARCH_SCOPE), (true, ID_DIALOG_SEARCH_HISTORY)] {
                let mut state = SearchDialogState {
                    recursive: true,
                    initial: "*.txt".into(),
                    ..Default::default()
                };
                let window = CreateWindowExW(0, wide(SEARCH_DIALOG_CLASS).as_ptr(), wide("Test").as_ptr(),
                    WS_CAPTION, 0, 0, 552, 300, null_mut(), null_mut(), GetModuleHandleW(null()),
                    (&mut state as *mut SearchDialogState).cast());
                assert!(!window.is_null());
                assert!(is_button_checked(state.recursive_hwnd));
                if toggle {
                    SendMessageW(state.recursive_hwnd, windows_sys::Win32::UI::WindowsAndMessaging::BM_CLICK, 0, 0);
                }
                assert!(!state.done);
                SendMessageW(window, WM_COMMAND, command as WPARAM, 0);
                assert!(state.done);
                assert_eq!(state.recursive, !toggle);
                match (command, state.result) {
                    (ID_DIALOG_SEARCH_LOCAL, Some(SearchDialogResult::Search { pattern, recursive })) => {
                        assert_eq!(pattern, "*.txt");
                        assert_eq!(recursive, !toggle);
                    }
                    (ID_DIALOG_SEARCH_SCOPE, Some(SearchDialogResult::ChangeScope(pattern)))
                    | (ID_DIALOG_SEARCH_HISTORY, Some(SearchDialogResult::ShowHistory(pattern))) => assert_eq!(pattern, "*.txt"),
                    _ => panic!("Nieprawidłowy wynik dialogu wyszukiwania"),
                }
            }
        }
    }

    #[test]
    fn locations_list_puts_drives_before_a_single_favorites_entry() {
        let entries = read_drive_entries();
        assert!(entries[..entries.len() - 3].iter().all(|entry| entry.kind == EntryKind::Drive));
        let partitions = &entries[entries.len() - 3];
        assert_eq!(partitions.kind, EntryKind::Partitions);
        assert!(partitions.path.is_none() && !partitions.is_markable());
        assert_eq!(entries[entries.len() - 2].kind, EntryKind::NetworkPlaceholder);
        assert_eq!(entries.last().unwrap().kind, EntryKind::FavoritesRoot);
    }

    #[test]
    fn enter_leaves_installers_and_help_files_to_windows() {
        for name in ["Program.msi", "Program.MSP", "Pomoc.chm", "Aplikacja.msix", "Aplikacja.appxbundle"] {
            assert!(is_archive_file_path(Path::new(name)) && !enter_opens_archive(Path::new(name)), "{name}");
        }
        for name in ["Paczka.zip", "Obraz.iso", "Biblioteka.jar", "Kopia.tar.gz", "Paczka.7z.001"] {
            assert!(enter_opens_archive(Path::new(name)), "{name}");
        }
        assert!(!enter_opens_archive(Path::new("Program.exe")));
    }

    #[test]
    fn checksum_output_protects_selected_files_and_checks_the_approved_destination() {
        let directory = unique_temp_file_path("AmigaFmTests", "checksum-output").unwrap();
        fs::create_dir(&directory).unwrap();
        let first = directory.join("Materiały żółć.txt");
        let current = directory.join("checksums.sha256");
        let alternative = directory.join("inne sumy.sha256");
        fs::write(&first, b"sample").unwrap();
        fs::write(&current, b"previous contents").unwrap();
        let cancel = AtomicBool::new(false);
        let targets = [first.clone(), current.clone()];
        let existing = || transfer_io::LocalPathState::regular_file(&current).unwrap();

        assert!(checksum_output_in_sources(&current, std::slice::from_ref(&directory)).unwrap());
        assert!(create_sha256_file(&targets, &current, existing(), &cancel).is_err());
        assert_eq!(fs::read(&current).unwrap(), b"previous contents");
        create_sha256_file(&targets, &alternative, None, &cancel).unwrap();
        verify_sha256_file(&alternative, &cancel).unwrap();

        let previous = existing();
        fs::write(&current, b"a different version created while the prompt was open").unwrap();
        assert!(create_sha256_file(&[first.clone()], &current, previous, &cancel).is_err());
        assert_eq!(fs::read(&current).unwrap(), b"a different version created while the prompt was open");
        create_sha256_file(&[first], &current, existing(), &cancel).unwrap();
        verify_sha256_file(&current, &cancel).unwrap();
        assert_eq!(fs::read_dir(&directory).unwrap().count(), 3);
        fs::remove_dir_all(directory).unwrap();
    }

    #[test]
    fn checksum_verification_names_the_first_changed_files() {
        let directory = tempfile::tempdir().unwrap();
        let files: Vec<_> = (1..=7).map(|index| directory.path().join(format!("{index}.txt"))).collect();
        for file in &files { fs::write(file, b"sample").unwrap(); }
        let sums = directory.path().join("checksums.sha256");
        let cancel = AtomicBool::new(false);
        create_sha256_file(&files, &sums, None, &cancel).unwrap();
        fs::write(&files[1], b"changed").unwrap();
        let message = || verify_sha256_file(&sums, &cancel).err().unwrap().to_string();
        assert_eq!(message(), "Suma kontrolna jest niezgodna: 2.txt");
        for file in &files { fs::write(file, b"changed").unwrap(); }
        assert_eq!(message(), "Suma kontrolna jest niezgodna: 1.txt, 2.txt, 3.txt, 4.txt, 5.txt i jeszcze 2");
    }

    #[test]
    fn canceled_checksum_work_stops_inside_a_file_and_is_not_reported_as_correct() {
        let directory = unique_temp_file_path("AmigaFmTests", "checksum-cancel").unwrap();
        fs::create_dir(&directory).unwrap();
        let file = directory.join("Nagranie.bin");
        let sums = directory.join("Nagranie.bin.sha256");
        fs::write(&file, b"sample").unwrap();
        create_sha256_file(&[file.clone()], &sums, None, &AtomicBool::new(false)).unwrap();

        let canceled = AtomicBool::new(true);
        let interrupted = |result: io::Result<()>| assert!(is_canceled_io_error(&result.unwrap_err()));
        interrupted(compute_sha256(&file, &mut [0; 4], &canceled).map(|_| ()));
        interrupted(verify_sha256_file(&sums, &canceled).map(|_| ()));
        interrupted(collect_checksum_files(&directory, &mut Vec::new(), &canceled));
        assert_eq!(
            compute_sha256(&file, &mut [0; 4], &AtomicBool::new(false)).unwrap(),
            "af2bdbe1aa9b6ec1e2ade1d694f41fc71a831d0268e9891562113d8a62add1bf",
        );
        fs::remove_dir_all(directory).unwrap();
    }

    #[test]
    fn joining_archive_parts_preserves_sources_and_publishes_only_the_complete_result() {
        let directory = unique_temp_file_path("AmigaFmTests", "join-parts").unwrap();
        fs::create_dir(&directory).unwrap();
        let first = directory.join("Materiały.zip.001");
        let second = directory.join("Materiały.zip.002");
        let output = directory.join("Materiały.zip");
        fs::write(&first, b"first").unwrap();
        let parts = [first.clone(), second.clone()];
        let canceled = AtomicBool::new(false);

        assert_eq!(join_split_files(&parts, &first, &canceled).unwrap_err().kind(), io::ErrorKind::AlreadyExists);
        assert_eq!(join_split_files(&parts, &output, &canceled).unwrap_err().kind(), io::ErrorKind::NotFound);
        assert!(!output.exists());

        fs::write(&second, b"second").unwrap();
        canceled.store(true, Ordering::Relaxed);
        assert_eq!(join_split_files(&parts, &output, &canceled).unwrap_err().kind(), io::ErrorKind::Interrupted);
        assert!(!output.exists());
        canceled.store(false, Ordering::Relaxed);
        join_split_files(&parts, &output, &canceled).unwrap();
        assert_eq!(fs::read(&output).unwrap(), b"firstsecond");
        assert_eq!(join_split_files(&parts, &output, &canceled).unwrap_err().kind(), io::ErrorKind::AlreadyExists);
        assert_eq!(fs::read(&output).unwrap(), b"firstsecond");
        assert_eq!(fs::read(&first).unwrap(), b"first");
        assert_eq!(fs::read(&second).unwrap(), b"second");
        assert_eq!(fs::read_dir(&directory).unwrap().count(), 3);
        fs::remove_dir_all(directory).unwrap();
    }

    #[test]
    fn archive_creation_validates_the_source_type_and_encryption() {
        for format in [ArchiveFormat::Gzip, ArchiveFormat::Bzip2, ArchiveFormat::Xz] {
            assert!(archive_create_option_error(format, false, false).is_some());
            assert!(archive_create_option_error(format, true, true).is_some());
            assert_eq!(archive_create_option_error(format, true, false), None);
        }
        assert_eq!(
            archive_create_option_error(ArchiveFormat::TarGz, false, false),
            None
        );
        assert!(archive_create_option_error(ArchiveFormat::TarGz, false, true).is_some());
        assert_eq!(
            archive_create_option_error(ArchiveFormat::SevenZip, false, true),
            None
        );
        assert_eq!(
            archive_create_option_error(ArchiveFormat::Zip, false, true),
            None
        );
    }

    #[test]
    fn archive_entry_recognizes_directory_attributes_in_seven_zip() {
        assert!(archive_entry_is_directory(None, Some("D")));
        assert!(archive_entry_is_directory(None, Some("D_ drwxr-xr-x")));
        assert!(archive_entry_is_directory(Some("+"), None));
        assert!(!archive_entry_is_directory(Some("-"), Some("D")));
        assert!(!archive_entry_is_directory(None, Some("A_ -rw-r--r--")));
        assert!(!archive_entry_is_directory(None, None));
    }

    #[test]
    fn unnamed_compressed_stream_recovers_the_filename_used_by_seven_zip() {
        let bzip2 = "Type = bzip2\r\n\r\n----------\r\nSize = \r\nPacked Size = \r\n";
        let xz = "Type = xz\n\n----------\nSize = 26\nPacked Size = 80\n";
        assert_eq!(unnamed_archive_size(bzip2), Some(None));
        assert_eq!(unnamed_archive_size(xz), Some(Some(26)));
        assert_eq!(unnamed_archive_size(&xz.replace("Type = xz", "Type = tar")), None);

        let columns = "                    .....                            ";
        let row = format!("{columns}Próba bzip2.txt\r\n");
        assert_eq!(unnamed_archive_path(&row), Some(PathBuf::from("Próba bzip2.txt")));
        assert_eq!(unnamed_archive_path(&format!("{columns}..\\inny.txt\n")), None);
        assert_eq!(unnamed_archive_path(&format!("{row}{row}")), None);
    }

    #[test]
    fn deletion_helper_reports_successful_items_even_when_a_later_file_is_locked() {
        use std::os::windows::fs::OpenOptionsExt;
        use windows_sys::Win32::Storage::FileSystem::{FILE_SHARE_READ, FILE_SHARE_WRITE};

        let root = unique_temp_file_path("AmigaFmTests", "partial-permanent-delete").unwrap();
        fs::create_dir(&root).unwrap();
        let first = root.join("Do usunięcia.txt");
        let locked = root.join("W użyciu.txt");
        fs::write(&first, b"pierwszy").unwrap();
        fs::write(&locked, b"zachowaj").unwrap();
        let handle = fs::OpenOptions::new().read(true).share_mode(FILE_SHARE_READ | FILE_SHARE_WRITE)
            .open(&locked).unwrap();
        let mut deleted = PermanentDeletion::default();
        let last = root.join("Ostatni.txt");
        fs::write(&last, b"ostatni").unwrap();
        let operation = ElevatedLocalOperation::DeleteTargets { targets: vec![first.clone(), locked.clone(), last.clone()] };
        let error = execute_elevated_local_operation(operation, &mut deleted, &mut Vec::new()).unwrap_err();
        assert!(error.to_string().starts_with("W użyciu.txt. Plik jest używany."));
        assert_eq!(deleted.removed, HashSet::from([first.clone(), last.clone()]));
        assert!(deleted.changed && !deleted.uncertain);
        assert!(!first.exists() && !last.exists());
        assert_eq!(fs::read(&locked).unwrap(), b"zachowaj");
        drop(handle);
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn permanent_deletion_removes_a_junction_without_entering_it() {
        let root = unique_temp_file_path("AmigaFmTests", "delete-junction").unwrap();
        let outside = root.join("Poza usuwanym");
        let folder = root.join("Usuwany");
        fs::create_dir_all(&outside).unwrap();
        fs::create_dir_all(folder.join("Podfolder")).unwrap();
        fs::write(outside.join("Zachowaj.txt"), b"zachowaj").unwrap();
        fs::write(folder.join("Plik.txt"), b"1").unwrap();
        fs::write(folder.join("Podfolder").join("Plik.txt"), b"22").unwrap();
        let linked = Command::new("cmd").args(["/d", "/c", "mklink", "/J"])
            .arg(folder.join("Powiązanie")).arg(&outside).output().unwrap();
        assert!(linked.status.success());
        let (sender, _events) = mpsc::channel();
        let (_answers, replies) = mpsc::channel();
        let mut progress = ProgressReporter::new(
            sender, null_mut(), Arc::new(AtomicBool::new(false)), "test", ItemCounts::default(), replies,
        );
        let mut deleted = PermanentDeletion::default();
        assert!(delete_local_path(&folder, &mut Some(&mut progress), &mut deleted).unwrap() == OperationResult::Done);
        assert!(deleted.changed && !folder.exists());
        assert_eq!((progress.processed.files, progress.processed.directories, progress.processed.bytes), (3, 2, 3));
        assert_eq!(fs::read(outside.join("Zachowaj.txt")).unwrap(), b"zachowaj");
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn permanent_deletion_removes_read_only_folders_and_links() {
        use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_READONLY, SetFileAttributesW};

        let root = unique_temp_file_path("AmigaFmTests", "delete-read-only").unwrap();
        let outside = root.join("Poza usuwanym");
        let folder = root.join("Usuwany");
        let inner = folder.join("Podfolder");
        let link = folder.join("Powiązanie");
        fs::create_dir_all(&outside).unwrap();
        fs::create_dir_all(&inner).unwrap();
        fs::write(outside.join("Zachowaj.txt"), b"zachowaj").unwrap();
        fs::write(inner.join("Plik.txt"), b"1").unwrap();
        let linked = Command::new("cmd").args(["/d", "/c", "mklink", "/J"]).arg(&link).arg(&outside)
            .creation_flags(CREATE_NO_WINDOW_FLAG).output().unwrap();
        assert!(linked.status.success());
        for path in [&outside, &inner, &link, &folder] {
            assert_ne!(unsafe { SetFileAttributesW(path_wide(path).as_ptr(), FILE_ATTRIBUTE_READONLY) }, 0);
        }
        delete_local_path(&folder, &mut None, &mut PermanentDeletion::default()).unwrap();
        assert!(!folder.exists());
        assert_eq!(fs::read(outside.join("Zachowaj.txt")).unwrap(), b"zachowaj");
        assert_ne!(fs::symlink_metadata(&outside).unwrap().file_attributes() & FILE_ATTRIBUTE_READONLY, 0);

        // A folder that cannot be removed keeps its attribute.
        let occupied = root.join("Zajęty");
        fs::create_dir(&occupied).unwrap();
        fs::write(occupied.join("Plik.txt"), b"1").unwrap();
        assert_ne!(unsafe { SetFileAttributesW(path_wide(&occupied).as_ptr(), FILE_ATTRIBUTE_READONLY) }, 0);
        assert!(remove_empty_local_dir(&occupied, &fs::symlink_metadata(&occupied).unwrap()).is_err());
        assert!(occupied.join("Plik.txt").exists());
        assert_ne!(fs::symlink_metadata(&occupied).unwrap().file_attributes() & FILE_ATTRIBUTE_READONLY, 0);
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn remote_removal_distinguishes_denial_from_an_unconfirmed_write() {
        let mut deleted = PermanentDeletion::default();
        assert!(track_remote_removal(Err(io::ErrorKind::PermissionDenied.into()), &mut deleted).is_err());
        assert!(!deleted.changed && !deleted.uncertain);
        assert!(track_remote_removal(Err(io::ErrorKind::NotFound.into()), &mut deleted).is_ok());
        assert!(!deleted.changed && !deleted.uncertain);
        assert!(track_remote_removal(Err(io::ErrorKind::TimedOut.into()), &mut deleted).is_err());
        assert!(!deleted.changed && deleted.uncertain);
        assert!(track_remote_removal(Ok(()), &mut deleted).is_ok());
        assert!(deleted.changed);
    }

    #[test]
    fn discovery_results_window_has_its_native_title() {
        use windows_sys::Win32::System::Threading::GetCurrentThreadId;
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_ESCAPE;
        use windows_sys::Win32::UI::WindowsAndMessaging::{EnumThreadWindows, PostThreadMessageW, WM_QUIT};

        unsafe extern "system" fn visible_window(hwnd: HWND, result: LPARAM) -> i32 {
            if IsWindowVisible(hwnd) == 0 {
                return 1;
            }
            *(result as *mut HWND) = hwnd;
            0
        }

        let (ready, launched) = mpsc::channel();
        let dialog = thread::spawn(move || unsafe {
            register_class(DISCOVERY_DIALOG_CLASS, Some(discovery_dialog_proc)).unwrap();
            ready.send(GetCurrentThreadId()).unwrap();
            show_discovery_dialog(null_mut(), vec![DiscoveredServer {
                host: "127.0.0.1".to_owned(),
                resolved_name: Some("Serwer próbny".to_owned()),
                protocol: NetworkProtocol::Sftp,
                default_directory: "/".to_owned(),
                detail: None,
            }], None).is_none()
        });
        let id = launched.recv().unwrap();
        let mut hwnd: HWND = null_mut();
        let deadline = Instant::now() + Duration::from_secs(5);
        unsafe {
            while hwnd.is_null() && !dialog.is_finished() && Instant::now() < deadline {
                EnumThreadWindows(id, Some(visible_window), (&mut hwnd as *mut HWND) as LPARAM);
                if hwnd.is_null() {
                    thread::sleep(Duration::from_millis(10));
                }
            }
            if hwnd.is_null() {
                PostThreadMessageW(id, WM_QUIT, 0, 0);
                let _ = dialog.join();
                panic!("Nie otwarto okna wyników wykrywania");
            }
            let caption = read_window_text(hwnd);
            PostMessageW(hwnd, WM_KEYDOWN, VK_ESCAPE.into(), 0);
            assert!(dialog.join().unwrap());
            assert_eq!(caption, "Wyszukiwanie serwerów");
        }
    }

    #[test]
    fn panicking_operation_leaves_a_progress_window_that_can_be_closed() {
        unsafe {
            let _ = register_class(PROGRESS_DIALOG_CLASS, Some(progress_dialog_proc));
            let outcome = run_progress_dialog(
                null_mut(), "Operacja próbna", vec!["Praca".to_owned()], None, ProgressDialogOptions::default(),
                |hwnd, sender, _, _| {
                    let window = hwnd as usize;
                    // Closing is ignored while the operation runs. Finish it after a deadline
                    // so that a missing report fails the test instead of blocking it.
                    thread::spawn(move || {
                        let deadline = Instant::now() + Duration::from_secs(5);
                        while PostMessageW(window as HWND, WM_CLOSE, 0, 0) != 0 {
                            if Instant::now() > deadline {
                                let _ = sender.send(ProgressEvent::Finished {
                                    lines: Vec::new(), speech: String::new(), outcome: WorkerOutcome::Canceled,
                                });
                                PostMessageW(window as HWND, WM_PROGRESS_EVENT, 0, 0);
                            }
                            thread::sleep(Duration::from_millis(20));
                        }
                    });
                    panic!("worker failure requested by the test");
                },
            );
            assert!(matches!(outcome, Ok(WorkerOutcome::Error(message)) if message == "Nie udało się dokończyć operacji"));
        }
    }

    #[test]
    fn server_operation_keeps_its_error_and_asks_nothing_more_after_cancellation() {
        use windows_sys::Win32::System::Threading::GetCurrentThreadId;
        use windows_sys::Win32::UI::WindowsAndMessaging::EnumThreadWindows;

        unsafe extern "system" fn close_window(hwnd: HWND, _: LPARAM) -> i32 {
            PostMessageW(hwnd, WM_CLOSE, 0, 0);
            1
        }

        unsafe {
            let _ = register_class(PROGRESS_DIALOG_CLASS, Some(progress_dialog_proc));
            let nvda = NvdaController::silent();
            let window_thread = GetCurrentThreadId();
            for (cancel_first, expected) in [
                (false, io::ErrorKind::PermissionDenied),
                (true, io::ErrorKind::Interrupted),
            ] {
                let result = run_server_worker(null_mut(), "Próba", Vec::new(), &nvda, move |cancel| {
                    let deadline = Instant::now() + Duration::from_secs(5);
                    while cancel_first && !cancel.load(Ordering::Relaxed) && Instant::now() < deadline {
                        EnumThreadWindows(window_thread, Some(close_window), 0);
                        thread::sleep(Duration::from_millis(10));
                    }
                    Err(io::ErrorKind::PermissionDenied.into())
                });
                assert_eq!(result.unwrap_err().kind(), expected);
            }
        }
    }

    #[test]
    fn window_state_access_rejects_an_unrelated_window_class() {
        unsafe {
            let window = CreateWindowExW(
                0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 1, 1,
                null_mut(), null_mut(), GetModuleHandleW(null()), null(),
            );
            assert!(!window.is_null());
            let mut sentinel = 42u32;
            SetWindowLongPtrW(window, GWLP_USERDATA, (&mut sentinel as *mut u32) as isize);
            let mut class = [0; 128];
            let length = GetClassNameW(window, class.as_mut_ptr(), class.len() as i32);
            assert!(length > 0);
            let name = String::from_utf16_lossy(&class[..length as usize]);
            assert_eq!(window_state_mut::<u32>(window, &name).copied(), Some(42));
            assert!(app_state_mut(window).is_none());
            assert!(operation_prompt_state_mut(window).is_none());
            DestroyWindow(window);
        }
    }

    #[test]
    fn http_listing_keeps_spaces_and_reads_size() {
        let body = r#"<html><body><pre><a href="cos tam.mp3">cos tam.mp3</a> 30-Apr-2026 16:02      3M</pre></body></html>"#;
        let current_url = Url::parse("https://example.com/pliki/").unwrap();
        let entries = parse_http_directory_listing(body, &current_url, &current_url).unwrap();

        assert_eq!(entries.len(), 1);
        assert_eq!(entries[0].path, PathBuf::from("/cos tam.mp3"));
        assert_eq!(entries[0].metadata.size, 3 * 1024 * 1024);
    }

    #[test]
    fn http_listing_decodes_percent_encoded_names() {
        let body = r#"<pre><a href="Mr%20Gracz%20-%20test.mp3">Mr Gracz - test.mp3</a> 30-Apr-2026 16:02      12K</pre>"#;
        let current_url = Url::parse("https://example.com/pliki/").unwrap();
        let entries = parse_http_directory_listing(body, &current_url, &current_url).unwrap();

        assert_eq!(entries.len(), 1);
        assert_eq!(entries[0].path, PathBuf::from("/Mr Gracz - test.mp3"));
        assert_eq!(entries[0].metadata.size, 12 * 1024);
    }

    #[test]
    fn http_table_listing_reads_decimal_comma_size() {
        let body = r#"<table><tr><td> <a href="nvda.exe"><img src="/~img44" /> nvda.exe</a><td align=right>20,23 MB<td align=right>2023-11-03 20:34:08<td align=right>0</table>"#;
        let current_url = Url::parse("http://superfon.myftp.org:9080/").unwrap();
        let entries = parse_http_directory_listing(body, &current_url, &current_url).unwrap();

        assert_eq!(entries.len(), 1);
        assert_eq!(entries[0].path, PathBuf::from("/nvda.exe"));
        assert_eq!(entries[0].metadata.size, 21_212_692);
    }

    #[test]
    fn http_path_encoding_uses_percent_twenty_for_spaces() {
        assert_eq!(
            encode_uri_path("katalog/cos tam.mp3"),
            "katalog/cos%20tam.mp3"
        );
    }

    #[test]
    fn webdav_names_are_decoded_once_relative_to_the_resource() {
        let session = HttpSession::new(NetworkResource {
            protocol: NetworkProtocol::WebDav,
            host: "https://example.com/dav%20root".to_owned(),
            anonymous: true,
            ..Default::default()
        }).unwrap();
        let encoded = "/dav%20root/%C5%BB%C3%B3%C5%82%C4%87%20%2520%20%23.txt";
        let path = webdav_listed_path(&session.base_url, Path::new(encoded)).unwrap();
        assert_eq!(remote_shell_path(&path), "/Żółć %20 #.txt");
        assert_eq!(session.url_for_path(&path, false).unwrap().path(), encoded);
        assert_eq!(remote_shell_path(&encoded_webdav_path(&path)), "/%C5%BB%C3%B3%C5%82%C4%87%20%2520%20%23.txt");
        assert_eq!(webdav_listed_path(&session.base_url, Path::new(&format!("https://example.com{encoded}"))).unwrap(), path);
        for invalid in ["/outside/file.txt", "/dav%20root/a%2Fb", "/dav%20root/a%5Cb", "https://other.invalid/dav%20root/a"] {
            assert!(webdav_listed_path(&session.base_url, Path::new(invalid)).is_err(), "{invalid}");
        }
    }

    #[test]
    fn webdav_restores_legacy_encoded_favorites_and_panels_without_decoding_new_saves() {
        for already_decoded in [false, true] {
            let path = if already_decoded { "/Żółć %20" } else { "/%C5%BB%C3%B3%C5%82%C4%87%20%2520" };
            let profile = serde_json::json!({"protocol": "WebDav", "host": "https://example.com", "profile_id": "webdav"});
            let favorite = serde_json::json!({"kind": "folder", "path": path, "profile_id": "webdav"});
            let settings: PersistedAppSettings = serde_json::from_value(serde_json::json!({
                "network_resources": [profile],
                "webdav_paths_decoded": already_decoded,
                "left_panel_location": {"type": "remote", "resource": profile, "path": path},
                "favorite_options": {
                    "remote": [favorite],
                    "shortcuts": [null, favorite, null, null, null, null, null, null, null, null],
                    "aliases": [{"favorite": favorite, "label": "Moje pliki"}]
                }
            })).unwrap();
            let settings = settings.into_runtime();
            let Some(PanelLocation::Remote(location)) = &settings.left_panel_location else {
                panic!("expected a WebDAV panel");
            };
            assert_eq!(remote_shell_path(&location.path), "/Żółć %20");
            let favorite = settings.favorites.assigned_to(1).unwrap();
            assert_eq!(remote_shell_path(&favorite.path), "/Żółć %20");
            assert_eq!(settings.favorites.label(favorite), "Moje pliki");

            let wire = serde_json::to_value(persist_app_settings(&settings).unwrap()).unwrap();
            let expected = "/%C5%BB%C3%B3%C5%82%C4%87%20%2520";
            assert!(wire.get("webdav_paths_decoded").is_none());
            assert_eq!(wire["left_panel_location"]["path"], expected);
            assert_eq!(wire["favorite_options"]["shortcuts"][1]["path"], expected);
            assert_eq!(wire["favorite_options"]["remote"][0]["path"], expected);
            assert_eq!(wire["favorite_options"]["aliases"][0]["favorite"]["path"], expected);
            let restored = serde_json::from_value::<PersistedAppSettings>(wire).unwrap().into_runtime();
            let favorite = restored.favorites.assigned_to(1).unwrap();
            assert_eq!(remote_shell_path(&favorite.path), "/Żółć %20");
        }
    }

    #[test]
    fn http_session_builds_encoded_file_url() {
        let resource = NetworkResource {
            protocol: NetworkProtocol::Https,
            host: "example.com/pliki".to_string(),
            anonymous: true,
            ..Default::default()
        };
        let session = HttpSession::new(resource).unwrap();
        let url = session
            .url_for_path(Path::new("/cos tam.mp3"), false)
            .unwrap();

        assert_eq!(url.as_str(), "https://example.com/pliki/cos%20tam.mp3");
    }

    #[test]
    fn http_media_is_downloaded_instead_of_opened_as_system_stream() {
        let resource = NetworkResource {
            protocol: NetworkProtocol::Https,
            host: "example.com/pliki".to_string(),
            anonymous: true,
            ..Default::default()
        };

        assert!(remote_media_stream_target(&resource, Path::new("/cos tam.mp3")).is_none());
    }

    #[test]
    fn http_media_preview_streams_with_encoded_url() {
        let resource = NetworkResource {
            protocol: NetworkProtocol::Https,
            host: "example.com/pliki".to_string(),
            anonymous: true,
            ..Default::default()
        };

        assert_eq!(
            remote_media_preview_stream_target(&resource, Path::new("/cos tam.mp3")).as_deref(),
            Some("https://example.com/pliki/cos%20tam.mp3")
        );
    }

    #[test]
    fn private_http_media_preview_falls_back_to_download() {
        let resource = NetworkResource {
            protocol: NetworkProtocol::Https,
            host: "example.com/pliki".to_string(),
            username: "user".to_string(),
            password: "secret".to_string(),
            anonymous: false,
            ..Default::default()
        };

        assert!(remote_media_preview_stream_target(&resource, Path::new("/cos tam.mp3")).is_none());
    }

    #[test]
    fn polish_operation_not_permitted_triggers_sftp_retry() {
        let error = io::Error::other("chown: operacja nie dozwolona");

        assert!(is_sftp_retry_error(&error));
    }
}

#[cfg(test)]
#[test]
#[ignore = "Tworzy i zamyka okna wyłącznie na oddzielnym pulpicie testowym"]
fn rename_edit_keeps_name_on_type_tab_escape_and_reopen() {
    use std::{thread, time::Duration};
    use windows_sys::Win32::System::StationsAndDesktops::{
        CloseDesktop, CreateDesktopW, SetThreadDesktop, DESKTOP_CREATEMENU,
        DESKTOP_CREATEWINDOW, DESKTOP_READOBJECTS, DESKTOP_WRITEOBJECTS,
    };
    use windows_sys::Win32::UI::Controls::EM_GETSEL;
    use windows_sys::Win32::UI::WindowsAndMessaging::{
        GUITHREADINFO, GetGUIThreadInfo, GetLastActivePopup, GetWindowThreadProcessId,
        GetDlgItem, IsWindow, IsWindowVisible,
    };
    unsafe {
        let desktop = CreateDesktopW(
            wide(&format!("AmigaRename{}", std::process::id())).as_ptr(),
            null(), null(), 0, DESKTOP_CREATEWINDOW | DESKTOP_CREATEMENU
                | DESKTOP_READOBJECTS | DESKTOP_WRITEOBJECTS, null(),
        );
        assert!(!desktop.is_null());
        let id = desktop as usize;
        let result = thread::spawn(move || {
            assert_ne!(SetThreadDesktop(id as _), 0);
            register_class(INPUT_DIALOG_CLASS, Some(input_dialog_proc)).unwrap();
            let owner = CreateWindowExW(
                0, wide("STATIC").as_ptr(), wide("Test").as_ptr(), WS_OVERLAPPEDWINDOW,
                0, 0, 400, 200, null_mut(), null_mut(), GetModuleHandleW(null()), null_mut(),
            );
            assert!(!owner.is_null());
            ShowWindow(owner, SW_SHOW);
            SetFocus(owner);
            for (name, accept) in [
                ("Łódź – próba.2026.mp3", false),
                ("Łódź – próba.2026.mp3", true),
                ("Folder z kropką.2026", true),
                (".txt", true),
            ] {
                let root = owner as usize;
                let keys = thread::spawn(move || {
                    assert_ne!(SetThreadDesktop(id as _), 0);
                    let wait = || thread::sleep(Duration::from_millis(40));
                    for _ in 0..100 {
                        wait();
                        let h = GetLastActivePopup(root as HWND);
                        if h.is_null() || h == root as HWND || IsWindowVisible(h) == 0 { continue; }
                        let edit = GetDlgItem(h, ID_DIALOG_EDIT);
                        let focus = || {
                            let mut info: GUITHREADINFO = std::mem::zeroed();
                            info.cbSize = std::mem::size_of_val(&info) as u32;
                            GetGUIThreadInfo(GetWindowThreadProcessId(h, null_mut()), &mut info);
                            info.hwndFocus
                        };
                        if edit.is_null() || focus() != edit { continue; }
                        let original = read_window_text(edit);
                        let selection = SendMessageW(edit, EM_GETSEL, 0, 0);
                        SendMessageW(edit, WM_CHAR, '1' as usize, 0);
                        let prefixed = read_window_text(edit);
                        for _ in 0..4 {
                            let target = focus();
                            if target.is_null() { break; }
                            PostMessageW(target, WM_KEYDOWN, 9, 0);
                            wait();
                        }
                        let returned = focus() == edit;
                        SendMessageW(edit, WM_CHAR, '2' as usize, 0);
                        let edited = read_window_text(edit);
                        PostMessageW(edit, WM_KEYDOWN, if accept { 13 } else { 27 }, 0);
                        wait();
                        if IsWindow(h) != 0 { PostMessageW(h, WM_CLOSE, 0, 0); }
                        return (original, selection, prefixed, returned, edited);
                    }
                    let h = GetLastActivePopup(root as HWND);
                    if !h.is_null() && h != root as HWND { PostMessageW(h, WM_CLOSE, 0, 0); }
                    panic!("Pole zmiany nazwy nie uzyskało fokusu");
                });
                let answer = show_rename_dialog(owner, name, None);
                let (original, selection, prefixed, returned, edited) = keys.join().unwrap();
                assert_eq!(original, name);
                assert_eq!(selection, 0);
                assert_eq!(prefixed, format!("1{name}"));
                assert!(returned);
                assert_eq!(edited, format!("12{name}"));
                assert_eq!(answer, accept.then(|| format!("12{name}")));
                assert_eq!(GetFocus(), owner);
            }
            DestroyWindow(owner);
        }).join();
        assert_ne!(CloseDesktop(desktop), 0);
        result.unwrap();
    }
}
