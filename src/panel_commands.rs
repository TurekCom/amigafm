use super::shortcut_bindings::{Bindings, KeyChord};
use super::cloud_folders::Provider;
use super::{
    IDM_TOGGLE_FAVORITE, IDM_COMMAND_PALETTE, IDM_COPY, IDM_DELETE, IDM_DELETE_PERMANENTLY, IDM_FAVORITES, IDM_FILE_PREVIEW,
    IDM_GO_TO_PATH, IDM_HISTORY_BACK, IDM_HISTORY_FORWARD, IDM_KEYBOARD_HELP, IDM_LEFT_DRIVES,
    IDM_MARK_ALL, IDM_MEDIA_PREVIEW, IDM_MOVE, IDM_NEW_FOLDER, IDM_PANEL_FILTER, IDM_PROPERTIES,
    IDM_REFRESH, IDM_RENAME, IDM_RIGHT_DRIVES, IDM_SEARCH, IDM_SHORTCUT_LIST, PanelAction,
};
use super::{
    IDM_CHECK_UPDATE, IDM_MEDIA_UPDATE, IDM_EDIT_FILE, IDM_FILE_APPS, IDM_NEW_TEXT_FILE, IDM_QUICK_FILE_APP,
    IDM_OPEN_SELECTED, IDM_WINDOWS_OPEN_WITH,
};
use super::{IDM_CLOUD_LINKS, IDM_COPY_PATH, IDM_OPTIONS, IDM_REVEAL_IN_EXPLORER, IDM_SYSTEM_CONTEXT, IDM_WINDOWS_SHARE};
use super::{IDM_COPY_TO_FOLDER, IDM_MOVE_TO_FOLDER, IDM_PASTE_TO_FOLDER};
use super::{IDM_CREATE_ARCHIVE, IDM_EXTRACT_TO_OTHER_PANEL};
use super::{IDM_EXTEND_SELECTION_DOWN, IDM_EXTEND_SELECTION_UP, IDM_EXTEND_TO_FIRST, IDM_EXTEND_TO_LAST};
use super::{IDM_FILE_DATES, IDM_FILE_DETAILS, IDM_GO_TO_DOCUMENTS, IDM_GO_TO_DOWNLOADS, IDM_GO_TO_PROFILE};
use super::{IDM_CONFIGURE_CLOUD_FOLDERS, IDM_GO_TO_GOOGLE_DRIVE, IDM_GO_TO_ICLOUD_DRIVE, IDM_GO_TO_ONEDRIVE};
use super::{IDM_CLOUD_WINDOWS_FIRST, IDM_COPY_TO_DROPBOX, IDM_COPY_TO_GOOGLE, IDM_COPY_TO_ICLOUD, IDM_COPY_TO_ONEDRIVE, IDM_GO_TO_DROPBOX, IDM_MOVE_TO_CLOUD_FIRST};
use super::{IDM_CHANGED_FILES, IDM_RECENT_FILES};
use super::{IDM_DEFER_FILES, IDM_DEFERRED_FILES};
use super::{IDM_NEXT_SAME_EXTENSION, IDM_PREVIOUS_SAME_EXTENSION, IDM_UNDO_FILE_OPERATION, SortBy};
use super::{IDM_BACKGROUND_AUDIO_FIRST, IDM_CONVERT_DOCUMENT, IDM_QUICK_FILTERS, IDM_CLEAR_PANEL_FILTER, IDM_READ_CONTAINING_FOLDER};
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
    VK_APPS, VK_BACK, VK_DELETE, VK_END, VK_ESCAPE, VK_F1, VK_F2, VK_F3, VK_F4, VK_F5, VK_F6, VK_F7, VK_F8, VK_F9, VK_F10,
    VK_F11, VK_F12, VK_HOME, VK_LEFT, VK_NEXT, VK_OEM_COMMA, VK_PRIOR, VK_RETURN, VK_RIGHT,
    VK_DOWN, VK_SPACE, VK_TAB, VK_UP,
};

#[derive(Clone, Copy, Debug, Eq, PartialEq, serde::Serialize, serde::Deserialize)]
pub(super) struct Modifiers {
    pub control: bool,
    pub shift: bool,
    pub alt: bool,
}

impl Modifiers {
    pub const NONE: Self = Self {
        control: false,
        shift: false,
        alt: false,
    };
    pub const CONTROL: Self = Self {
        control: true,
        ..Self::NONE
    };
    pub const SHIFT: Self = Self {
        shift: true,
        ..Self::NONE
    };
    pub const ALT: Self = Self {
        alt: true,
        ..Self::NONE
    };
    pub const ALT_SHIFT: Self = Self {
        shift: true,
        ..Self::ALT
    };
    pub const CONTROL_SHIFT: Self = Self {
        control: true,
        shift: true,
        ..Self::NONE
    };
    pub const CONTROL_SHIFT_ALT: Self = Self {
        alt: true,
        ..Self::CONTROL_SHIFT
    };
}

#[derive(Clone, Copy)]
pub(super) struct PanelCommand {
    pub menu_id: u16,
    pub(super) action: PanelAction,
    pub(super) name: &'static str,
    key: u16,
    modifiers: Modifiers,
    shortcut: &'static str,
}

impl PanelCommand {
    const fn without_shortcut(menu_id: u16, action: PanelAction, name: &'static str) -> Self {
        Self {
            menu_id,
            action,
            name,
            key: 0,
            modifiers: Modifiers::NONE,
            shortcut: "",
        }
    }

    pub fn menu_caption(&self, bindings: &Bindings) -> String {
        let shortcuts = bindings.labels(self.action);
        if shortcuts.is_empty() {
            self.name.to_string()
        } else {
            format!("{}\t{}", self.name, shortcuts)
        }
    }
}

pub(super) const fn sort_command(by: SortBy) -> PanelCommand {
    let (key, shortcut) = match by {
        SortBy::Name => (VK_F3, "Ctrl+F3"),
        SortBy::Extension => (VK_F4, "Ctrl+F4"),
        SortBy::Modified => (VK_F5, "Ctrl+F5"),
        SortBy::Size => (VK_F6, "Ctrl+F6"),
        SortBy::Created | SortBy::Type => (0, ""),
    };
    PanelCommand {
        menu_id: by.toggle_menu_id(),
        action: PanelAction::Sort(by),
        name: by.command_name(),
        key,
        modifiers: Modifiers::CONTROL,
        shortcut,
    }
}

pub(super) const OPEN_SELECTED: PanelCommand = PanelCommand {
    menu_id: IDM_OPEN_SELECTED,
    action: PanelAction::Open,
    name: "Otwórz",
    key: VK_RETURN,
    modifiers: Modifiers::NONE,
    shortcut: "Enter",
};
pub(super) const RENAME: PanelCommand = PanelCommand {
    menu_id: IDM_RENAME,
    action: PanelAction::Rename,
    name: "Zmień nazwę",
    key: VK_F2,
    modifiers: Modifiers::NONE,
    shortcut: "F2",
};
pub(super) const UNDO_FILE_OPERATION: PanelCommand = PanelCommand {
    menu_id: IDM_UNDO_FILE_OPERATION,
    action: PanelAction::UndoFileOperation,
    name: "Cofnij",
    key: b'Z' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+Z",
};
pub(super) const PREVIEW: PanelCommand = PanelCommand {
    menu_id: IDM_MEDIA_PREVIEW,
    action: PanelAction::MediaPreview,
    name: "Podgląd multimediów w tle",
    key: VK_F3,
    modifiers: Modifiers::SHIFT,
    shortcut: "Shift+F3",
};
pub(super) const FILE_PREVIEW: PanelCommand = PanelCommand {
    menu_id: IDM_FILE_PREVIEW,
    action: PanelAction::FilePreview,
    name: "Podgląd",
    key: VK_F3,
    modifiers: Modifiers::NONE,
    shortcut: "F3",
};
pub(super) const EDIT_FILE: PanelCommand = PanelCommand {
    menu_id: IDM_EDIT_FILE,
    action: PanelAction::EditFile,
    name: "Edytuj plik",
    key: VK_F4,
    modifiers: Modifiers::NONE,
    shortcut: "F4",
};
pub(super) const NEW_TEXT_FILE: PanelCommand = PanelCommand {
    menu_id: IDM_NEW_TEXT_FILE,
    action: PanelAction::NewTextFile,
    name: "Utwórz plik tekstowy…",
    key: VK_F4,
    modifiers: Modifiers::SHIFT,
    shortcut: "Shift+F4",
};
pub(super) const FILE_APPS: PanelCommand = PanelCommand {
    menu_id: IDM_FILE_APPS,
    action: PanelAction::FileApplications,
    name: "Otwórz w aplikacji z listy Amiga FM…",
    key: VK_RETURN,
    modifiers: Modifiers::SHIFT,
    shortcut: "Shift+Enter",
};
pub(super) const QUICK_FILE_APP: PanelCommand = PanelCommand {
    menu_id: IDM_QUICK_FILE_APP,
    action: PanelAction::QuickFileApplication,
    name: "Otwórz w szybkiej aplikacji",
    key: VK_RETURN,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+Enter",
};
pub(super) const WINDOWS_OPEN_WITH: PanelCommand = PanelCommand {
    menu_id: IDM_WINDOWS_OPEN_WITH,
    action: PanelAction::WindowsOpenWith,
    name: "Wybierz aplikację w Windows…",
    key: VK_RETURN,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+Enter",
};
pub(super) const MEDIA_UPDATE: PanelCommand = PanelCommand {
    menu_id: IDM_MEDIA_UPDATE,
    action: PanelAction::MediaUpdate,
    name: "Aktualizuj narzędzia multimedialne",
    key: VK_F11,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+F11",
};
pub(super) const CHECK_UPDATE: PanelCommand = PanelCommand {
    menu_id: IDM_CHECK_UPDATE,
    action: PanelAction::CheckUpdate,
    name: "Sprawdź aktualizację Amiga FM",
    key: VK_F11,
    modifiers: Modifiers::NONE,
    shortcut: "F11",
};
pub(super) const PREFERENCES: PanelCommand = PanelCommand {
    menu_id: IDM_OPTIONS,
    action: PanelAction::Preferences,
    name: "Ustawienia",
    key: VK_OEM_COMMA,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+przecinek",
};
pub(super) const SYSTEM_CONTEXT: PanelCommand = PanelCommand {
    menu_id: IDM_SYSTEM_CONTEXT,
    action: PanelAction::SystemContextMenu,
    name: "Menu kontekstowe Windows",
    key: VK_F10,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+F10",
};
pub(super) const REVEAL_IN_EXPLORER: PanelCommand = PanelCommand::without_shortcut(
    IDM_REVEAL_IN_EXPLORER, PanelAction::RevealInExplorer, "Pokaż zaznaczenie w Eksploratorze",
);
pub(super) const CLOUD_LINKS: PanelCommand = PanelCommand {
    menu_id: IDM_CLOUD_LINKS,
    action: PanelAction::CloudLinks,
    name: "Udostępnianie i łącza chmurowe…",
    key: b'L' as u16,
    modifiers: Modifiers::ALT_SHIFT,
    shortcut: "Alt+Shift+L",
};
pub(super) const COPY_PATH: PanelCommand = PanelCommand {
    menu_id: IDM_COPY_PATH,
    action: PanelAction::CopyPath,
    name: "Kopiuj ścieżkę",
    key: b'C' as u16,
    modifiers: Modifiers::ALT_SHIFT,
    shortcut: "Alt+Shift+C",
};
pub(super) const WINDOWS_SHARE: PanelCommand = PanelCommand {
    menu_id: IDM_WINDOWS_SHARE,
    action: PanelAction::WindowsShare,
    name: "Udostępnij w systemie Windows…",
    key: b'S' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+S",
};
pub(super) const PASTE_TO_FOLDER: PanelCommand = PanelCommand {
    menu_id: IDM_PASTE_TO_FOLDER,
    action: PanelAction::PasteToFolder,
    name: "Wklej pliki do folderu…",
    key: b'V' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+V",
};
pub(super) const COPY_TO_FOLDER: PanelCommand = PanelCommand {
    menu_id: IDM_COPY_TO_FOLDER,
    action: PanelAction::CopyToFolder,
    name: "Kopiuj do wybranego folderu…",
    key: b'C' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+C",
};
pub(super) const MOVE_TO_FOLDER: PanelCommand = PanelCommand::without_shortcut(
    IDM_MOVE_TO_FOLDER,
    PanelAction::MoveToFolder,
    "Przenieś do wybranego folderu…",
);
pub(super) const COPY: PanelCommand = PanelCommand {
    menu_id: IDM_COPY,
    action: PanelAction::Copy,
    name: "Kopiuj",
    key: VK_F5,
    modifiers: Modifiers::NONE,
    shortcut: "F5",
};
pub(super) const MOVE: PanelCommand = PanelCommand {
    menu_id: IDM_MOVE,
    action: PanelAction::Move,
    name: "Przenieś",
    key: VK_F6,
    modifiers: Modifiers::NONE,
    shortcut: "F6",
};
pub(super) const NEW_FOLDER: PanelCommand = PanelCommand {
    menu_id: IDM_NEW_FOLDER,
    action: PanelAction::NewFolder,
    name: "Utwórz folder…",
    key: b'N' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+N",
};
pub(super) const DELETE: PanelCommand = PanelCommand {
    menu_id: IDM_DELETE,
    action: PanelAction::Delete,
    name: "Przenieś do Kosza…",
    key: VK_DELETE,
    modifiers: Modifiers::NONE,
    shortcut: "Delete",
};
pub(super) const DELETE_PERMANENTLY: PanelCommand = PanelCommand {
    menu_id: IDM_DELETE_PERMANENTLY,
    action: PanelAction::DeletePermanently,
    name: "Usuń trwale…",
    key: VK_DELETE,
    modifiers: Modifiers::SHIFT,
    shortcut: "Shift+Delete",
};
pub(super) const REFRESH: PanelCommand = PanelCommand {
    menu_id: IDM_REFRESH,
    action: PanelAction::Refresh,
    name: "Odśwież",
    key: b'R' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+R",
};
pub(super) const MARK_ALL: PanelCommand = PanelCommand {
    menu_id: IDM_MARK_ALL,
    action: PanelAction::MarkAll,
    name: "Zaznacz wszystko",
    key: b'A' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+A",
};
pub(super) const EXTEND_SELECTION_UP: PanelCommand = PanelCommand {
    menu_id: IDM_EXTEND_SELECTION_UP,
    action: PanelAction::ExtendSelection(false),
    name: "Zaznacz zakres w górę",
    key: VK_UP,
    modifiers: Modifiers::SHIFT,
    shortcut: "Shift+strzałka w górę",
};
pub(super) const EXTEND_SELECTION_DOWN: PanelCommand = PanelCommand {
    menu_id: IDM_EXTEND_SELECTION_DOWN,
    action: PanelAction::ExtendSelection(true),
    name: "Zaznacz zakres w dół",
    key: VK_DOWN,
    modifiers: Modifiers::SHIFT,
    shortcut: "Shift+strzałka w dół",
};
pub(super) const EXTEND_TO_FIRST: PanelCommand = PanelCommand {
    menu_id: IDM_EXTEND_TO_FIRST,
    action: PanelAction::ExtendToEdge(false),
    name: "Zaznacz do początku listy",
    key: VK_HOME,
    modifiers: Modifiers::SHIFT,
    shortcut: "Shift+Home",
};
pub(super) const EXTEND_TO_LAST: PanelCommand = PanelCommand {
    menu_id: IDM_EXTEND_TO_LAST,
    action: PanelAction::ExtendToEdge(true),
    name: "Zaznacz do końca listy",
    key: VK_END,
    modifiers: Modifiers::SHIFT,
    shortcut: "Shift+End",
};
pub(super) const SEARCH: PanelCommand = PanelCommand {
    menu_id: IDM_SEARCH,
    action: PanelAction::Search,
    name: "Wyszukaj",
    key: b'F' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+F",
};
pub(super) const PREVIOUS_MARKED: PanelCommand = PanelCommand {
    menu_id: super::IDM_PREVIOUS_MARKED,
    action: PanelAction::JumpMarked(false),
    name: "Poprzednia zaznaczona pozycja",
    key: VK_UP,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+strzałka w górę",
};
pub(super) const NEXT_MARKED: PanelCommand = PanelCommand {
    menu_id: super::IDM_NEXT_MARKED,
    action: PanelAction::JumpMarked(true),
    name: "Następna zaznaczona pozycja",
    key: VK_DOWN,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+strzałka w dół",
};
pub(super) const PREVIOUS_SAME_EXTENSION: PanelCommand = PanelCommand {
    menu_id: IDM_PREVIOUS_SAME_EXTENSION,
    action: PanelAction::PreviousSameExtension,
    name: "Poprzedni plik o tym samym rozszerzeniu",
    key: VK_UP,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+strzałka w górę",
};
pub(super) const NEXT_SAME_EXTENSION: PanelCommand = PanelCommand {
    menu_id: IDM_NEXT_SAME_EXTENSION,
    action: PanelAction::NextSameExtension,
    name: "Następny plik o tym samym rozszerzeniu",
    key: VK_DOWN,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+strzałka w dół",
};
pub(super) const RECENT_FILES: PanelCommand = PanelCommand {
    menu_id: IDM_RECENT_FILES,
    action: PanelAction::RecentFiles,
    name: "Ostatnio otwierane w Amiga FM",
    key: b'H' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+H",
};
pub(super) const CHANGED_FILES: PanelCommand = PanelCommand {
    menu_id: IDM_CHANGED_FILES,
    action: PanelAction::ChangedFiles,
    name: super::changed_files::TITLE,
    key: b'H' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+H",
};
pub(super) const DEFER_FILES: PanelCommand = PanelCommand {
    menu_id: IDM_DEFER_FILES,
    action: PanelAction::DeferFiles,
    name: "Odłóż pliki",
    key: b'B' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+B",
};
pub(super) const DEFERRED_FILES: PanelCommand = PanelCommand {
    menu_id: IDM_DEFERRED_FILES,
    action: PanelAction::DeferredFiles,
    name: "Otwórz odłożone pliki",
    key: b'B' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+B",
};
pub(super) const FILTER: PanelCommand = PanelCommand {
    menu_id: IDM_PANEL_FILTER,
    action: PanelAction::Filter,
    name: "Filtruj aktywny panel",
    key: b'K' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+K",
};
pub(super) const FAVORITES: PanelCommand = PanelCommand {
    menu_id: IDM_FAVORITES,
    action: PanelAction::Favorites,
    name: "Ulubione",
    key: b'T' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+T",
};
pub(super) const FAVORITE_LETTER_HELP: &str = "Gdy wpisane litery pasują tylko do jednego widocznego wpisu i jest to folder, otwiera się od razu. Przy kilku dopasowaniach powtórz literę, dopisz kolejne lub wybierz wpis Enterem.";
pub(super) const TOGGLE_FAVORITE: PanelCommand = PanelCommand {
    menu_id: IDM_TOGGLE_FAVORITE,
    action: PanelAction::ToggleFavorite,
    name: "Przełącz ulubione dla wskazanej pozycji",
    key: b'D' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+D",
};
pub(super) const KEYBOARD_HELP: PanelCommand = PanelCommand {
    menu_id: IDM_KEYBOARD_HELP,
    action: PanelAction::ToggleKeyboardHelp,
    name: "Tryb pomocy klawiaturowej",
    key: VK_F1,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+F1",
};
pub(super) const SHORTCUT_LIST: PanelCommand = PanelCommand {
    menu_id: IDM_SHORTCUT_LIST,
    action: PanelAction::ShortcutList,
    name: "Skróty klawiaturowe",
    key: VK_F1,
    modifiers: Modifiers::NONE,
    shortcut: "F1",
};
pub(super) const COMMAND_PALETTE: PanelCommand = PanelCommand {
    menu_id: IDM_COMMAND_PALETTE,
    action: PanelAction::CommandPalette,
    name: "Paleta poleceń",
    key: b'K' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+K",
};
pub(super) const GO_TO_PATH: PanelCommand = PanelCommand {
    menu_id: IDM_GO_TO_PATH,
    action: PanelAction::GoToPath,
    name: "Przejdź do ścieżki…",
    key: b'L' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+L",
};
pub(super) const LEFT_DRIVES: PanelCommand = PanelCommand {
    menu_id: IDM_LEFT_DRIVES,
    action: PanelAction::DrivePicker(0),
    name: "Wybierz dysk lewego panelu…",
    key: VK_F1,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+F1",
};
pub(super) const RIGHT_DRIVES: PanelCommand = PanelCommand {
    menu_id: IDM_RIGHT_DRIVES,
    action: PanelAction::DrivePicker(1),
    name: "Wybierz dysk prawego panelu…",
    key: VK_F2,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+F2",
};
pub(super) const HISTORY_BACK: PanelCommand = PanelCommand {
    menu_id: IDM_HISTORY_BACK,
    action: PanelAction::HistoryBack,
    name: "Wstecz w historii panelu",
    key: VK_LEFT,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+strzałka w lewo",
};
pub(super) const HISTORY_FORWARD: PanelCommand = PanelCommand {
    menu_id: IDM_HISTORY_FORWARD,
    action: PanelAction::HistoryForward,
    name: "Dalej w historii panelu",
    key: VK_RIGHT,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+strzałka w prawo",
};
pub(super) const FOLDER_SYNC: PanelCommand = PanelCommand {
    menu_id: super::IDM_FOLDER_SYNC,
    action: PanelAction::FolderSync,
    name: super::folder_sync::NAME,
    key: b'S' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+S",
};
pub(super) const PROPERTIES: PanelCommand = PanelCommand {
    menu_id: IDM_PROPERTIES,
    action: PanelAction::Properties,
    name: "Właściwości",
    key: VK_RETURN,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+Enter",
};
pub(super) const LEFT_ARROW_LABEL: &str = "Strzałka w lewo";
pub(super) const RIGHT_ARROW_LABEL: &str = "Strzałka w prawo";
pub(super) const FILE_DETAILS: PanelCommand = PanelCommand {
    menu_id: IDM_FILE_DETAILS,
    action: PanelAction::FileDetails,
    name: "Odczytaj szczegóły pliku lub folderu",
    key: VK_LEFT,
    modifiers: Modifiers::NONE,
    shortcut: LEFT_ARROW_LABEL,
};
pub(super) const FILE_DATES: PanelCommand = PanelCommand {
    menu_id: IDM_FILE_DATES,
    action: PanelAction::FileDates,
    name: "Odczytaj daty modyfikacji i utworzenia",
    key: VK_LEFT,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+strzałka w lewo",
};

pub(super) const GO_TO_DOCUMENTS: PanelCommand = PanelCommand {
    menu_id: IDM_GO_TO_DOCUMENTS,
    action: PanelAction::GoToDocuments,
    name: "Przejdź do folderu Dokumenty",
    key: b'U' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+U",
};

pub(super) const GO_TO_PROFILE: PanelCommand = PanelCommand {
    menu_id: IDM_GO_TO_PROFILE,
    action: PanelAction::GoToProfile,
    name: "Przejdź do folderu użytkownika",
    key: b'U' as u16,
    modifiers: Modifiers::CONTROL,
    shortcut: "Ctrl+U",
};

pub(super) const GO_TO_DOWNLOADS: PanelCommand = PanelCommand {
    menu_id: IDM_GO_TO_DOWNLOADS,
    action: PanelAction::GoToDownloads,
    name: "Przejdź do folderu Pobrane",
    key: b'J' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+J",
};

const fn cloud_folder(provider: Provider, menu_id: u16, name: &'static str, key: u8, shortcut: &'static str) -> PanelCommand {
    PanelCommand { menu_id, action: PanelAction::GoToCloud(provider), name, key: key as u16, modifiers: Modifiers::CONTROL, shortcut }
}

pub(super) const CLOUD_FOLDERS: [PanelCommand; 4] = [
    cloud_folder(Provider::OneDrive, IDM_GO_TO_ONEDRIVE, "Przejdź do OneDrive", b'O', "Ctrl+O"),
    cloud_folder(Provider::GoogleDrive, IDM_GO_TO_GOOGLE_DRIVE, "Przejdź do Google Drive", b'G', "Ctrl+G"),
    cloud_folder(Provider::ICloudDrive, IDM_GO_TO_ICLOUD_DRIVE, "Przejdź do iCloud Drive", b'I', "Ctrl+I"),
    cloud_folder(Provider::Dropbox, IDM_GO_TO_DROPBOX, "Przejdź do Dropbox", b'P', "Ctrl+P"),
];

const fn cloud_copy(provider: Provider, menu_id: u16) -> PanelCommand {
    PanelCommand::without_shortcut(menu_id, PanelAction::CopyToCloud(provider), provider.copy_name())
}

pub(super) const CLOUD_COPY_COMMANDS: [PanelCommand; 4] = [
    cloud_copy(Provider::ICloudDrive, IDM_COPY_TO_ICLOUD),
    cloud_copy(Provider::GoogleDrive, IDM_COPY_TO_GOOGLE),
    cloud_copy(Provider::Dropbox, IDM_COPY_TO_DROPBOX),
    cloud_copy(Provider::OneDrive, IDM_COPY_TO_ONEDRIVE),
];

const fn cloud_move(provider: Provider) -> PanelCommand {
    PanelCommand::without_shortcut(IDM_MOVE_TO_CLOUD_FIRST + provider as u16, PanelAction::MoveToCloud(provider), provider.move_name())
}

const fn cloud_windows(provider: Provider, key: u8, shortcut: &'static str) -> PanelCommand {
    PanelCommand {
        menu_id: IDM_CLOUD_WINDOWS_FIRST + provider as u16,
        action: PanelAction::CloudWindowsMenu(provider),
        name: match provider {
            Provider::ICloudDrive => "iCloud Drive – polecenia chmury…",
            Provider::OneDrive => "OneDrive – polecenia chmury…",
            Provider::Dropbox => "Dropbox – polecenia chmury…",
            Provider::GoogleDrive => "Google Drive – polecenia chmury…",
        }, key: key as u16, modifiers: Modifiers::CONTROL_SHIFT, shortcut,
    }
}

pub(super) const CLOUD_MOVE_COMMANDS: [PanelCommand; 4] = [
    cloud_move(Provider::ICloudDrive),
    cloud_move(Provider::GoogleDrive),
    cloud_move(Provider::Dropbox),
    cloud_move(Provider::OneDrive),
];

pub(super) const CLOUD_WINDOWS_COMMANDS: [PanelCommand; 4] = [
    cloud_windows(Provider::ICloudDrive, b'I', "Ctrl+Shift+I"),
    cloud_windows(Provider::GoogleDrive, b'G', "Ctrl+Shift+G"),
    cloud_windows(Provider::Dropbox, b'P', "Ctrl+Shift+P"),
    cloud_windows(Provider::OneDrive, b'O', "Ctrl+Shift+O"),
];

pub(super) fn cloud_context_commands() -> impl Iterator<Item = &'static PanelCommand> {
    CLOUD_COPY_COMMANDS.iter().chain(&CLOUD_MOVE_COMMANDS).chain(&CLOUD_WINDOWS_COMMANDS)
}

pub(super) const CONFIGURE_CLOUD_FOLDERS: PanelCommand = PanelCommand {
    menu_id: IDM_CONFIGURE_CLOUD_FOLDERS,
    action: PanelAction::ConfigureCloudFolders,
    name: "Przypisz folder chmury",
    key: 0,
    modifiers: Modifiers::NONE,
    shortcut: "",
};

const CONTROL_LEFT_ALT: Modifiers = Modifiers { alt: true, ..Modifiers::CONTROL };

const fn background_audio(index: u8, name: &'static str, key: u16, modifiers: Modifiers, shortcut: &'static str) -> PanelCommand {
    PanelCommand { menu_id: IDM_BACKGROUND_AUDIO_FIRST + index as u16, action: PanelAction::BackgroundAudio(index), name, key, modifiers, shortcut }
}

pub(super) const BACKGROUND_AUDIO: [PanelCommand; 7] = [
    background_audio(0, "Wstrzymaj lub wznów audio w tle", VK_SPACE, Modifiers::SHIFT, "Shift+Spacja"),
    background_audio(1, "Cofnij audio w tle o 30 sekund", VK_LEFT, Modifiers::CONTROL, "Ctrl+strzałka w lewo"),
    background_audio(2, "Przewiń audio w tle o 30 sekund", VK_RIGHT, Modifiers::CONTROL, "Ctrl+strzałka w prawo"),
    background_audio(3, "Cofnij audio w tle o minutę", VK_LEFT, Modifiers::SHIFT, "Shift+strzałka w lewo"),
    background_audio(4, "Przewiń audio w tle o minutę", VK_RIGHT, Modifiers::SHIFT, "Shift+strzałka w prawo"),
    background_audio(5, "Cofnij audio w tle o 5 minut", VK_LEFT, CONTROL_LEFT_ALT, "Ctrl+lewy Alt+strzałka w lewo"),
    background_audio(6, "Przewiń audio w tle o 5 minut", VK_RIGHT, CONTROL_LEFT_ALT, "Ctrl+lewy Alt+strzałka w prawo"),
];

pub(super) const CONVERT_DOCUMENT: PanelCommand = PanelCommand {
    menu_id: IDM_CONVERT_DOCUMENT,
    action: PanelAction::ConvertDocument,
    name: "Konwertuj pliki…",
    key: b'K' as u16,
    modifiers: Modifiers::ALT_SHIFT,
    shortcut: "Alt+Shift+K",
};

pub(super) const READ_CONTAINING_FOLDER: PanelCommand = PanelCommand {
    menu_id: IDM_READ_CONTAINING_FOLDER,
    action: PanelAction::ReadContainingFolder,
    name: "Odczytaj folder pliku",
    key: b'L' as u16,
    modifiers: Modifiers::CONTROL_SHIFT,
    shortcut: "Ctrl+Shift+L",
};

pub(super) const QUICK_FILTERS: PanelCommand = PanelCommand {
    menu_id: IDM_QUICK_FILTERS,
    action: PanelAction::QuickFilters,
    name: "Szybkie filtry panelu…",
    key: b'F' as u16,
    modifiers: Modifiers::ALT_SHIFT,
    shortcut: "Alt+Shift+F",
};

pub(super) const CLEAR_PANEL_FILTER: PanelCommand = PanelCommand {
    menu_id: IDM_CLEAR_PANEL_FILTER,
    action: PanelAction::ClearPanelFilter,
    name: "Wyczyść filtr panelu",
    key: b'0' as u16,
    modifiers: Modifiers::ALT_SHIFT,
    shortcut: "Alt+Shift+0",
};

pub(super) const CREATE_ARCHIVE: PanelCommand = PanelCommand {
    menu_id: IDM_CREATE_ARCHIVE,
    action: PanelAction::CreateArchive,
    name: "Utwórz archiwum lub obraz dysku",
    key: VK_F5,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+F5",
};

pub(super) const EXTRACT_ARCHIVE: PanelCommand = PanelCommand {
    menu_id: IDM_EXTRACT_TO_OTHER_PANEL,
    action: PanelAction::ExtractArchive,
    name: "Wypakuj do drugiego panelu",
    key: VK_F9,
    modifiers: Modifiers::ALT,
    shortcut: "Alt+F9",
};

const MENU_COMMANDS: &[PanelCommand] = &[
    UNDO_FILE_OPERATION,
    OPEN_SELECTED,
    RENAME,
    FILE_PREVIEW,
    CONVERT_DOCUMENT,
    DEFER_FILES,
    DEFERRED_FILES,
    RECENT_FILES,
    CHANGED_FILES,
    PREVIEW,
    EDIT_FILE,
    NEW_TEXT_FILE,
    FILE_APPS,
    QUICK_FILE_APP,
    WINDOWS_OPEN_WITH,
    CHECK_UPDATE,
    MEDIA_UPDATE,
    PREFERENCES,
    SYSTEM_CONTEXT,
    REVEAL_IN_EXPLORER,
    CLOUD_LINKS,
    COPY_PATH,
    WINDOWS_SHARE,
    PASTE_TO_FOLDER,
    COPY_TO_FOLDER,
    MOVE_TO_FOLDER,
    COPY,
    MOVE,
    CREATE_ARCHIVE,
    EXTRACT_ARCHIVE,
    NEW_FOLDER,
    DELETE,
    DELETE_PERMANENTLY,
    REFRESH,
    MARK_ALL,
    EXTEND_SELECTION_UP,
    EXTEND_SELECTION_DOWN,
    EXTEND_TO_FIRST,
    EXTEND_TO_LAST,
    SEARCH,
    FILTER,
    QUICK_FILTERS,
    CLEAR_PANEL_FILTER,
    READ_CONTAINING_FOLDER,
    PREVIOUS_SAME_EXTENSION,
    NEXT_SAME_EXTENSION,
    PREVIOUS_MARKED,
    NEXT_MARKED,
    FAVORITES,
    TOGGLE_FAVORITE,
    KEYBOARD_HELP,
    SHORTCUT_LIST,
    COMMAND_PALETTE,
    GO_TO_PATH,
    GO_TO_PROFILE,
    GO_TO_DOCUMENTS,
    GO_TO_DOWNLOADS,
    CONFIGURE_CLOUD_FOLDERS,
    LEFT_DRIVES,
    RIGHT_DRIVES,
    HISTORY_BACK,
    HISTORY_FORWARD,
    FOLDER_SYNC,
    PROPERTIES,
    FILE_DETAILS,
    FILE_DATES,
];

const PANEL_KEYS: &[(u16, Modifiers, PanelAction, &str)] = &[
    (b'D' as u16, Modifiers::CONTROL, PanelAction::Favorites, "Ctrl+D"),
    (VK_F7, Modifiers::NONE, PanelAction::NewFolder, "F7"),
    (VK_F8, Modifiers::NONE, PanelAction::Delete, "F8"),
    (VK_F8, Modifiers::SHIFT, PanelAction::DeletePermanently, "Shift+F8"),
    (b'D' as u16, Modifiers::ALT, PanelAction::GoToPath, "Alt+D"),
    (VK_TAB, Modifiers::NONE, PanelAction::SwitchPanel, "Tab"),
    (
        VK_TAB,
        Modifiers::SHIFT,
        PanelAction::SwitchPanel,
        "Shift+Tab",
    ),
    (
        VK_RIGHT,
        Modifiers::NONE,
        PanelAction::FileApplications,
        RIGHT_ARROW_LABEL,
    ),
    (VK_BACK, Modifiers::NONE, PanelAction::Up, "Backspace"),
    (VK_SPACE, Modifiers::NONE, PanelAction::ToggleMark, "Spacja"),
    (
        VK_ESCAPE,
        Modifiers::NONE,
        PanelAction::ExitSearch,
        "Escape",
    ),
    (VK_HOME, Modifiers::NONE, PanelAction::SelectFirst, "Home"),
    (
        VK_PRIOR,
        Modifiers::NONE,
        PanelAction::SelectPage(false),
        "Page Up",
    ),
    (VK_END, Modifiers::NONE, PanelAction::SelectLast, "End"),
    (
        VK_NEXT,
        Modifiers::NONE,
        PanelAction::SelectPage(true),
        "Page Down",
    ),
    (
        VK_APPS,
        Modifiers::NONE,
        PanelAction::ContextMenu,
        "Menu kontekstowe",
    ),
    (
        VK_F10,
        Modifiers::SHIFT,
        PanelAction::ContextMenu,
        "Shift+F10",
    ),
    (
        b'C' as u16,
        Modifiers::CONTROL,
        PanelAction::ClipboardCopy,
        "Ctrl+C",
    ),
    (
        b'X' as u16,
        Modifiers::CONTROL,
        PanelAction::ClipboardCut,
        "Ctrl+X",
    ),
    (
        b'V' as u16,
        Modifiers::CONTROL,
        PanelAction::ClipboardPaste,
        "Ctrl+V",
    ),
    (
        b'M' as u16,
        Modifiers::CONTROL,
        PanelAction::ContextMenu,
        "Ctrl+M",
    ),
    (VK_F12, Modifiers::NONE, PanelAction::Refresh, "F12"),
];

pub(super) fn action_for_menu_id(id: u16) -> Option<PanelAction> {
    commands()
        .find(|command| command.menu_id == id)
        .map(|command| command.action)
}

#[cfg(test)]
fn action_for_key(key: u16, modifiers: Modifiers) -> Option<PanelAction> {
    action_and_label_for_key(key, modifiers).map(|(action, _)| action)
}

const SLOT_KEYS: [&str; 12] = [
    "Ctrl+Shift+0",
    "Ctrl+Shift+1",
    "Ctrl+Shift+2",
    "Ctrl+Shift+3",
    "Ctrl+Shift+4",
    "Ctrl+Shift+5",
    "Ctrl+Shift+6",
    "Ctrl+Shift+7",
    "Ctrl+Shift+8",
    "Ctrl+Shift+9",
    "Ctrl+Shift+minus",
    "Ctrl+Shift+równa się",
];
const ASSIGN_KEYS: [&str; 12] = [
    "Ctrl+Shift+lewy Alt+0",
    "Ctrl+Shift+lewy Alt+1",
    "Ctrl+Shift+lewy Alt+2",
    "Ctrl+Shift+lewy Alt+3",
    "Ctrl+Shift+lewy Alt+4",
    "Ctrl+Shift+lewy Alt+5",
    "Ctrl+Shift+lewy Alt+6",
    "Ctrl+Shift+lewy Alt+7",
    "Ctrl+Shift+lewy Alt+8",
    "Ctrl+Shift+lewy Alt+9",
    "Ctrl+Shift+lewy Alt+minus",
    "Ctrl+Shift+lewy Alt+równa się",
];
const QUICK_FILTER_KEYS: [&str; 9] = [
    "Alt+Shift+1", "Alt+Shift+2", "Alt+Shift+3", "Alt+Shift+4", "Alt+Shift+5",
    "Alt+Shift+6", "Alt+Shift+7", "Alt+Shift+8", "Alt+Shift+9",
];

#[cfg(test)]
fn action_and_label_for_key(key: u16, modifiers: Modifiers) -> Option<(PanelAction, &'static str)> {
    default_bindings().find_map(|(action, chord, label)| {
        (chord == KeyChord::new(key, modifiers)).then_some((action, label))
    })
}

pub(super) fn default_bindings() -> impl Iterator<Item = (PanelAction, KeyChord, &'static str)> {
    commands()
        .filter(|command| command.key != 0)
        .map(|command| {
            (
                command.action,
                KeyChord::new(command.key, command.modifiers),
                command.shortcut,
            )
        })
        .chain(
            PANEL_KEYS.iter().map(|&(key, modifiers, action, label)| {
                (action, KeyChord::new(key, modifiers), label)
            }),
        )
        .chain(super::favorites::SLOT_ORDER.into_iter().map(|digit| {
            (
                PanelAction::FavoriteSlot(digit),
                KeyChord::new(super::favorites::slot_key(digit), Modifiers::CONTROL_SHIFT),
                SLOT_KEYS[usize::from(digit)],
            )
        }))
        .chain(super::favorites::SLOT_ORDER.into_iter().map(|digit| {
            (
                PanelAction::AssignFavoriteSlot(digit),
                KeyChord::new(super::favorites::slot_key(digit), Modifiers::CONTROL_SHIFT_ALT),
                ASSIGN_KEYS[usize::from(digit)],
            )
        }))
        .chain((1..=9u8).map(|digit| {
            (
                PanelAction::QuickFilterSlot(digit),
                KeyChord::new(u16::from(b'0' + digit), Modifiers::ALT_SHIFT),
                QUICK_FILTER_KEYS[usize::from(digit - 1)],
            )
        }))
}

pub(super) fn menu_id_for_action(action: PanelAction) -> Option<u16> {
    commands()
        .find(|command| command.action == action)
        .map(|command| command.menu_id)
}

pub(super) fn menu_name_for_action(action: PanelAction) -> Option<&'static str> {
    commands()
        .find(|command| command.action == action)
        .map(|command| command.name)
}

pub(super) fn menu_actions() -> impl Iterator<Item = PanelAction> {
    commands().map(|command| command.action)
}

fn commands() -> impl Iterator<Item = PanelCommand> {
    MENU_COMMANDS.iter().chain(BACKGROUND_AUDIO.iter()).chain(CLOUD_FOLDERS.iter()).chain(cloud_context_commands()).copied()
        .chain(SortBy::MENU_ORDER.into_iter().map(sort_command))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn preview_commands_distinguish_the_window_and_background_playback() {
        assert_eq!(
            action_for_key(VK_F3, Modifiers::NONE),
            Some(PanelAction::FilePreview)
        );
        assert_eq!(
            action_for_key(VK_F3, Modifiers::SHIFT),
            Some(PanelAction::MediaPreview)
        );
        assert_eq!(action_for_key(VK_F3, Modifiers::CONTROL), Some(PanelAction::Sort(SortBy::Name)));
    }

    #[test]
    fn configured_menu_and_keyboard_actions_agree() {
        let all: Vec<_> = commands().collect();
        for (index, command) in all.iter().enumerate() {
            for other in &all[..index] {
                assert_ne!(command.menu_id, other.menu_id);
                if command.key != 0 && other.key != 0 {
                    assert_ne!(
                        (command.key, command.modifiers),
                        (other.key, other.modifiers)
                    );
                }
            }
            assert_eq!(action_for_menu_id(command.menu_id), Some(command.action));
            if command.key == 0 {
                assert_eq!(command.menu_caption(&Bindings::default()), command.name);
                continue;
            }
            assert_eq!(
                action_for_key(command.key, command.modifiers),
                Some(command.action)
            );
            let caption = command.menu_caption(&Bindings::default());
            let (name, shortcut) = caption.split_once('\t').unwrap();
            assert_eq!(name, command.name);
            assert!(shortcut.split(", ").any(|label| label == command.shortcut));
            assert!(!name.contains('&'));
        }
        assert_eq!(
            REFRESH.menu_caption(&Bindings::default()),
            "Odśwież\tCtrl+R, F12"
        );
        assert_eq!(
            SEARCH.menu_caption(&Bindings::default()),
            "Wyszukaj\tCtrl+F"
        );
        for (key, modifiers, action, shortcut) in [
            (VK_F1, Modifiers::NONE, PanelAction::ShortcutList, "F1"),
            (
                VK_F1,
                Modifiers::CONTROL,
                PanelAction::ToggleKeyboardHelp,
                "Ctrl+F1",
            ),
            (
                b'K' as u16,
                Modifiers::CONTROL_SHIFT,
                PanelAction::CommandPalette,
                "Ctrl+Shift+K",
            ),
            (
                b'R' as u16,
                Modifiers::CONTROL,
                PanelAction::Refresh,
                "Ctrl+R",
            ),
            (VK_F12, Modifiers::NONE, PanelAction::Refresh, "F12"),
        ] {
            assert_eq!(
                action_and_label_for_key(key, modifiers),
                Some((action, shortcut))
            );
            assert!(default_bindings().any(|(item, _, label)| (item, label) == (action, shortcut)));
        }
    }

    #[test]
    fn extended_chords_do_not_dispatch_the_shorter_command() {
        let control_shift = Modifiers {
            shift: true,
            ..Modifiers::CONTROL
        };
        let alt_gr = Modifiers {
            alt: true,
            ..Modifiers::CONTROL
        };
        for letter in [b'A', b'M', b'X'] {
            assert!(action_for_key(u16::from(letter), Modifiers::CONTROL).is_some());
            assert_eq!(action_for_key(u16::from(letter), control_shift), None);
            assert_eq!(action_for_key(u16::from(letter), alt_gr), None);
        }
        assert_eq!(action_for_key(u16::from(b'F'), Modifiers::CONTROL), Some(PanelAction::Search));
        assert_eq!(action_for_key(u16::from(b'F'), control_shift), None);
        assert_eq!(action_for_key(u16::from(b'F'), alt_gr), None);
        assert_eq!(
            action_for_key(u16::from(b'V'), control_shift),
            Some(PanelAction::PasteToFolder)
        );
        assert_eq!(
            action_for_key(u16::from(b'C'), control_shift),
            Some(PanelAction::CopyToFolder)
        );
        assert_eq!(
            action_for_key(VK_RETURN, Modifiers::NONE),
            Some(PanelAction::Open)
        );
        assert_eq!(
            action_for_key(VK_RETURN, Modifiers::SHIFT),
            Some(PanelAction::FileApplications)
        );
        assert_eq!(
            action_for_key(VK_RETURN, Modifiers::CONTROL),
            Some(PanelAction::QuickFileApplication)
        );
        assert_eq!(
            action_for_key(VK_RETURN, control_shift),
            Some(PanelAction::WindowsOpenWith)
        );
        assert_eq!(
            action_for_key(VK_F10, Modifiers::SHIFT),
            Some(PanelAction::ContextMenu)
        );
        assert_eq!(
            action_for_key(VK_F10, control_shift),
            Some(PanelAction::SystemContextMenu)
        );
        assert_eq!(action_for_key(VK_F10, Modifiers::NONE), None);
        assert_eq!(
            action_and_label_for_key(VK_APPS, Modifiers::NONE),
            Some((PanelAction::ContextMenu, "Menu kontekstowe"))
        );
    }

    #[test]
    fn navigation_aliases_resolve_and_permanent_delete_has_a_distinct_action() {
        assert_eq!(
            action_for_key(VK_TAB, Modifiers::SHIFT),
            Some(PanelAction::SwitchPanel)
        );
        assert_eq!(
            action_for_key(VK_F12, Modifiers::NONE),
            Some(PanelAction::Refresh)
        );
        assert_eq!(
            action_for_key(VK_DELETE, Modifiers::SHIFT),
            Some(PanelAction::DeletePermanently)
        );
        assert_eq!(
            action_for_key(VK_DELETE, Modifiers::NONE),
            Some(PanelAction::Delete)
        );
        assert_eq!(action_for_key(VK_F8, Modifiers::NONE), Some(PanelAction::Delete));
        assert_eq!(action_for_key(VK_F8, Modifiers::SHIFT), Some(PanelAction::DeletePermanently));
    }
}
