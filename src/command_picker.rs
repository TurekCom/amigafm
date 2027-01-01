use std::borrow::Cow;
use std::path::{Path, PathBuf};
use std::ptr::{null, null_mut};
use std::sync::{Arc, atomic::{AtomicBool, Ordering}, mpsc};
use std::time::Instant;

use windows::Win32::System::Com::{CLSCTX_INPROC_SERVER, CoCreateInstance};
use windows::Win32::UI::Accessibility::{
    CLSID_AccPropServices, IAccPropServices, Name_Property_GUID, PROPID_ACC_NAME,
};
use windows::core::PCWSTR;
use windows_sys::Win32::Foundation::{HWND, LPARAM, LRESULT, WPARAM};
use windows_sys::Win32::Graphics::Gdi::{DEFAULT_GUI_FONT, GetStockObject};
use windows_sys::Win32::System::LibraryLoader::GetModuleHandleW;
use windows_sys::Win32::UI::Controls::{BST_CHECKED, BST_UNCHECKED};
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
    EnableWindow, GetFocus, SetFocus, VK_DELETE, VK_DOWN, VK_ESCAPE, VK_F1, VK_F5, VK_LEFT, VK_RETURN, VK_RIGHT, VK_TAB,
    VK_UP,
};
use windows_sys::Win32::UI::WindowsAndMessaging::*;

use super::changed_files::WatchSession;
use super::favorites::{Favorite, FavoriteAction, FavoriteKind, FavoriteView};
use super::file_results::{ResultCommand, ResultPosition, ResultView};
use super::indexed_recent::{self, IndexRequest, Snapshot};
use super::name_jump::{self, NameJump};
use super::panel_commands;
use super::quick_filters::{FilterSelection, Slots};
use super::recent_files::{HISTORY_KEYS, HistoryAction};
use super::search_pattern::{Pattern, Scope};
use super::{
    ComApartment, Modifiers, NvdaController, PanelAction, focus_in_order, hiword, last_error_message, loword,
    is_repeated_dialog_action, numbered_choices, panel_key_modifiers, read_window_text, register_class, shift_pressed, wide,
    shortcut_bindings::Bindings, show_info_prompt, speak_after_opening, speak_mark_change, ViewOptions,
};

const CLASS: &str = "AmigaFmCommandPicker";
const QUERY_ID: u16 = 3401;
const RESULT_ID: u16 = 3402;
const ACCEPT_ID: u16 = 3403;
const CLOSE_ID: u16 = 3404;
const MANAGE_ID: u16 = 3405;
const FAVORITE_VIEW_ID: u16 = 3406;
const LAST_FAVORITE_VIEW_ID: u16 = FAVORITE_VIEW_ID + FavoriteView::OPTIONS.len() as u16 - 1;
const FILE_DETAILS_TIMER: usize = 1;
const WATCH_SCAN_TIMER: usize = 2;
const NAME_JUMP_TIMER: usize = 3;
const FILE_DETAILS_READY: u32 = WM_APP + 21;
const ACCESSIBLE_NAME_PROPERTIES: [windows::core::GUID; 2] = [PROPID_ACC_NAME, Name_Property_GUID];

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Target {
    Menu(u16),
    Panel(PanelAction),
    Favorite {
        index: usize,
        kind: FavoriteKind,
        action: Option<(FavoriteView, FavoriteAction)>,
    },
    FavoriteSlot(u8),
    Drive(u8),
    Choice(usize),
    CloudUseFolder,
    CloudFolderUp,
    WebDavCopy { index: usize, can_save: bool },
    SaveWebDavCopy(usize),
    TypeTransferFolder,
    ClearTransferHistory,
    FrequentTransferFolders,
    RecentFile { index: usize, action: HistoryAction },
    DeferredFile { index: usize, action: HistoryAction },
    ClearRecentFiles,
    ChangedFile { index: usize, action: HistoryAction },
    CheckWatchedFolders,
    AddWatchedFolder,
    ManageWatchedFolders,
    WatchScanDetails,
    WatchedStatus,
    IndexedFile { index: usize, action: HistoryAction },
    FileResultFilters(Option<usize>),
    FileResultCommands,
    FileResultCommand(ResultCommand),
    OpenWatchedFolders,
    RefreshIndexedFiles,
    IndexedScope,
    IndexedExclusions,
    IndexedUnavailable,
    IndexedStatus,
    ApplySearchScope,
    AddSearchFolder,
    SearchLibraryItem { index: usize, action: HistoryAction },
}


impl Target {
    fn file_index(self) -> Option<usize> {
        match self {
            Self::RecentFile { index, .. } | Self::DeferredFile { index, .. }
            | Self::ChangedFile { index, .. }
            | Self::IndexedFile { index, .. } => Some(index),
            _ => None,
        }
    }
}

#[derive(Clone)]
pub(super) struct Entry {
    pub target: Target,
    pub label: String,
    pub search_name: Option<String>,
}

impl Entry {
    fn marked_label(&self, options: ViewOptions) -> String {
        // Use the full file name. It can contain the same punctuation as the details.
        if let Some(name) = self.search_name.as_deref().filter(|name| !name.is_empty()) {
            if let Some(details) = self.label.strip_prefix(name) {
                return format!("{}{details}", options.item_mark_message(name, true));
            }
            if matches!(self.target, Target::ChangedFile { .. })
                && let Some((kind, rest)) = self.label.split_once(". ")
                && let Some(details) = rest.strip_prefix(name)
            {
                return format!("{}. {kind}{details}", options.item_mark_message(name, true));
            }
        }
        options.item_mark_message(&self.label, true)
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Mode {
    Palette,
    Help,
    Favorites(FavoriteView),
    FavoriteAssignments,
    RecentFiles,
    DeferredFiles,
    ChangedFiles,
    IndexedRecent,
    WatchedFolders,
    WideSearchScope,
    SearchHistory,
    SavedSearches,
    QuickFilters,
    FileResultFilters { search: bool },
    FileResultCommands,
    AudioClipCommands,
    AudioClipFormats,
    AudioActions,
    PdfActions,
    QuickFilterDigits,
    QuickFilterAssignment,
    WebDavCopies,
    Drives(usize),
    CloudFolders(super::cloud_folders::Provider),
    CloudDestination { provider: super::cloud_folders::Provider, move_mode: bool },
    CloudFolderSettings,
    OpenApplications,
    AddApplication,
    ConfigureApplications,
    ChooseEditor,
    ChooseQuickApplication,
    TransferDestinations { frequent: bool, moving: bool },
}

impl Mode {
    fn is_file_history_view(self) -> bool {
        matches!(self, Self::RecentFiles | Self::ChangedFiles | Self::IndexedRecent | Self::DeferredFiles)
    }

    fn title(self) -> &'static str {
        match self {
            Self::Palette => "Paleta poleceń",
            Self::Help => "Skróty klawiaturowe",
            Self::Favorites(_) => "Ulubione",
            Self::FavoriteAssignments => "Wybierz skrót ulubionego",
            Self::RecentFiles => "Ostatnio otwierane w Amiga FM",
            Self::DeferredFiles => super::deferred_files::TITLE,
            Self::ChangedFiles => super::changed_files::TITLE,
            Self::IndexedRecent => super::indexed_recent::TITLE,
            Self::WatchedFolders => "Obserwowane foldery",
            Self::WideSearchScope => "Zakres wyszukiwania",
            Self::SearchHistory => "Ostatnio wyszukiwane frazy",
            Self::SavedSearches => "Zapisane wyszukiwania",
            Self::QuickFilters => "Szybkie filtry panelu",
            Self::FileResultFilters { search: true } => "Szybkie filtry wyników wyszukiwania",
            Self::FileResultFilters { search: false } => "Szybkie filtry ostatnich plików",
            Self::FileResultCommands => "Operacje na wynikach",
            Self::AudioClipCommands => "Polecenia fragmentu audio",
            Self::AudioClipFormats => "Wybierz format fragmentu audio",
            Self::AudioActions => "Paleta poleceń odtwarzacza",
            Self::PdfActions => "Polecenia podglądu PDF",
            Self::QuickFilterDigits => "Przypisania szybkich filtrów",
            Self::QuickFilterAssignment => "Wybierz filtr dla cyfry",
            Self::WebDavCopies => crate::remote_edit::COPIES_LABEL,
            Self::Drives(0) => "Wybierz dysk lewego panelu",
            Self::Drives(_) => "Wybierz dysk prawego panelu",
            Self::CloudFolders(provider) => provider.name(),
            Self::CloudDestination { provider, move_mode } => {
                if move_mode { provider.move_name() } else { provider.copy_name() }
            }
            Self::CloudFolderSettings => "Przypisz folder chmury",
            Self::OpenApplications => "Otwórz w aplikacji z listy Amiga FM",
            Self::AddApplication => "Dodaj aplikację dla tego typu pliku",
            Self::ConfigureApplications => "Zarządzaj aplikacjami dla typu pliku",
            Self::ChooseEditor => "Wybierz edytor dla typu pliku",
            Self::ChooseQuickApplication => "Wybierz szybką aplikację dla typu pliku",
            Self::TransferDestinations { frequent: true, .. } => "Najczęściej używane cele",
            Self::TransferDestinations { moving: false, .. } => "Kopiuj do",
            Self::TransferDestinations { moving: true, .. } => "Przenieś do",
        }
    }

    fn input_label(self) -> &'static str {
        match self {
            Self::Palette | Self::FileResultCommands | Self::AudioActions | Self::AudioClipCommands | Self::PdfActions => "Szukaj polecenia",
            Self::AudioClipFormats => "Szukaj formatu",
            Self::Help => "Filtruj skróty klawiaturowe",
            Self::Favorites(_) => "Szukaj w ulubionych plikach i folderach",
            Self::FavoriteAssignments => "Szukaj klawisza lub przypisanego wpisu",
            Self::RecentFiles => "Szukaj w historii plików",
            Self::DeferredFiles => "Filtruj odłożone pliki",
            Self::ChangedFiles => "Szukaj w nowych i zmienionych plikach",
            Self::IndexedRecent => "Szukaj w ostatnich plikach",
            Self::WatchedFolders => "Szukaj obserwowanego folderu",
            Self::WideSearchScope => "Filtruj foldery w zakresie",
            Self::SearchHistory => "Filtruj wyszukiwane frazy",
            Self::SavedSearches => "Filtruj zapisane wyszukiwania",
            Self::QuickFilters | Self::FileResultFilters { .. } | Self::QuickFilterDigits | Self::QuickFilterAssignment => "Szukaj filtru lub przypisania",
            Self::WebDavCopies => "Szukaj kopii roboczej",
            Self::Drives(_) => "Szukaj dysku",
            Self::CloudFolders(_) | Self::CloudDestination { .. } => "Szukaj folderu chmury",
            Self::CloudFolderSettings => "Szukaj nazwy chmury",
            Self::OpenApplications
            | Self::AddApplication
            | Self::ChooseEditor
            | Self::ChooseQuickApplication => "Szukaj aplikacji",
            Self::ConfigureApplications => "Szukaj działania",
            Self::TransferDestinations { .. } => "Szukaj folderu docelowego",
        }
    }

    fn accept_label(self) -> &'static str {
        match self {
            Self::Favorites(_) => "Przejdź do",
            Self::FavoriteAssignments => "&Wybierz",
            Self::OpenApplications => "&Otwórz",
            Self::AddApplication => "&Dodaj",
            Self::ChooseEditor | Self::ChooseQuickApplication => "&Otwórz i zapamiętaj",
            Self::ConfigureApplications => "&Wykonaj",
            Self::TransferDestinations { .. } | Self::RecentFiles | Self::ChangedFiles | Self::WatchedFolders
            | Self::WideSearchScope => "&Wybierz",
            Self::SearchHistory | Self::SavedSearches => "&Szukaj",
            Self::IndexedRecent => "&Wybierz",
            Self::DeferredFiles => "&Otwórz",
            Self::QuickFilters | Self::FileResultFilters { .. } | Self::QuickFilterDigits | Self::QuickFilterAssignment => "&Wybierz",
            Self::WebDavCopies => "&Pokaż plik",
            Self::CloudFolders(_) => "&Otwórz folder",
            Self::CloudDestination { .. } => "&Wybierz",
            Self::CloudFolderSettings => "&Wybierz chmurę",
            Self::AudioClipFormats => "&Wybierz plik",
            Self::Palette | Self::FileResultCommands | Self::AudioActions | Self::AudioClipCommands | Self::PdfActions => "&Wykonaj",
            _ => "Wykonaj",
        }
    }

    fn numbered(self) -> bool {
        matches!(
            self,
            Self::OpenApplications
                | Self::AddApplication
                | Self::ConfigureApplications
                | Self::ChooseEditor
                | Self::ChooseQuickApplication
                | Self::CloudFolders(_)
                | Self::CloudDestination { .. }
                | Self::CloudFolderSettings
                | Self::TransferDestinations { .. }
        )
    }

    fn favorite_view(self) -> Option<FavoriteView> {
        match self {
            Self::Favorites(view) => Some(view),
            _ => None,
        }
    }

    fn opens_unique_favorite_folder(self) -> bool {
        matches!(self, Self::Favorites(FavoriteView::All | FavoriteView::Folders))
    }

    fn has_access_keys(self) -> bool {
        matches!(self, Self::Palette | Self::FileResultCommands | Self::AudioActions | Self::AudioClipCommands | Self::AudioClipFormats | Self::PdfActions | Self::WatchedFolders | Self::WideSearchScope | Self::QuickFilters | Self::FileResultFilters { .. } | Self::QuickFilterDigits | Self::QuickFilterAssignment | Self::WebDavCopies)
            || self.file_history() || self.numbered() || self.favorite_view().is_some()
    }

    fn file_history(self) -> bool {
        matches!(self, Self::RecentFiles | Self::ChangedFiles | Self::IndexedRecent
            | Self::SearchHistory | Self::SavedSearches | Self::DeferredFiles)
    }

    fn pattern_scope(self) -> Scope {
        if matches!(self, Self::Favorites(_) | Self::RecentFiles | Self::DeferredFiles | Self::ChangedFiles
            | Self::IndexedRecent | Self::WatchedFolders | Self::WebDavCopies)
        {
            Scope::FileFilter
        } else {
            Scope::Label
        }
    }

    fn selection_help(self) -> Option<&'static str> {
        match self {
            mode if mode.opens_unique_favorite_folder() => Some(panel_commands::FAVORITE_LETTER_HELP),
            Self::QuickFilters => Some("Strzałki wybierają filtr, Enter go stosuje. Zmień przypisania cyfr otwiera ustawienia filtrów. Escape wraca do panelu."),
            Self::FavoriteAssignments => Some("Strzałki wybierają klawisz. Enter przypisuje wskazany klawisz lub usuwa bieżące przypisanie. Escape wraca do ulubionych."),
            Self::FileResultFilters { .. } => Some("Strzałki wybierają filtr, Enter go stosuje. Zmień przypisania cyfr otwiera ustawienia filtrów. Escape wraca do wyników."),
            Self::FileResultCommands => Some("Enter wykonuje wybrane polecenie. Escape wraca do wyników."),
            Self::QuickFilterDigits => Some("Wybierz cyfrę strzałkami i naciśnij Enter. Escape wraca do listy filtrów."),
            Self::QuickFilterAssignment => Some("Enter zapisuje przypisanie. Gdy filtr jest przypisany do innej cyfry, oba przypisania zamienią się miejscami. Escape wraca do cyfr."),
            Self::WebDavCopies => Some(crate::remote_edit::COPIES_HELP),
            Self::CloudDestination { move_mode, .. } => Some(if move_mode {
                "Wybierz podfolder strzałkami i otwórz go Enterem. Przenieś tutaj przechodzi do potwierdzenia. Escape wraca do panelu."
            } else {
                "Wybierz podfolder strzałkami i otwórz go Enterem. Kopiuj tutaj przechodzi do potwierdzenia. Escape wraca do panelu."
            }),
            _ => None,
        }
    }

    fn secondary_button(self) -> Option<(&'static str, i32)> {
        match self {
            Self::Favorites(_) => Some(("Zarzą&dzaj…", 100)),
            Self::WebDavCopies => Some((crate::remote_edit::SAVE_BOTH_BUTTON, 172)),
            _ => None,
        }
    }

    fn history_keys(self) -> &'static str {
        match self {
            Self::DeferredFiles => "Enter otwiera plik. Ctrl+Enter przechodzi do jego folderu. Usunięcie wpisu pozostawia plik na dysku.",
            Self::ChangedFiles => "Enter otwiera plik. Ctrl+Enter przechodzi do folderu. F5 sprawdza foldery w tle. Zachowujesz dostęp do listy, a Escape zamyka ją i anuluje oczekiwanie. Delete ukrywa wpis do następnej zmiany. Wynik ostatniego sprawdzenia podaje niedostępne foldery.",
            Self::IndexedRecent => "Enter otwiera plik. Ctrl+Enter przechodzi do folderu. F5 odświeża indeks w tle. Na końcu listy są obserwowane foldery i zakres indeksu. Wykluczone foldery otwierają ustawienia historii plików.",
            Self::SearchHistory => "Enter wyszukuje wybraną frazę. Delete usuwa frazę z historii.",
            Self::SavedSearches => "Enter ponownie przeszukuje zapisane foldery. Delete usuwa zapisane wyszukiwanie.",
            _ => HISTORY_KEYS,
        }
    }

    fn empty_history(self) -> Option<&'static str> {
        match self {
            Self::RecentFiles => Some("Brak ostatnio otwieranych plików."),
            Self::DeferredFiles => Some("Brak odłożonych plików."),
            Self::SearchHistory => Some("Brak ostatnio wyszukiwanych fraz."),
            Self::SavedSearches => Some("Brak zapisanych wyszukiwań."),
            _ => None,
        }
    }

    fn close_label(self) -> &'static str {
        match self {
            Self::TransferDestinations { frequent: true, .. } => "&Wróć",
            mode if mode.has_access_keys() => "&Zamknij",
            _ => "Zamknij",
        }
    }
}

struct Picker<'a> {
    mode: Mode,
    entries: Cow<'a, [Entry]>,
    palette_search: Option<Vec<PaletteSearch>>,
    favorite_list: Option<FavoriteList<'a>>,
    favorite_help: bool,
    result_help: bool,
    range_selection: Option<super::range_selection::RangeSelection>,
    require_enter: bool,
    announce_history: bool,
    index: Option<IndexList<'a>>,
    watched: Option<WatchedList<'a>>,
    watch_scan: Option<&'a mut WatchSession>,
    files: Option<FileList<'a>>,
    details: Option<PendingDetails>,
    nvda: &'a NvdaController,
    visible: Vec<usize>,
    name_jump: NameJump,
    return_focus: HWND,
    query: HWND,
    list: HWND,
    accept: HWND,
    manage: HWND,
    favorite_views: [HWND; FavoriteView::OPTIONS.len()],
    close: HWND,
    done: bool,
    result: Option<Target>,
}

struct IndexList<'a> {
    snapshot: &'a mut Snapshot,
    request: Option<IndexRequest>,
    filters: &'a Slots,
    position: &'a mut ResultPosition,
}

struct WatchedList<'a> {
    view: &'a mut ResultView,
    filters: &'a Slots,
    position: &'a mut ResultPosition,
}

struct FileList<'a> {
    paths: Cow<'a, [PathBuf]>,
    bindings: &'a Bindings,
    options: ViewOptions,
    undo_unavailable: Option<&'static str>,
}

impl FileList<'_> {
    fn file(&self, index: usize) -> Option<&Path> {
        self.paths.get(index)
            .map(PathBuf::as_path)
    }
}

struct PendingDetails {
    path: PathBuf,
    manual: bool,
    cancelled: Arc<AtomicBool>,
    result: mpsc::Receiver<Option<String>>,
}

impl Drop for PendingDetails {
    fn drop(&mut self) {
        self.cancelled.store(true, Ordering::Release);
    }
}

#[derive(Default)]
struct PickerOptions<'a> {
    palette_search: Option<Vec<PaletteSearch>>,
    favorite_list: Option<FavoriteList<'a>>,
    quiet_history: bool,
    announcement: Option<&'a str>,
    index: Option<IndexList<'a>>,
    watched: Option<WatchedList<'a>>,
    watch_scan: Option<&'a mut WatchSession>,
    refresh_index: bool,
    files: Option<FileList<'a>>,
}

#[derive(Default)]
pub(super) struct FavoritePosition {
    query: String,
    row: Option<usize>,
    pub(super) announcement: Option<String>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum FavoriteEdit {
    Assign(u8),
    Remove,
}

pub(super) struct FavoriteUpdate {
    pub entries: Option<Vec<Entry>>,
    pub announcement: String,
}

type EditFavorite<'a> = dyn FnMut(HWND, usize, FavoriteEdit) -> Option<FavoriteUpdate> + 'a;

struct FavoriteList<'a> {
    bindings: &'a Bindings,
    favorites: &'a [Favorite],
    names: &'a [String],
    position: &'a mut FavoritePosition,
    announce: bool,
    edit: &'a mut EditFavorite<'a>,
}

pub(super) unsafe fn register() -> Result<(), String> {
    register_class(CLASS, Some(window_proc))
}

pub(super) unsafe fn show(
    owner: HWND,
    mode: Mode,
    entries: &[Entry],
    nvda: &NvdaController,
) -> Result<Option<Target>, String> {
    show_at(owner, mode, entries, None, nvda)
}

pub(super) unsafe fn show_at(
    owner: HWND,
    mode: Mode,
    entries: &[Entry],
    preferred: Option<Target>,
    nvda: &NvdaController,
) -> Result<Option<Target>, String> {
    show_history_at(owner, mode, entries, preferred, nvda, true)
}

pub(super) unsafe fn show_history_at(
    owner: HWND,
    mode: Mode,
    entries: &[Entry],
    preferred: Option<Target>,
    nvda: &NvdaController,
    announce_history: bool,
) -> Result<Option<Target>, String> {
    show_dialog(owner, mode, Cow::Borrowed(entries), preferred, nvda, PickerOptions {
        quiet_history: !announce_history,
        ..Default::default()
    })
}

// Open a list again at the given row and say what has just changed.
pub(super) unsafe fn show_again_at(
    owner: HWND,
    mode: Mode,
    entries: &[Entry],
    preferred: Option<Target>,
    nvda: &NvdaController,
    announcement: Option<&str>,
) -> Result<Option<Target>, String> {
    show_dialog(owner, mode, Cow::Borrowed(entries), preferred, nvda, PickerOptions {
        announcement,
        ..Default::default()
    })
}

pub(super) unsafe fn show_indexed_recent(
    owner: HWND,
    snapshot: &mut Snapshot,
    refresh: bool,
    preferred: Option<Target>,
    nvda: &NvdaController,
    options: ViewOptions,
    bindings: &Bindings,
    filters: &Slots,
    undo_unavailable: Option<&'static str>,
    announcement: Option<&str>,
) -> Result<(Option<Target>, ResultPosition), String> {
    let entries = snapshot.entries(refresh, options.announce_collection_folder);
    let mut position = ResultPosition::default();
    let target = show_dialog(owner, Mode::IndexedRecent, Cow::Owned(entries), preferred, nvda, PickerOptions {
        quiet_history: !options.announce_history_views,
        announcement,
        index: Some(IndexList { snapshot, request: None, filters, position: &mut position }),
        refresh_index: refresh,
        files: Some(FileList { paths: Cow::Borrowed(&[]), bindings, options, undo_unavailable }),
        ..Default::default()
    })?;
    Ok((target, position))
}

pub(super) unsafe fn show_file_results(
    owner: HWND, mode: Mode, entries: &[Entry], paths: &[PathBuf], preferred: Option<Target>,
    nvda: &NvdaController, options: ViewOptions, bindings: &Bindings, filters: &Slots,
    view: &mut ResultView,
    undo_unavailable: Option<&'static str>,
    announcement: Option<&str>,
) -> Result<(Option<Target>, ResultPosition), String> {
    let mut position = ResultPosition::default();
    let target = show_dialog(owner, mode, Cow::Borrowed(entries), preferred, nvda, PickerOptions {
        quiet_history: !options.announce_history_views,
        announcement,
        watched: Some(WatchedList { view, filters, position: &mut position }),
        files: Some(FileList { paths: Cow::Borrowed(paths), bindings, options, undo_unavailable }),
        ..Default::default()
    })?;
    Ok((target, position))
}

pub(super) unsafe fn show_watched_changes(
    owner: HWND, history: &mut WatchSession, preferred: Option<Target>, nvda: &NvdaController,
    options: ViewOptions, bindings: &Bindings, filters: &Slots, view: &mut ResultView,
    undo_unavailable: Option<&'static str>,
    announcement: Option<&str>,
) -> Result<(Option<Target>, ResultPosition), String> {
    let entries = history.entries(options.announce_collection_folder);
    let paths = Cow::Owned(history.paths());
    let mut position = ResultPosition::default();
    let target = show_dialog(owner, Mode::ChangedFiles, Cow::Owned(entries), preferred, nvda, PickerOptions {
        quiet_history: !options.announce_history_views,
        announcement,
        watched: Some(WatchedList { view, filters, position: &mut position }),
        watch_scan: Some(history),
        files: Some(FileList { paths, bindings, options, undo_unavailable }),
        ..Default::default()
    })?;
    Ok((target, position))
}

pub(super) unsafe fn show_favorites<'a>(
    owner: HWND,
    view: FavoriteView,
    entries: &'a [Entry],
    preferred: Option<Target>,
    nvda: &'a NvdaController,
    bindings: &'a Bindings,
    favorites: &'a [Favorite],
    names: &'a [String],
    position: &'a mut FavoritePosition,
    announce: bool,
    edit: &'a mut EditFavorite<'a>,
) -> Result<Option<Target>, String> {
    show_dialog(owner, Mode::Favorites(view), Cow::Borrowed(entries), preferred, nvda, PickerOptions {
        favorite_list: Some(FavoriteList { bindings, favorites, names, position, announce, edit }),
        ..Default::default()
    })
}

pub(super) unsafe fn show_palette(
    owner: HWND,
    entries: &[Entry],
    nvda: &NvdaController,
    description: impl Fn(Target) -> Option<&'static str>,
) -> Result<Option<Target>, String> {
    show_palette_in_mode(owner, Mode::Palette, entries, nvda, description)
}

pub(super) unsafe fn show_palette_in_mode(
    owner: HWND, mode: Mode, entries: &[Entry], nvda: &NvdaController,
    description: impl Fn(Target) -> Option<&'static str>,
) -> Result<Option<Target>, String> {
    let search = entries
        .iter()
        .map(|entry| PaletteSearch {
            caption: fold_search_text(&entry.label),
            description: description(entry.target).map_or_else(String::new, fold_search_text),
        })
        .collect();
    show_dialog(owner, mode, Cow::Borrowed(entries), None, nvda, PickerOptions {
        palette_search: Some(search),
        ..Default::default()
    })
}

unsafe fn show_dialog<'a>(
    owner: HWND,
    mode: Mode,
    entries: Cow<'a, [Entry]>,
    preferred: Option<Target>,
    nvda: &'a NvdaController,
    options: PickerOptions<'a>,
) -> Result<Option<Target>, String> {
    let previous_focus = GetFocus();
    let mut state = Picker {
        mode,
        entries,
        palette_search: options.palette_search,
        favorite_list: options.favorite_list,
        favorite_help: false,
        result_help: false,
        range_selection: None,
        require_enter: numbered_choices::requires_enter(owner),
        announce_history: !options.quiet_history,
        index: options.index,
        watched: options.watched,
        watch_scan: options.watch_scan,
        files: options.files,
        details: None,
        nvda,
        visible: Vec::new(),
        name_jump: NameJump::default(),
        return_focus: null_mut(),
        query: null_mut(),
        list: null_mut(),
        accept: null_mut(),
        manage: null_mut(),
        favorite_views: [null_mut(); FavoriteView::OPTIONS.len()],
        close: null_mut(),
        done: false,
        result: None,
    };
    // Keep ownership for modality, but give the destination its own switcher entry.
    let transfer = matches!(mode, Mode::TransferDestinations { .. });
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT | if transfer { WS_EX_APPWINDOW } else { 0 },
        wide(CLASS).as_ptr(),
        wide(mode.title()).as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        640,
        430,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        (&mut state as *mut Picker<'_>).cast(),
    );
    if hwnd.is_null() {
        return Err(last_error_message("nie udało się otworzyć listy poleceń"));
    }
    EnableWindow(owner, 0);
    if let Some(favorite_list) = &state.favorite_list {
        let query = wide(&favorite_list.position.query);
        let row = favorite_list.position.row;
        SetWindowTextW(state.query, query.as_ptr());
        let row = row.unwrap_or(0).min(state.visible.len().saturating_sub(1));
        SendMessageW(state.list, LB_SETCURSEL, row, 0);
        state.update_secondary_button();
    }
    if let Some(view) = state.result_view() {
        let query = wide(&view.text_filter);
        SetWindowTextW(state.query, query.as_ptr());
    }
    // Keep the visual caption in both modes. In quiet mode the first focused
    // row supplies the announcement without a window or list name before it.
    let quiet_favorites = state.favorite_list.as_ref().is_some_and(|list| !list.announce);
    let apartment = quiet_favorites.then(|| ComApartment::new().ok()).flatten();
    let accessibility: Option<IAccPropServices> = apartment.as_ref().and_then(|_| {
        CoCreateInstance(&CLSID_AccPropServices, None, CLSCTX_INPROC_SERVER).ok()
    });
    let window = windows::Win32::Foundation::HWND(hwnd);
    if let Some(services) = &accessibility {
        let empty = [0u16];
        for object in [OBJID_WINDOW, OBJID_CLIENT] {
            for property in ACCESSIBLE_NAME_PROPERTIES {
                let _ = services.SetHwndPropStr(window, object as u32, CHILDID_SELF,
                    property, PCWSTR(empty.as_ptr()));
            }
        }
    }
    ShowWindow(hwnd, SW_SHOW);
    let mut guidance = None;
    if let Some(row) = preferred.and_then(|target| {
        state
            .visible
            .iter()
            .position(|&i| state.entries[i].target == target)
    }) {
        SendMessageW(state.list, LB_SETCURSEL, row, 0);
        state.update_secondary_button();
        SetFocus(state.list);
    } else if mode.is_file_history_view() || mode.favorite_view().is_some() || matches!(mode, Mode::SearchHistory | Mode::SavedSearches) || !state.visible.is_empty()
        && (mode.numbered() || mode.file_history()
            || matches!(mode, Mode::WatchedFolders | Mode::WideSearchScope) || mode.selection_help().is_some())
    {
        SetFocus(state.list);
        if mode.numbered() && !matches!(mode, Mode::TransferDestinations { .. }) {
            guidance = Some(format!(
                "{} Alt+S lub Shift+Tab przechodzi do pola szukania.",
                numbered_choices::instruction(state.entries.len(), state.require_enter),
            ));
        } else if mode.file_history() && state.announce_history {
            let speech = if state.entries.is_empty() {
                mode.empty_history().unwrap_or_else(|| mode.history_keys())
            } else {
                mode.history_keys()
            };
            guidance = Some(speech.to_owned());
        }
    } else {
        SetFocus(state.query);
        guidance = Some(format!("{}, pole edycji", mode.input_label()));
    }

    if let Some(announcement) = state.favorite_list.as_mut().and_then(|list| list.position.announcement.take()) {
        speak_after_opening(hwnd, state.nvda, &announcement);
    }
    // The message comes before the keys, which may already be known.
    match (options.announcement, guidance) {
        (Some(announcement), Some(guidance)) => {
            speak_after_opening(hwnd, state.nvda, &format!("{}. {guidance}", announcement.trim_end_matches('.')));
        }
        (Some(announcement), None) => speak_after_opening(hwnd, state.nvda, announcement),
        (None, Some(guidance)) => state.nvda.speak_non_interrupting(&guidance),
        (None, None) => {}
    }
    if options.refresh_index {
        state.start_index_refresh(hwnd);
    }
    if state.watch_scan.as_ref().is_some_and(|history| history.scanning()) {
        state.arm_watch_scan(hwnd);
    }
    if GetFocus() == state.list {
        state.schedule_details(hwnd);
    }
    let mut message: MSG = std::mem::zeroed();
    while !state.done {
        match GetMessageW(&mut message, null_mut(), 0, 0) {
            -1 => break,
            0 => {
                PostQuitMessage(message.wParam as i32);
                break;
            }
            _ => {}
        }
        if matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN)
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
            && GetFocus() == state.list
            && list_key_uses_selection(message.wParam as u16, panel_key_modifiers())
        {
            state.commit_name_jump(hwnd, false);
            state.name_jump.reset();
        }
        if matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN)
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
            && state.handle_favorite_key(hwnd, &message, GetFocus())
        {
            continue;
        }
        if matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN)
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
            && (state.result_help || !is_repeated_dialog_action(&message))
            && state.handle_file_key(hwnd, &message, GetFocus())
        {
            continue;
        }
        if message.message == WM_SYSKEYDOWN && message.wParam == WPARAM::from(b'S')
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
            && panel_key_modifiers() == Modifiers::ALT
        {
            SetFocus(state.query);
            continue;
        }
        if (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
            && mode.numbered()
            && GetFocus() == state.list
            && let Some(index) = numbered_choices::index_for_dialog_message(message.message, message.wParam, panel_key_modifiers())
        {
            if message.lParam & (1 << 30) != 0 {
                continue;
            }
            state.name_jump.reset();
            KillTimer(hwnd, NAME_JUMP_TIMER);
            if let Some(row) = state.visible.iter().position(|&entry| entry == index) {
                SendMessageW(state.list, LB_SETCURSEL, row, 0);
                state.nvda.speak(&state.label(index));
                if !state.require_enter {
                    state.choose(None);
                }
            } else {
                state.nvda.speak("Ta cyfra nie wskazuje widocznej opcji");
            }
            continue;
        }
        if message.message == WM_KEYDOWN
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
        {
            if is_repeated_dialog_action(&message) {
                continue;
            }
            let focus = GetFocus();
            if destination_clipboard_key(mode, focus == state.query, message.wParam, panel_key_modifiers()) {
                // A panel key must neither accept the selection nor replace the clipboard.
                if message.lParam & (1 << 30) == 0 {
                    state.nvda.speak(destination_hint(mode));
                }
                continue;
            }
            if mode.file_history() && state.handle_history_key(&message, focus) {
                continue;
            }
            match message.wParam as u16 {
                VK_ESCAPE => break,
                VK_F1 if matches!(mode, Mode::TransferDestinations { .. }) => {
                    state.nvda.speak(&format!(
                        "Strzałki wybierają folder, Enter zatwierdza. {} {} {}",
                        destination_hint(mode),
                        numbered_choices::instruction(state.entries.len(), state.require_enter),
                        name_jump::PICKER_HELP,
                    ));
                    continue;
                }
                VK_F1 if let Some(help) = mode.selection_help() => {
                    state.nvda.speak(&format!("{help} {}", name_jump::PICKER_HELP));
                    continue;
                }
                VK_F1 => {
                    state.nvda.speak(name_jump::PICKER_HELP);
                    continue;
                }
                VK_LEFT if mode == Mode::OpenApplications && focus == state.list
                    && panel_key_modifiers() == Modifiers::NONE => break,
                VK_TAB => {
                    let mut order = Vec::new();
                    if let Some(view) = state.mode.favorite_view() {
                        order.push(state.favorite_views[favorite_view_index(view)]);
                    }
                    order.extend([state.query, state.list]);
                    if !state.visible.is_empty() {
                        if !state.accept.is_null() {
                            order.push(state.accept);
                        }
                        if !state.manage.is_null() && state.secondary_available() {
                            order.push(state.manage);
                        }
                    }
                    order.push(state.close);
                    focus_in_order(&order, focus, shift_pressed());
                    continue;
                }
                key @ (VK_LEFT | VK_UP | VK_RIGHT | VK_DOWN)
                    if state.favorite_views.contains(&focus) && !focus.is_null() =>
                {
                    focus_in_order(&state.favorite_views, focus, matches!(key, VK_LEFT | VK_UP));
                    if let Some(index) = state
                        .favorite_views
                        .iter()
                        .position(|&item| item == GetFocus())
                    {
                        state.select_favorite_view(FavoriteView::OPTIONS[index]);
                    }
                    continue;
                }
                VK_DOWN if focus == state.query => {
                    if state.visible.is_empty() {
                        state.nvda.speak("Brak wyników");
                    } else {
                        SetFocus(state.list);
                    }
                    continue;
                }
                VK_RETURN if focus == state.close => break,
                VK_RETURN if state.favorite_views.contains(&focus) && !focus.is_null() => {
                    if let Some(index) = state.favorite_views.iter().position(|&item| item == focus)
                    {
                        state.select_favorite_view(FavoriteView::OPTIONS[index]);
                    }
                    continue;
                }
                VK_RETURN if !state.manage.is_null() && focus == state.manage => {
                    state.choose_secondary();
                    continue;
                }
                VK_RETURN if mode != Mode::Help => {
                    state.choose(None);
                    if !state.done && state.selected_index().is_none() {
                        state.nvda.speak("Brak wyników");
                    }
                    continue;
                }
                VK_RETURN if mode == Mode::Help => {
                    if !state.visible.is_empty() {
                        SetFocus(state.list);
                    }
                    continue;
                }
                _ => {}
            }
        }
        if message.message == WM_CHAR && message.hwnd == state.list && GetFocus() == state.list
            && let Some(ch) = char::from_u32(message.wParam as u32)
        {
            if ch.is_alphanumeric() && (!mode.numbered() || !ch.is_ascii_digit()) {
                state.jump_by_name(hwnd, ch);
                continue;
            }
            if mode.numbered() && !ch.is_control() && !ch.is_ascii_digit() {
                SetFocus(state.query);
                SendMessageW(state.query, WM_CHAR, message.wParam, message.lParam);
                continue;
            }
        }
        if mode.has_access_keys()
            && message.message == WM_SYSCHAR
            && IsDialogMessageW(hwnd, &message) != 0
        {
            continue;
        }
        TranslateMessage(&message);
        DispatchMessageW(&message);
    }
    if state.result_view().is_some() {
        let position = state.result_position();
        let query = read_window_text(state.query);
        if let Some(index) = &mut state.index {
            index.snapshot.view.text_filter = query;
            *index.position = position;
        } else if let Some(watched) = &mut state.watched {
            watched.view.text_filter = query;
            *watched.position = position;
        }
    }
    if let Some(services) = &accessibility {
        for object in [OBJID_WINDOW, OBJID_CLIENT] {
            let _ = services.ClearHwndProps(window, object as u32, CHILDID_SELF, &ACCESSIBLE_NAME_PROPERTIES);
        }
    }
    EnableWindow(owner, 1);
    DestroyWindow(hwnd);
    if !previous_focus.is_null() && IsWindow(previous_focus) != 0 {
        SetFocus(previous_focus);
    } else {
        SetFocus(owner);
    }
    Ok(state.result)
}

impl Picker<'_> {
    unsafe fn check_favorite_view(&self, view: FavoriteView) {
        for (&option, &control) in FavoriteView::OPTIONS.iter().zip(&self.favorite_views) {
            let checked = if option == view {
                BST_CHECKED
            } else {
                BST_UNCHECKED
            };
            SendMessageW(control, BM_SETCHECK, checked as WPARAM, 0);
        }
    }

    unsafe fn select_favorite_view(&mut self, view: FavoriteView) {
        self.mode = Mode::Favorites(view);
        self.check_favorite_view(view);
        self.refresh();
        let label = view.button_label().trim_start_matches('&');
        if self.visible.is_empty() {
            self.nvda.speak_non_interrupting("Brak wyników.");
        } else if self.favorite_list.as_ref().is_some_and(|list| list.announce) {
            self.nvda.speak_non_interrupting(label);
        }
    }

    fn label(&self, index: usize) -> String {
        let name = &self.entries[index].label;
        if self.mode.numbered() {
            numbered_choices::label(index, name)
        } else if let Some(file_index) = self.entries[index].target.file_index()
            && let Some(view) = self.result_view() && let Some(path) = self.result_file_path(file_index)
            && view.marked.contains(path)
        {
            self.entries[index].marked_label(self.files.as_ref().map(|files| files.options).unwrap_or_default())
        } else {
            name.clone()
        }
    }

    unsafe fn refresh(&mut self) {
        let previous = if self.mode == Mode::Palette && GetFocus() == self.query {
            None
        } else {
            self.selected_index()
        };
        self.refresh_entries(previous);
    }

    unsafe fn refresh_entries(&mut self, previous: Option<usize>) {
        self.name_jump.reset();
        KillTimer(GetParent(self.list), NAME_JUMP_TIMER);
        self.range_selection = None;
        let query = read_window_text(self.query);
        let expression = Pattern::filter_expression(&query, self.mode.pattern_scope());
        self.visible = if let Some(result) = &expression {
            result.as_ref().map_or_else(
                |_| Vec::new(),
                |pattern| matching_pattern_entries(&self.entries, pattern, self.mode),
            )
        } else if let Some(search) = &self.palette_search {
            matching_palette_entries(search, &query)
        } else {
            matching_entries(&self.entries, &query, self.mode)
        };
        if let Some(watched) = &self.watched && watched.view.filter.is_some()
            && let Some(files) = &self.files
        {
            self.visible.retain(|&row| match self.entries[row].target {
                Target::ChangedFile { index, .. } => files.paths.get(index).is_some_and(|path| watched.view.matches(path)),
                _ => true,
            });
        }
        SendMessageW(self.list, LB_RESETCONTENT, 0, 0);
        for &index in &self.visible {
            let label = wide(&self.label(index));
            SendMessageW(self.list, LB_ADDSTRING, 0, label.as_ptr() as LPARAM);
        }
        if self.visible.is_empty() {
            let empty = if self.mode.favorite_view().is_some() && self.entries.is_empty() {
                    "Brak ulubionych. Dodaj plik lub folder w menu Ulubione."
                } else if self.entries.is_empty() {
                    self.mode.empty_history().unwrap_or("Brak wyników")
                } else {
                    "Brak wyników"
                };
            let label = wide(&expression
                .as_ref()
                .and_then(|result| result.as_ref().err())
                .map_or_else(|| empty.to_owned(), ToString::to_string));
            SendMessageW(self.list, LB_ADDSTRING, 0, label.as_ptr() as LPARAM);
        }
        let selection = previous
            .and_then(|index| self.visible.iter().position(|&i| i == index))
            .unwrap_or(0);
        SendMessageW(self.list, LB_SETCURSEL, selection, 0);
        if !self.accept.is_null() {
            EnableWindow(self.accept, i32::from(!self.visible.is_empty()));
        }
        self.update_secondary_button();
    }

    unsafe fn jump_by_name(&mut self, hwnd: HWND, ch: char) {
        let row = SendMessageW(self.list, LB_GETCURSEL, 0, 0) as usize;
        let start = self.name_jump.pending_index().unwrap_or(row.min(self.visible.len().saturating_sub(1)));
        let visible = &self.visible;
        let entries = &self.entries;
        let names = self.favorite_list.as_ref().map_or(&[][..], |list| list.names);
        if let Some(found) = self.name_jump.advance(visible.len(), start, Instant::now(), ch, |row| {
            visible.get(row).map(|&index| jump_entry_names(&entries[index], names))
        }) {
            let folder = self.mode.opens_unique_favorite_folder()
                && matches!(entries[visible[found]].target, Target::Favorite { kind: FavoriteKind::Folder, .. });
            self.name_jump.set_pending_index((found != row || folder).then_some(found));
        }
        if self.name_jump.pending_index().is_none() {
            KillTimer(hwnd, NAME_JUMP_TIMER);
        } else if SetTimer(hwnd, NAME_JUMP_TIMER, name_jump::FOCUS_DELAY_MS, None) == 0 {
            self.commit_name_jump(hwnd, true);
        }
    }

    unsafe fn finish_name_jump(&mut self, hwnd: HWND) {
        KillTimer(hwnd, NAME_JUMP_TIMER);
        if GetFocus() != self.list {
            self.name_jump.reset();
            return;
        }
        let Some(remaining) = self.name_jump.focus_delay(Instant::now()) else { return; };
        if !remaining.is_zero() && SetTimer(hwnd, NAME_JUMP_TIMER, remaining.as_millis().max(1) as u32, None) != 0 {
            return;
        }
        self.commit_name_jump(hwnd, true);
    }

    unsafe fn commit_name_jump(&mut self, hwnd: HWND, announce: bool) {
        let Some(row) = self.name_jump.take_pending_index() else { return; };
        KillTimer(hwnd, NAME_JUMP_TIMER);
        let Some(&entry) = self.visible.get(row) else { return; };
        if announce && self.mode.opens_unique_favorite_folder()
            && matches!(self.entries[entry].target, Target::Favorite { kind: FavoriteKind::Folder, .. })
        {
            let names = self.favorite_list.as_ref().map_or(&[][..], |list| list.names);
            let visible_names = self.visible.iter().enumerate()
                .map(|(row, &index)| (row, jump_entry_names(&self.entries[index], names)));
            if self.name_jump.unique_match(visible_names) == Some(row) {
                self.choose_entry(entry, None);
                return;
            }
        }
        if SendMessageW(self.list, LB_GETCURSEL, 0, 0) as usize == row {
            return;
        }
        SendMessageW(self.list, LB_SETCURSEL, row, 0);
        self.range_selection = None;
        self.update_secondary_button();
        if announce && GetForegroundWindow() != hwnd {
            self.nvda.speak_non_interrupting(&self.label(entry));
        }
        self.schedule_details(hwnd);
    }

    unsafe fn selected_index(&self) -> Option<usize> {
        let row = SendMessageW(self.list, LB_GETCURSEL, 0, 0);
        self.visible.get(row as usize).copied()
    }

    unsafe fn secondary_available(&self) -> bool {
        self.selected_index().is_some_and(|index| {
            matches!(self.entries[index].target, Target::Favorite { .. } | Target::WebDavCopy { can_save: true, .. })
        })
    }

    unsafe fn update_secondary_button(&self) {
        if !self.manage.is_null() {
            EnableWindow(self.manage, i32::from(self.secondary_available()));
        }
    }

    unsafe fn choose_secondary(&mut self) {
        if !self.secondary_available() {
            return;
        }
        match self.selected_index().map(|index| self.entries[index].target) {
            Some(Target::WebDavCopy { index, can_save: true }) => {
                self.result = Some(Target::SaveWebDavCopy(index));
                self.done = true;
            }
            _ => self.choose(Some(FavoriteAction::Manage)),
        }
    }

    unsafe fn start_index_refresh(&mut self, window: HWND) {
        let Some(index) = self.index.as_mut() else { return; };
        if index.request.is_some() {
            return;
        }
        match index.snapshot.refresh(window) {
            Ok(request) => {
                index.request = Some(request);
                if self.entries.first().is_some_and(|entry| entry.target == Target::IndexedStatus && entry.label != indexed_recent::LOADING) {
                    self.entries = Cow::Owned(index.snapshot.entries(true, self.files.as_ref().is_some_and(|files| files.options.announce_collection_folder)));
                    self.refresh();
                }
            }
            Err(_) => {
                self.result = Some(Target::IndexedUnavailable);
                self.done = true;
            }
        }
    }

    unsafe fn finish_index_refresh(&mut self, id: usize) {
        let previous = self.selected_index().map(|index| self.entries[index].target);
        let Some(index) = self.index.as_mut() else { return; };
        if index.request.as_ref().is_none_or(|request| request.id != id) {
            return;
        }
        let Some(request) = index.request.take() else { return; };
        let selected = match request.finish(index.snapshot, previous) {
            Ok(selected) => selected,
            Err(_) => {
                self.result = Some(Target::IndexedUnavailable);
                self.done = true;
                return;
            }
        };
        self.entries = Cow::Owned(index.snapshot.entries(false, self.files.as_ref().is_some_and(|files| files.options.announce_collection_folder)));
        let preserve = selected.and_then(|selected| self.entries.iter().position(|entry| entry.target == selected));
        self.refresh_entries(preserve);
        if GetFocus() == self.list
            && (previous == Some(Target::IndexedStatus) || previous.is_some() && preserve.is_none())
            && let Some(index) = self.selected_index()
        {
            self.nvda.speak_non_interrupting(&self.entries[index].label);
        }
    }

    unsafe fn request_watch_scan(&mut self, window: HWND) {
        if !self.entries.iter().any(|entry| entry.target == Target::CheckWatchedFolders) {
            self.nvda.speak("Najpierw dodaj obserwowany folder.");
            return;
        }
        if self.result_help {
            self.nvda.speak("Sprawdź obserwowane foldery w tle.");
            return;
        }
        let previous = self.selected_index().map(|index| self.entries[index].target);
        if let Some(history) = &mut self.watch_scan {
            if !history.scanning() {
                history.request_scan();
                self.refresh_watch_entries(previous);
            }
            self.arm_watch_scan(window);
        }
    }

    unsafe fn arm_watch_scan(&mut self, window: HWND) {
        if SetTimer(window, WATCH_SCAN_TIMER, 100, None) == 0 {
            self.nvda.speak_non_interrupting("Nie udało się rozpocząć odświeżania listy. Spróbuj ponownie.");
        } else {
            self.poll_watch_scan(window);
        }
    }

    unsafe fn poll_watch_scan(&mut self, window: HWND) {
        let Some(history) = &mut self.watch_scan else { return; };
        let notice = history.poll();
        if !history.scanning() {
            KillTimer(window, WATCH_SCAN_TIMER);
        }
        let Some(notice) = notice else { return; };
        let previous = self.selected_index().map(|index| self.entries[index].target);
        let path = self.selected_file().map(|(_, path)| path.to_path_buf());
        let preferred = self.watch_scan.as_mut().and_then(|history| history.restored_focus(path.as_deref()))
            .or(previous.filter(|target| target.file_index().is_none() && *target != Target::WatchedStatus));
        self.refresh_watch_entries(preferred);
        if GetFocus() == self.list && self.selected_file().map(|(_, path)| path) != path.as_deref() {
            self.schedule_details(window);
        }
        if notice.important || self.announce_history {
            self.nvda.speak_non_interrupting(&notice.text);
        }
    }

    unsafe fn refresh_watch_entries(&mut self, preferred: Option<Target>) {
        let Some(history) = &self.watch_scan else { return; };
        let Some(files) = &mut self.files else { return; };
        let paths = history.paths();
        let entries = history.entries(files.options.announce_collection_folder);
        if files.paths.as_ref() == paths.as_slice()
            && self.entries.len() == entries.len()
            && self.entries.iter().zip(&entries).all(|(old, new)| old.target == new.target && old.label == new.label)
        {
            return;
        }
        files.paths = Cow::Owned(paths);
        if let Some(watched) = &mut self.watched {
            watched.view.marked.retain(|path| files.paths.contains(path));
        }
        self.entries = Cow::Owned(entries);
        self.refresh_entries(preferred.and_then(|target| self.entries.iter().position(|entry| entry.target == target)));
    }

    unsafe fn selected_file(&self) -> Option<(usize, &Path)> {
        let index = self.entries.get(self.selected_index()?)?.target.file_index()?;
        Some((index, self.file_path(index)?))
    }

    fn file_path(&self, index: usize) -> Option<&Path> {
        if let Some(list) = &self.index {
            list.snapshot.path(index)
        } else {
            self.files.as_ref()?.paths.get(index).map(PathBuf::as_path)
        }
    }

    fn result_file_path(&self, index: usize) -> Option<&Path> {
        if let Some(list) = &self.index {
            list.snapshot.path(index)
        } else {
            self.files.as_ref()?.file(index)
        }
    }

    fn result_view(&self) -> Option<&ResultView> {
        self.index.as_ref().map(|list| &list.snapshot.view)
            .or_else(|| self.watched.as_ref().map(|list| &*list.view))
    }

    fn result_filters(&self) -> Option<&Slots> {
        self.index.as_ref().map(|list| list.filters)
            .or_else(|| self.watched.as_ref().map(|list| list.filters))
    }

    unsafe fn result_position(&self) -> ResultPosition {
        ResultPosition {
            focused: self.selected_file().map(|(index, _)| index),
            visible: self.visible.iter().filter_map(|&row| self.entries[row].target.file_index()).collect(),
            undo_unavailable: self.files.as_ref().and_then(|files| files.undo_unavailable),
        }
    }

    unsafe fn schedule_details(&mut self, hwnd: HWND) {
        self.details = None;
        KillTimer(hwnd, FILE_DETAILS_TIMER);
        if self.files.as_ref().is_some_and(|files| files.options.announce_collection_details)
            && self.selected_file().is_some()
        {
            SetTimer(hwnd, FILE_DETAILS_TIMER, 150, None);
        }
    }

    unsafe fn start_details(&mut self, hwnd: HWND, manual: bool) {
        KillTimer(hwnd, FILE_DETAILS_TIMER);
        self.details = None;
        let Some((_, path)) = self.selected_file().filter(|_| GetFocus() == self.list) else { return; };
        let path = path.to_path_buf();
        let worker_path = path.clone();
        let cancelled = Arc::new(AtomicBool::new(false));
        let worker_cancel = Arc::clone(&cancelled);
        let (sender, result) = mpsc::channel();
        let handle = hwnd as usize;
        let options = self.files.as_ref().map(|files| files.options).unwrap_or_default();
        if std::thread::Builder::new().spawn(move || {
            let details = super::file_details::inspect_list_path(worker_path, Arc::clone(&worker_cancel), manual, options);
            if !worker_cancel.load(Ordering::Acquire) && sender.send(details).is_ok() {
                unsafe { PostMessageW(handle as HWND, FILE_DETAILS_READY, 0, 0) };
            }
        }).is_ok() {
            self.details = Some(PendingDetails { path, manual, cancelled, result });
        }
    }

    unsafe fn finish_details(&mut self) {
        let Some(pending) = &self.details else { return; };
        let Ok(details) = pending.result.try_recv() else { return; };
        if GetFocus() == self.list && self.selected_file().is_some_and(|(_, path)| path == pending.path) {
            if let Some(details) = details {
                self.nvda.speak_non_interrupting(&details);
            } else if pending.manual {
                self.nvda.speak_non_interrupting("Parametry pliku są niedostępne.");
            }
        }
        self.details = None;
    }

    unsafe fn handle_file_key(&mut self, hwnd: HWND, message: &MSG, focus: HWND) -> bool {
        let Some(files) = &self.files else { return false; };
        let key = message.wParam as u16;
        let mods = panel_key_modifiers();
        let command = files.bindings.action_for_key(key, mods);
        if self.result_help
            && let Some(description) = self.result_key_description(key, mods, command, focus)
        {
            if message.lParam & (1 << 30) == 0 {
                let label = super::shortcut_bindings::KeyChord::new(key, mods).label().unwrap_or_default();
                self.nvda.speak(format!("{label}, {description}").trim_start_matches(", "));
            }
            return true;
        }
        if focus == self.list && command == Some(PanelAction::FileDetails) {
            self.start_details(hwnd, true);
            return true;
        }
        let about_help = self.result_help && (key == VK_ESCAPE
            || matches!(command, Some(PanelAction::ToggleKeyboardHelp | PanelAction::CommandPalette | PanelAction::ContextMenu)));
        if focus != self.list && focus != self.query && !about_help { return false; }
        if (focus == self.list || about_help
            || matches!(command, Some(PanelAction::ConvertDocument | PanelAction::DeferredFiles)))
            && self.handle_result_command(hwnd, message, command) {
            return true;
        }
        if self.handle_result_filter(hwnd, command) {
            return true;
        }
        match command {
            Some(PanelAction::ReadContainingFolder) => {
                if let Some(folder) = self.selected_file().and_then(|(_, path)| path.parent()) {
                    self.nvda.speak(&folder.display().to_string());
                }
            }
            _ => return false,
        }
        true
    }

    // What a key would do, so that the keyboard help never does it. None leaves the key to
    // the list: moving, typing the phrase, leaving the help and commands that describe themselves.
    unsafe fn result_key_description(&self, key: u16, modifiers: Modifiers, command: Option<PanelAction>, focus: HWND) -> Option<String> {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
            MAPVK_VK_TO_CHAR, MapVirtualKeyW, VK_BACK, VK_BROWSER_BACK, VK_CAPITAL, VK_CONTROL, VK_END, VK_F4, VK_HOME,
            VK_INSERT, VK_LAUNCH_APP2, VK_LWIN, VK_MENU, VK_NEXT, VK_NUMLOCK, VK_PACKET, VK_PRIOR, VK_RWIN, VK_SCROLL,
            VK_SHIFT, VK_SPACE,
        };
        let plain = matches!(modifiers, Modifiers::NONE | Modifiers::SHIFT);
        let editing = focus == self.query;
        if matches!(key, VK_CONTROL | VK_MENU | VK_SHIFT | VK_CAPITAL | VK_INSERT | VK_ESCAPE | VK_NUMLOCK | VK_SCROLL
                | VK_LWIN | VK_RWIN | VK_PACKET | VK_BROWSER_BACK..=VK_LAUNCH_APP2)
            || matches!(command, Some(PanelAction::ToggleKeyboardHelp | PanelAction::ShortcutList | PanelAction::CommandPalette | PanelAction::ContextMenu))
            || plain && key == VK_TAB
            || modifiers == Modifiers::NONE && matches!(key, VK_UP | VK_DOWN | VK_HOME | VK_END | VK_PRIOR | VK_NEXT)
            || editing && plain && (matches!(key, VK_BACK | VK_DELETE | VK_LEFT | VK_RIGHT | VK_SPACE | VK_HOME | VK_END)
                || key != VK_RETURN && char::from_u32(MapVirtualKeyW(u32::from(key), MAPVK_VK_TO_CHAR)).is_some_and(|ch| ch > ' '))
            || editing && modifiers.control && modifiers.alt // letters typed with AltGr
        {
            return None;
        }
        if modifiers == Modifiers::ALT && let Some(letter) = u8::try_from(key).ok().filter(u8::is_ascii_alphanumeric) {
            let button = [self.accept, self.manage, self.close].into_iter().filter(|button| !button.is_null())
                .map(|button| read_window_text(button))
                .find(|name| name.to_uppercase().contains(&format!("&{}", char::from(letter))));
            if let Some(name) = button {
                return Some(format!("Naciśnij przycisk {}", name.replace('&', "")));
            }
        }
        let on_file = self.selected_file().is_some();
        let text = match (command, key, modifiers) {
            (Some(PanelAction::FileDetails), ..) if focus == self.list => "Odczytaj szczegóły pliku",
            (Some(PanelAction::ReadContainingFolder), ..) => "Odczytaj ścieżkę folderu",
            (Some(PanelAction::QuickFilters), ..) => "Otwórz szybkie filtry",
            (Some(PanelAction::ClearPanelFilter), ..) => "Wyczyść szybki filtr",
            (Some(PanelAction::QuickFilterSlot(digit)), ..) => {
                let name = self.result_filters().and_then(|slots| slots.label(digit));
                return Some(name.map_or("Do tej cyfry brak przypisanego filtru".into(), |name| format!("Pokaż tylko pliki z filtru {name}")));
            }
            (_, VK_RETURN, Modifiers::CONTROL) => "Przejdź do folderu pliku",
            (_, VK_RETURN | VK_SPACE, Modifiers::NONE) if focus != self.list && !editing => "Naciśnij wskazany przycisk",
            (_, VK_RETURN, _) if on_file => "Otwórz wskazany plik",
            (_, VK_RETURN, _) => "Wybierz wskazaną pozycję",
            (_, VK_DELETE, Modifiers::NONE) if focus == self.list && self.mode == Mode::ChangedFiles => {
                "Ukryj wpis do następnej zmiany. Plik zostaje na dysku"
            }
            (_, VK_DELETE, Modifiers::NONE) if focus == self.list && !matches!(self.mode, Mode::IndexedRecent | Mode::DeferredFiles) => {
                "Usuń wpis z listy. Plik zostaje na dysku"
            }
            (_, VK_F5, Modifiers::NONE) if self.mode == Mode::IndexedRecent => "Odśwież indeks w tle",
            (_, VK_F5, Modifiers::NONE) if self.mode == Mode::ChangedFiles => "Sprawdź obserwowane foldery w tle",
            (_, VK_F4, Modifiers::ALT) => "Zamknij listę",
            _ if key == u16::from(b'S') && modifiers == Modifiers::ALT => "Przejdź do pola szukania",
            // Letters move to a name.
            _ if focus == self.list && plain && command.is_none()
                && u8::try_from(key).is_ok_and(|key| key.is_ascii_alphanumeric()) => return None,
            _ if focus == self.list && ResultCommand::ALL.into_iter()
                .any(|known| known.applies_in(self.mode) && Some(known.action()) == command) => return None,
            _ if matches!(command, Some(PanelAction::ConvertDocument | PanelAction::DeferredFiles)) => return None,
            _ => "Skrót bez polecenia na tej liście",
        };
        Some(text.to_owned())
    }

    unsafe fn handle_result_command(&mut self, hwnd: HWND, message: &MSG, action: Option<PanelAction>) -> bool {
        let Some(view) = self.result_view() else { return false; };
        if action == Some(PanelAction::ToggleKeyboardHelp)
            || (self.result_help && message.wParam as u16 == VK_ESCAPE)
        {
            if message.lParam & (1 << 30) == 0 {
                self.result_help = !self.result_help;
                self.nvda.speak(if self.result_help { "Pomoc klawiaturowa włączona" } else { "Pomoc klawiaturowa wyłączona" });
            }
            return true;
        }
        if matches!(action, Some(PanelAction::CommandPalette | PanelAction::ContextMenu)) {
            if message.lParam & (1 << 30) == 0 {
                if self.result_help {
                    self.nvda.speak("Otwórz operacje na wynikach");
                } else {
                    self.result = Some(Target::FileResultCommands);
                    self.done = true;
                }
            }
            return true;
        }
        let Some(command) = ResultCommand::ALL.into_iter()
            .find(|command| command.applies_in(self.mode) && Some(command.action()) == action)
        else { return false; };
        if let ResultCommand::JumpMarked(forward) = command && !self.result_help {
            let row = SendMessageW(self.list, LB_GETCURSEL, 0, 0) as usize;
            let next = super::range_selection::nearest_marked(row, self.visible.len(), forward, |i| {
                self.entries[self.visible[i]].target.file_index()
                    .and_then(|index| self.result_file_path(index))
                    .is_some_and(|path| view.marked.contains(path))
            });
            if let Some(next) = next {
                self.range_selection = None;
                SendMessageW(self.list, LB_SETCURSEL, next, 0);
                self.update_secondary_button();
                self.schedule_details(hwnd);
            } else {
                self.nvda.speak_non_interrupting(if forward {
                    "Dalej nie ma zaznaczonych pozycji."
                } else {
                    "Wcześniej nie ma zaznaczonych pozycji."
                });
            }
            return true;
        }
        if let ResultCommand::ExtendSelection(forward) | ResultCommand::ExtendToEdge(forward) = command && !self.result_help {
            self.extend_result_selection(hwnd, forward, matches!(command, ResultCommand::ExtendToEdge(_)));
            return true;
        }
        if message.lParam & (1 << 30) != 0 {
            return true;
        }
        let position = self.result_position();
        let clipboard_ready = command == ResultCommand::PasteToFolder && super::clipboard_files::has_file_paths();
        let files = position.files(self.mode, |index| self.result_file_path(index));
        let unavailable = command.unavailable(&files, &view.marked, clipboard_ready);
        if self.result_help {
            let keys = self.files.as_ref().map_or_else(String::new, |files| files.bindings.labels(command.action()));
            let label = format!("{keys}, {}", command.description());
            self.nvda.speak(&unavailable.map_or(label.clone(), |reason| format!("{label}. {reason}.")));
        } else if let Some(reason) = unavailable {
            self.nvda.speak_non_interrupting(reason);
        } else if command.is_mark_command() {
            self.range_selection = None;
            let mut status = if let Some(index) = &mut self.index {
                index.snapshot.change_marks(command, &position)
            } else if let (Some(watched), Some(files)) = (&mut self.watched, &self.files) {
                position.files(self.mode, |index| files.file(index)).change_marks(command, &mut watched.view.marked)
            } else {
                return false;
            };
            let top = SendMessageW(self.list, LB_GETTOPINDEX, 0, 0);
            if command == ResultCommand::ToggleMark && let Some(selected) = self.selected_index() {
                let entry = &self.entries[selected];
                if let Some(name) = entry.search_name.as_deref()
                    && let Some(path) = entry.target.file_index().and_then(|i| self.result_file_path(i))
                    && let Some(view) = self.result_view()
                {
                    let options = self.files.as_ref().map(|files| files.options).unwrap_or_default();
                    status = options.item_mark_message(name, view.marked.contains(path));
                }
                let row = SendMessageW(self.list, LB_GETCURSEL, 0, 0) as usize;
                self.replace_result_row(row);
                SendMessageW(self.list, LB_SETCURSEL, row, 0);
            } else {
                self.refresh();
            }
            SendMessageW(self.list, LB_SETTOPINDEX, top as usize, 0);
            if let Some(files) = &self.files {
                speak_mark_change(self.nvda, files.options, &status);
            }
        } else {
            self.result = Some(Target::FileResultCommand(command));
            self.done = true;
        }
        true
    }

    unsafe fn replace_result_row(&self, row: usize) {
        let label = wide(&self.label(self.visible[row]));
        SendMessageW(self.list, LB_DELETESTRING, row, 0);
        SendMessageW(self.list, LB_INSERTSTRING, row, label.as_ptr() as LPARAM);
    }

    unsafe fn extend_result_selection(&mut self, hwnd: HWND, forward: bool, edge: bool) {
        use super::range_selection::{adjacent_row, extend_to};

        let row = SendMessageW(self.list, LB_GETCURSEL, 0, 0) as usize;
        let index_at = |row: usize| self.visible.get(row)
            .and_then(|&entry| self.entries[entry].target.file_index());
        if index_at(row).and_then(|index| self.result_file_path(index)).is_none() {
            return;
        }
        let mut candidates = std::iter::successors(adjacent_row(row, self.visible.len(), forward), |&row| {
            adjacent_row(row, self.visible.len(), forward)
        }).filter(|&row| index_at(row).and_then(|index| self.result_file_path(index)).is_some());
        let next = if edge { candidates.last() } else { candidates.next() };
        let Some(next) = next else { return; };

        let changed = if let Some(index) = &mut self.index {
            index.snapshot.extend_selection(&mut self.range_selection, row, next, index_at)
        } else if let (Some(watched), Some(files)) = (&mut self.watched, &self.files) {
            extend_to(&mut self.range_selection, &mut watched.view.marked, row, next, |row| {
                index_at(row).and_then(|index| files.file(index))
            })
        } else {
            return;
        };
        let top = SendMessageW(self.list, LB_GETTOPINDEX, 0, 0);
        if changed.len() > 32 {
            use windows_sys::Win32::UI::WindowsAndMessaging::WM_SETREDRAW;
            SendMessageW(self.list, WM_SETREDRAW, 0, 0);
            SendMessageW(self.list, LB_RESETCONTENT, 0, 0);
            for &index in &self.visible {
                let label = wide(&self.label(index));
                SendMessageW(self.list, LB_ADDSTRING, 0, label.as_ptr() as LPARAM);
            }
            SendMessageW(self.list, WM_SETREDRAW, 1, 0);
            windows_sys::Win32::Graphics::Gdi::InvalidateRect(self.list, std::ptr::null(), 1);
        } else {
            for row in changed {
                self.replace_result_row(row);
            }
        }
        SendMessageW(self.list, LB_SETTOPINDEX, top as usize, 0);
        SendMessageW(self.list, LB_SETCURSEL, next, 0);
        self.update_secondary_button();
        self.schedule_details(hwnd);
    }

    unsafe fn handle_result_filter(&mut self, hwnd: HWND, command: Option<PanelAction>) -> bool {
        let Some(slots) = self.result_filters() else { return false; };
        let picked = self.selected_file();
        let filter = match command {
            Some(PanelAction::QuickFilters) => {
                self.result = Some(Target::FileResultFilters(picked.map(|(index, _)| index)));
                self.done = true;
                return true;
            }
            Some(PanelAction::QuickFilterSlot(digit)) => slots
                .active_filter(digit, picked.map(|(_, path)| path)).map(FilterSelection::Apply),
            Some(PanelAction::ClearPanelFilter) => Ok(FilterSelection::Clear),
            _ => return false,
        };
        match filter {
            Ok(filter) => {
                let selected = self.selected_index().map(|row| self.entries[row].target);
                let message = if let Some(index) = &mut self.index {
                    let message = index.snapshot.view.apply_filter(filter).to_owned();
                    let folder = self.files.as_ref().is_some_and(|files| files.options.announce_collection_folder);
                    self.entries = Cow::Owned(index.snapshot.entries(index.request.is_some(), folder));
                    message
                } else if let Some(watched) = &mut self.watched {
                    watched.view.apply_filter(filter).to_owned()
                } else {
                    return false;
                };
                let preserve = selected.and_then(|selected| self.entries.iter().position(|entry| entry.target == selected));
                self.refresh_entries(preserve);
                self.schedule_details(hwnd);
                self.nvda.speak_non_interrupting(&message);
            }
            Err(error) => self.nvda.speak_non_interrupting(&error),
        }
        true
    }

    unsafe fn handle_history_key(&mut self, message: &MSG, focus: HWND) -> bool {
        let key = message.wParam as u16;
        let modifiers = panel_key_modifiers();
        let help = if self.result_view().is_some() {
            self.files.as_ref().is_some_and(|files| files.bindings.action_for_key(key, modifiers) == Some(PanelAction::ShortcutList))
        } else {
            key == VK_F1 && modifiers == Modifiers::NONE
        };
        let action = match (key, modifiers) {
            (VK_RETURN, Modifiers::CONTROL) if focus == self.list || focus == self.query => HistoryAction::ShowFolder,
            (VK_DELETE, Modifiers::NONE) if focus == self.list
                && !matches!(self.mode, Mode::IndexedRecent | Mode::DeferredFiles) => HistoryAction::Remove,
            (VK_F5, Modifiers::NONE) if self.mode == Mode::IndexedRecent => {
                if message.lParam & (1 << 30) == 0 {
                    self.start_index_refresh(GetParent(self.list));
                }
                return true;
            }
            (VK_F5, Modifiers::NONE) if self.mode == Mode::ChangedFiles => {
                if message.lParam & (1 << 30) == 0 {
                    self.request_watch_scan(GetParent(self.list));
                }
                return true;
            }
            _ if help => {
                if message.lParam & (1 << 30) == 0 {
                    let mut help = format!("{} {}", self.mode.history_keys(), name_jump::PICKER_HELP);
                    if let (Some(view), Some(slots), Some(files)) = (self.result_view(), self.result_filters(), &self.files) {
                        let position = self.result_position();
                        let selected = position.files(self.mode, |index| self.result_file_path(index));
                        let clipboard_ready = super::clipboard_files::has_file_paths();
                        if ResultCommand::ToggleMark.unavailable(&selected, &view.marked, clipboard_ready).is_none() {
                            help.push_str(if files.options.mark_after_name {
                                " W zaznaczonym wierszu po nazwie usłyszysz „zaznaczone”."
                            } else {
                                " W zaznaczonym wierszu przed nazwą usłyszysz „zaznaczone”."
                            });
                        }
                        for command in ResultCommand::ALL {
                            let keys = files.bindings.labels(command.action());
                            if !keys.is_empty() && command.unavailable(&selected, &view.marked, clipboard_ready).is_none() {
                                help.push_str(&format!(" {keys}: {}.", command.description()));
                            }
                        }
                        let palette = files.bindings.labels(PanelAction::CommandPalette);
                        if !palette.is_empty() {
                            help.push_str(&format!(" {palette} otwiera operacje na wynikach."));
                        }
                        let filters = files.bindings.labels(PanelAction::QuickFilters);
                        let clear = files.bindings.labels(PanelAction::ClearPanelFilter);
                        if !filters.is_empty() {
                            help.push_str(&format!(" {filters} otwiera szybkie filtry."));
                        }
                        for digit in 1..=9 {
                            let keys = files.bindings.labels(PanelAction::QuickFilterSlot(digit));
                            let path = self.selected_file().map(|(_, path)| path);
                            if !keys.is_empty() && let Ok(filter) = slots.active_filter(digit, path) {
                                help.push_str(&format!(" {keys}: {}.", filter.label));
                            }
                        }
                        if !clear.is_empty() {
                            help.push_str(&format!(" {clear} czyści szybki filtr."));
                        }
                    }
                    if let Some((_, path)) = self.selected_file() && let Some(files) = &self.files {
                        let details=files.bindings.labels(PanelAction::FileDetails);
                        if !details.is_empty() {
                            help.push_str(&format!(" {details} odczytuje szczegóły w kolejności z karty Odczyt."));
                            if super::exe_details::is_executable(path) && files.options.reads(
                                super::detail_order::Scope::File, super::detail_order::Field::Signature) {
                                help.push_str(" Dla lokalnego pliku EXE odczytuje także metadane firmy i podpis.");
                            }
                        }
                        let folder = files.bindings.labels(PanelAction::ReadContainingFolder);
                        if !folder.is_empty() {
                            help.push_str(&format!(" {folder} odczytuje ścieżkę folderu."));
                        }
                    }
                    self.nvda.speak(&help);
                }
                return true;
            }
            _ => return false,
        };
        if message.lParam & (1 << 30) == 0 && let Some(row) = self.selected_index() {
            self.result = match self.entries[row].target {
                Target::RecentFile { index, .. } => Some(Target::RecentFile { index, action }),
                Target::DeferredFile { index, .. } if action == HistoryAction::ShowFolder =>
                    Some(Target::DeferredFile { index, action }),
                Target::ChangedFile { index, .. } => Some(Target::ChangedFile { index, action }),
                Target::IndexedFile { index, .. } if action == HistoryAction::ShowFolder =>
                    Some(Target::IndexedFile { index, action }),
                Target::SearchLibraryItem { index, .. } if action == HistoryAction::Remove =>
                    Some(Target::SearchLibraryItem { index, action }),
                _ => None,
            };
            self.done = self.result.is_some();
        }
        true
    }

    unsafe fn handle_favorite_key(&mut self, hwnd: HWND, message: &MSG, focus: HWND) -> bool {
        let Some(list) = &self.favorite_list else { return false };
        let key = message.wParam as u16;
        let modifiers = panel_key_modifiers();
        let action = if modifiers.control && modifiers.alt && !super::left_alt_only() {
            None
        } else {
            list.bindings.action_for_key(key, modifiers)
        };
        if action == Some(PanelAction::ToggleKeyboardHelp) || (self.favorite_help && key == VK_ESCAPE) {
            if message.lParam & (1 << 30) != 0 { return true; }
            self.favorite_help = !self.favorite_help;
            self.nvda.speak(if self.favorite_help { "Pomoc klawiaturowa włączona" } else { "Pomoc klawiaturowa wyłączona" });
            return true;
        }
        if action == Some(PanelAction::ShortcutList) {
            if message.lParam & (1 << 30) != 0 { return true; }
            let mut lines = vec![
                "Enter – przejdź do zaznaczonej pozycji. Escape – wróć do panelu.".to_owned(),
                name_jump::PICKER_HELP.to_owned(),
            ];
            lines.extend(self.mode.selection_help().map(str::to_owned));
            let favorite = self.selected_index().and_then(|row| match self.entries[row].target {
                Target::Favorite { index, .. } => list.favorites.get(index),
                _ => None,
            });
            lines.extend(FavoriteAction::DIRECT.into_iter()
                .filter(|action| favorite.is_some_and(|item| action.is_available(item)))
                .map(|action| action.help_label(list.bindings)));
            if favorite.is_some() {
                lines.push("Alt+D – zarządzaj wskazanym wpisem. Wybierz Skrót, aby zmienić przypisanie.".into());
            }
            lines.push("Usunięcie jest ogłaszane i zostawia fokus na liście. Skrót pojawia się po nazwie ulubionego. Skrót przypisania zapisuje wskazaną pozycję i zostawia fokus na liście. Enter albo skrót przejścia otwiera folder. Listę wszystkich przypisań otworzysz przez Zarządzaj, następnie Skrót.".into());
            show_info_prompt(hwnd, "Skróty listy ulubionych", lines, Some(self.nvda));
            return true;
        }
        if let Some(action @ (PanelAction::FavoriteSlot(_) | PanelAction::AssignFavoriteSlot(_))) = action {
            if message.lParam & (1 << 30) != 0 {
                return true;
            }
            if self.favorite_help {
                let label = list.bindings.labels(action);
                self.nvda.speak(&match action {
                    PanelAction::FavoriteSlot(digit) => format!("{label} – Przejdź do ulubionego pod klawiszem {}", super::favorites::slot_label(digit)),
                    PanelAction::AssignFavoriteSlot(digit) => format!("{label} – Przypisz wskazany wpis do klawisza {} i pozostań na liście", super::favorites::slot_label(digit)),
                    _ => unreachable!(),
                });
                return true;
            }
            match action {
                PanelAction::FavoriteSlot(digit) => {
                    self.result = Some(Target::FavoriteSlot(digit));
                    self.done = true;
                }
                PanelAction::AssignFavoriteSlot(digit) => {
                    self.edit_favorite(hwnd, FavoriteEdit::Assign(digit));
                }
                _ => unreachable!(),
            }
            return true;
        }
        let command = action.and_then(FavoriteAction::from_panel_action);
        if self.favorite_help {
            let label = command.map_or_else(
                || "Użyj polecenia Skróty klawiaturowe, aby sprawdzić skróty listy ulubionych".to_owned(),
                |action| action.help_label(list.bindings),
            );
            self.nvda.speak(&label);
            return true;
        }
        if focus != self.list {
            return false;
        }
        if let Some(command) = command {
            if message.lParam & (1 << 30) != 0 { return true; }
            let Some(row) = self.selected_index() else { return true };
            if let Target::Favorite { index, .. } = self.entries[row].target {
                if list.favorites.get(index).is_some_and(|favorite| command.is_available(favorite)) {
                    if command == FavoriteAction::Remove {
                        self.edit_favorite(hwnd, FavoriteEdit::Remove);
                    } else {
                        self.choose(Some(command));
                    }
                } else {
                    self.nvda.speak("Kopiowanie ścieżki działa dla ulubionych dostępnych dla Windows");
                }
            }
            return true;
        }
        false
    }

    unsafe fn edit_favorite(&mut self, hwnd: HWND, operation: FavoriteEdit) {
        let row = SendMessageW(self.list, LB_GETCURSEL, 0, 0) as usize;
        let Some(&entry) = self.visible.get(row) else {
            if matches!(operation, FavoriteEdit::Assign(_)) {
                self.nvda.speak("Wybierz wpis do przypisania");
            }
            return;
        };
        let target = self.entries[entry].target;
        let Target::Favorite { index, .. } = target else { return; };
        let preferred = if operation == FavoriteEdit::Remove {
            self.visible.get(row + 1).or_else(|| row.checked_sub(1).and_then(|previous| self.visible.get(previous)))
                .map(|&entry| self.entries[entry].target)
        } else {
            Some(target)
        };
        let Some(result) = self.favorite_list.as_mut().and_then(|list| (list.edit)(hwnd, index, operation)) else {
            return;
        };
        if let Some(entries) = result.entries {
            let previous = entries.iter().position(|entry| Some(entry.target) == preferred);
            self.entries = Cow::Owned(entries);
            self.refresh_entries(previous);
        }
        self.nvda.speak_non_interrupting(&result.announcement);
    }

    unsafe fn choose(&mut self, favorite_action: Option<FavoriteAction>) {
        if self.mode != Mode::Help
            && let Some(index) = self.selected_index()
        {
            self.choose_entry(index, favorite_action);
        }
    }

    unsafe fn choose_entry(&mut self, index: usize, favorite_action: Option<FavoriteAction>) {
        let target = self.entries[index].target;
        if target == Target::RefreshIndexedFiles {
            self.start_index_refresh(GetParent(self.list));
            return;
        }
        if target == Target::CheckWatchedFolders {
            self.request_watch_scan(GetParent(self.list));
            return;
        }
        if matches!(target, Target::IndexedStatus | Target::WatchedStatus) {
            self.nvda.speak(&self.entries[index].label);
            return;
        }
        if favorite_action.is_some() && let Some(list) = self.favorite_list.as_mut() {
            list.position.query = read_window_text(self.query);
            list.position.row = Some(SendMessageW(self.list, LB_GETCURSEL, 0, 0) as usize);
        }
        self.result = Some(match target {
            Target::Favorite { index, kind, .. } => Target::Favorite {
                index,
                kind,
                action: favorite_action.zip(self.mode.favorite_view()).map(|(action, view)| (view, action)),
            },
            target => target,
        });
        self.done = true;
    }
}

struct PaletteSearch {
    caption: String,
    description: String,
}

fn fold_search_text(text: &str) -> String {
    text.chars()
        .flat_map(char::to_lowercase)
        .map(|ch| match ch {
            'ą' => 'a',
            'ć' => 'c',
            'ę' => 'e',
            'ł' => 'l',
            'ń' => 'n',
            'ó' => 'o',
            'ś' => 's',
            'ź' | 'ż' => 'z',
            other => other,
        })
        .collect()
}

fn matching_palette_entries(search: &[PaletteSearch], query: &str) -> Vec<usize> {
    let folded = fold_search_text(query);
    let mut captions = Vec::new();
    let mut descriptions = Vec::new();
    for (index, item) in search.iter().enumerate() {
        let mut words = folded.split_whitespace();
        if words.clone().all(|word| item.caption.contains(word)) {
            captions.push(index);
        } else if words.all(|word| item.caption.contains(word) || item.description.contains(word))
        {
            descriptions.push(index);
        }
    }
    captions.extend(descriptions);
    captions
}

fn favorite_view_index(view: FavoriteView) -> usize {
    FavoriteView::OPTIONS
        .iter()
        .position(|&option| option == view)
        .unwrap()
}

fn list_key_uses_selection(key: u16, modifiers: Modifiers) -> bool {
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
        VK_BACK, VK_END, VK_F24, VK_HOME, VK_NEXT, VK_PRIOR, VK_SPACE,
    };
    key != VK_ESCAPE
        && (matches!(key, VK_UP | VK_DOWN | VK_LEFT | VK_RIGHT | VK_HOME | VK_END
            | VK_PRIOR | VK_NEXT | VK_RETURN | VK_DELETE | VK_SPACE | VK_TAB | VK_BACK)
            || (VK_F1..=VK_F24).contains(&key)
            || (modifiers.control && !modifiers.alt)
            || (modifiers.alt && super::left_alt_only()))
}

fn jump_entry_names<'a>(entry: &'a Entry, favorites: &'a [String]) -> (&'a str, &'a str) {
    if let Target::Drive(letter) = &entry.target
        && let Ok(letter) = std::str::from_utf8(std::slice::from_ref(letter))
    {
        return (letter, letter);
    }
    let file = matches!(entry.target, Target::Favorite { kind: FavoriteKind::File, .. })
        || entry.target.file_index().is_some()
        || matches!(entry.target, Target::WebDavCopy { .. });
    let name = match entry.target {
        Target::Favorite { index, .. } => favorites.get(index).map(String::as_str)
            .or(entry.search_name.as_deref()).unwrap_or(&entry.label),
        _ if file => entry.search_name.as_deref().unwrap_or(&entry.label),
        _ => &entry.label,
    };
    name_jump::name_and_initial_words(name, file)
}

fn matching_entries(entries: &[Entry], query: &str, mode: Mode) -> Vec<usize> {
    let view = mode.favorite_view();
    let transfer = matches!(mode, Mode::TransferDestinations { .. });
    let normalize = if transfer {
        fold_search_text
    } else {
        str::to_lowercase
    };
    let query = normalize(query);
    entries
        .iter()
        .enumerate()
        .filter_map(|(index, entry)| {
            if let (Some(view), Target::Favorite { kind, .. }) = (view, entry.target)
                && !view.includes(kind)
            {
                return None;
            }
            let label = normalize(&entry.label);
            let address = if transfer { entry.search_name.as_deref().map(normalize) } else { None };
            query
                .split_whitespace()
                .all(|word| label.contains(word) || address.as_ref().is_some_and(|address| address.contains(word)))
                .then_some(index)
        })
        .collect()
}

fn matching_pattern_entries(entries: &[Entry], pattern: &Pattern, mode: Mode) -> Vec<usize> {
    let view = mode.favorite_view();
    let name_mask = mode.pattern_scope() == Scope::FileFilter && matches!(pattern, Pattern::Mask(_));
    entries.iter().enumerate().filter_map(|(index, entry)| {
        if let (Some(view), Target::Favorite { kind, .. }) = (view, entry.target)
            && !view.includes(kind)
        {
            return None;
        }
        let matches = if name_mask {
            pattern.matches(entry.search_name.as_deref().unwrap_or(&entry.label))
        } else {
            entry.search_name.as_deref().is_some_and(|name| pattern.matches(name))
                || pattern.matches(&entry.label)
        };
        matches.then_some(index)
    }).collect()
}

fn destination_hint(mode: Mode) -> &'static str {
    match mode {
        Mode::TransferDestinations { frequent: true, .. } =>
            "Wybierz folder docelowy. Escape wraca do listy celów bez zmiany schowka.",
        _ => "Wybierz folder docelowy. Escape wraca do panelu bez zmiany schowka.",
    }
}

fn destination_clipboard_key(mode: Mode, editing: bool, key: WPARAM, modifiers: Modifiers) -> bool {
    matches!(mode, Mode::TransferDestinations { .. })
        && !editing
        && matches!(modifiers, Modifiers::CONTROL | Modifiers::CONTROL_SHIFT)
        && [b'C', b'X', b'V'].map(WPARAM::from).contains(&key)
}

unsafe extern "system" fn window_proc(
    hwnd: HWND,
    message: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match message {
        WM_NCCREATE => {
            let data = &*(lparam as *const CREATESTRUCTW);
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, data.lpCreateParams as isize);
            return DefWindowProcW(hwnd, message, wparam, lparam);
        }
        WM_NCDESTROY => {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
        }
        _ => {}
    }
    let state = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as *mut Picker<'_>;
    if let Some(state) = state.as_mut() {
        match message {
            WM_ACTIVATE if matches!(state.mode, Mode::TransferDestinations { .. }) => {
                if loword(wparam as u32) == 0 {
                    let focus = GetFocus();
                    if IsChild(hwnd, focus) != 0 {
                        state.return_focus = focus;
                    }
                }
                return DefWindowProcW(hwnd, message, wparam, lparam);
            }
            WM_SETFOCUS if matches!(state.mode, Mode::TransferDestinations { .. }) && !state.done => {
                let previous = state.return_focus;
                let focus = if !previous.is_null() && IsChild(hwnd, previous) != 0
                    && windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled(previous) != 0
                {
                    previous
                } else if state.visible.is_empty() {
                    state.query
                } else {
                    state.list
                };
                if !focus.is_null() {
                    SetFocus(focus);
                }
                return 0;
            }
            WM_CONTEXTMENU if state.result_view().is_some() && wparam as HWND == state.list && lparam as u32 == u32::MAX => {
                if state.result_help {
                    state.nvda.speak("Otwórz operacje na wynikach");
                } else {
                    state.result = Some(Target::FileResultCommands);
                    state.done = true;
                }
                return 0;
            }
            WM_CREATE => {
                let font = GetStockObject(DEFAULT_GUI_FONT) as WPARAM;
                let control = |class: &str, title: &str, id: u16, style: u32, rect: [i32; 4]| {
                    let [x, y, width, height] = rect;
                    let control = CreateWindowExW(
                        0,
                        wide(class).as_ptr(),
                        wide(title).as_ptr(),
                        WS_CHILD | WS_VISIBLE | style,
                        x,
                        y,
                        width,
                        height,
                        hwnd,
                        usize::from(id) as HMENU,
                        GetModuleHandleW(null()),
                        null_mut(),
                    );
                    if !control.is_null() {
                        SendMessageW(control, WM_SETFONT, font, 1);
                    }
                    control
                };
                let favorite_view = state.mode.favorite_view();
                let top = if let Some(view) = favorite_view {
                    control("STATIC", "Pokaż ulubione", 0, 0, [12, 12, 150, 20]);
                    for (index, option) in FavoriteView::OPTIONS.iter().enumerate() {
                        let group = if index == 0 { WS_GROUP } else { 0 };
                        state.favorite_views[index] = control(
                            "BUTTON",
                            option.button_label(),
                            FAVORITE_VIEW_ID + index as u16,
                            WS_TABSTOP | group | BS_AUTORADIOBUTTON as u32,
                            [12 + 120 * index as i32, 32, 112, 23],
                        );
                    }
                    if state.favorite_views.iter().any(|control| control.is_null()) {
                        return -1;
                    }
                    state.check_favorite_view(view);
                    53
                } else {
                    0
                };
                let search_label = if state.mode.has_access_keys() {
                    format!("&{}", state.mode.input_label())
                } else {
                    state.mode.input_label().to_owned()
                };
                control(
                    "STATIC",
                    &search_label,
                    0,
                    WS_GROUP,
                    [12, 12 + top, 600, 20],
                );
                state.query = control(
                    "EDIT",
                    "",
                    QUERY_ID,
                    WS_TABSTOP | WS_BORDER | ES_AUTOHSCROLL as u32,
                    [12, 34 + top, 600, 25],
                );
                let results_label = if favorite_view.is_some() || matches!(state.mode, Mode::TransferDestinations { .. }) {
                    String::new()
                } else if state.mode.file_history() && state.announce_history {
                    format!("Wyniki. {}", state.mode.history_keys())
                } else if state.mode.numbered() && !state.entries.is_empty() {
                    format!(
                        "Wyniki. {}",
                        numbered_choices::instruction(state.entries.len(), state.require_enter)
                    )
                } else {
                    "Wyniki".to_owned()
                };
                control("STATIC", &results_label, 0, 0, [12, 68 + top, 600, 20]);
                state.list = control(
                    "LISTBOX",
                    "",
                    RESULT_ID,
                    WS_TABSTOP | WS_BORDER | WS_VSCROLL | LBS_NOTIFY as u32,
                    [12, 90 + top, 600, 250 - top],
                );
                if state.mode != Mode::Help {
                    state.accept = control(
                        "BUTTON",
                        state.mode.accept_label(),
                        ACCEPT_ID,
                        WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
                        [346, 353, 151, 28],
                    );
                }
                if let Some((label, width)) = state.mode.secondary_button() {
                    state.manage = control(
                        "BUTTON",
                        label,
                        MANAGE_ID,
                        WS_TABSTOP | BS_PUSHBUTTON as u32,
                        [331 - width, 353, width, 28],
                    );
                }
                state.close = control(
                    "BUTTON",
                    state.mode.close_label(),
                    CLOSE_ID,
                    WS_TABSTOP | BS_PUSHBUTTON as u32,
                    [512, 353, 100, 28],
                );
                if state.query.is_null()
                    || state.list.is_null()
                    || state.close.is_null()
                    || (state.mode != Mode::Help && state.accept.is_null())
                    || (state.mode.secondary_button().is_some() && state.manage.is_null())
                {
                    return -1;
                }
                state.refresh();
                return 0;
            }
            WM_CLOSE => {
                state.done = true;
                return 0;
            }
            indexed_recent::RESULTS_READY => {
                state.finish_index_refresh(wparam);
                if GetFocus() == state.list {
                    state.schedule_details(hwnd);
                }
                return 0;
            }
            WM_TIMER if wparam == FILE_DETAILS_TIMER => {
                state.start_details(hwnd, false);
                return 0;
            }
            WM_TIMER if wparam == NAME_JUMP_TIMER => {
                state.finish_name_jump(hwnd);
                return 0;
            }
            WM_TIMER if wparam == WATCH_SCAN_TIMER => {
                state.poll_watch_scan(hwnd);
                return 0;
            }
            FILE_DETAILS_READY => {
                state.finish_details();
                return 0;
            }
            WM_COMMAND => {
                match (loword(wparam as u32), hiword(wparam as u32)) {
                    (id @ FAVORITE_VIEW_ID..=LAST_FAVORITE_VIEW_ID, code)
                        if code == BN_CLICKED as u16 && state.mode.favorite_view().is_some() =>
                    {
                        let index = usize::from(id - FAVORITE_VIEW_ID);
                        SetFocus(state.favorite_views[index]);
                        state.select_favorite_view(FavoriteView::OPTIONS[index]);
                    }
                    (QUERY_ID, code) if code == EN_CHANGE as u16 && !state.list.is_null() => {
                        state.refresh()
                    }
                    (RESULT_ID, code) if code == LBN_DBLCLK as u16 => state.choose(None),
                    (RESULT_ID, code) if code == LBN_KILLFOCUS as u16 => {
                        state.name_jump.reset();
                        KillTimer(hwnd, NAME_JUMP_TIMER);
                        KillTimer(hwnd, FILE_DETAILS_TIMER);
                    }
                    (RESULT_ID, code) if code == LBN_SELCHANGE as u16 || code == LBN_SETFOCUS as u16 => {
                        state.name_jump.reset();
                        KillTimer(hwnd, NAME_JUMP_TIMER);
                        state.range_selection = None;
                        state.update_secondary_button();
                        state.schedule_details(hwnd);
                    }
                    (ACCEPT_ID, _) => state.choose(None),
                    (MANAGE_ID, _) => state.choose_secondary(),
                    (CLOSE_ID, _) => state.done = true,
                    _ => return DefWindowProcW(hwnd, message, wparam, lparam),
                }
                return 0;
            }
            _ => {}
        }
    }
    DefWindowProcW(hwnd, message, wparam, lparam)
}

#[cfg(test)]
mod tests {
    use super::*;


    #[test]
    fn favorite_assignment_and_removal_keep_the_native_list_open_and_select_a_surviving_entry() {
        let original = ["Nowe", "Robocze"].into_iter().enumerate().map(|(index, name)| Entry {
            target: Target::Favorite { index, kind: FavoriteKind::Folder, action: None },
            label: name.to_owned(),
            search_name: Some(name.to_owned()),
        }).collect::<Vec<_>>();
        let mut updated = original.clone();
        updated[1].label.push_str(", 2");
        updated.swap(0, 1);
        let mut edit = |_, index, operation| {
            assert_eq!(index, 1);
            if operation == FavoriteEdit::Remove {
                Some(FavoriteUpdate { entries: Some(vec![original[0].clone()]), announcement: "Usunięto z ulubionych. Robocze".into() })
            } else {
                assert!(operation == FavoriteEdit::Assign(2));
                Some(FavoriteUpdate { entries: Some(updated.clone()), announcement: "Przypisano klawisz 2. Robocze".into() })
            }
        };
        let mut position = FavoritePosition::default();
        let bindings = Bindings::default();
        let nvda = NvdaController::silent();
        unsafe {
            let list = CreateWindowExW(0, wide("LISTBOX").as_ptr(), null(), 0, 0, 0, 320, 100,
                null_mut(), null_mut(), GetModuleHandleW(null()), null());
            assert!(!list.is_null());
            let mut picker = Picker {
                mode: Mode::Favorites(FavoriteView::Folders), entries: Cow::Borrowed(&original), palette_search: None,
                favorite_list: Some(FavoriteList { bindings: &bindings, favorites: &[], names: &[], position: &mut position,
                    announce: false, edit: &mut edit }),
                favorite_help: false, result_help: false, range_selection: None, require_enter: false, announce_history: false,
                index: None, watched: None, watch_scan: None, files: None, details: None, nvda: &nvda,
                visible: Vec::new(), name_jump: NameJump::default(), return_focus: null_mut(), query: null_mut(), list,
                accept: null_mut(), manage: null_mut(), favorite_views: [null_mut(); FavoriteView::OPTIONS.len()],
                close: null_mut(), done: false, result: None,
            };
            picker.refresh_entries(Some(1));
            assert_eq!(picker.selected_index(), Some(1));

            picker.edit_favorite(null_mut(), FavoriteEdit::Assign(2));
            assert!(!picker.done);
            assert!(picker.result.is_none());
            let selected = picker.selected_index().unwrap();
            assert!(picker.entries[selected].target == original[1].target);
            assert_eq!(picker.entries[selected].label, "Robocze, 2");

            picker.edit_favorite(null_mut(), FavoriteEdit::Remove);
            assert!(!picker.done);
            assert!(picker.result.is_none());
            let selected = picker.selected_index().unwrap();
            assert!(picker.entries[selected].target == original[0].target);
            assert_eq!(picker.entries[selected].label, "Nowe");

            picker.choose(None);
            assert!(picker.done);
            assert!(picker.result == Some(original[0].target));
            DestroyWindow(list);
        }
    }

    #[test]
    fn keyboard_help_on_a_file_list_describes_keys_and_never_runs_them() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_BACK, VK_F4, VK_HOME, VK_SPACE};
        let paths = [PathBuf::from(r"C:\Próba\Raport.docx")];
        let entries = [Entry {
            target: Target::RecentFile { index: 0, action: HistoryAction::Open },
            label: "Raport.docx".into(), search_name: None,
        }];
        let (bindings, filters, mut view, mut position) = (Bindings::default(), Slots::default(), ResultView::default(), ResultPosition::default());
        let nvda = NvdaController::silent();
        unsafe {
            let window = |class: &str, text: &str| CreateWindowExW(0, wide(class).as_ptr(), wide(text).as_ptr(), 0, 0, 0, 320, 100,
                null_mut(), null_mut(), GetModuleHandleW(null()), null());
            let (list, query, accept) = (window("LISTBOX", ""), window("EDIT", ""), window("BUTTON", "&Otwórz"));
            let mut picker = Picker {
                mode: Mode::RecentFiles, entries: Cow::Borrowed(&entries), palette_search: None, favorite_list: None,
                favorite_help: false, result_help: true, range_selection: None, require_enter: false, announce_history: false,
                index: None, watched: Some(WatchedList { view: &mut view, filters: &filters, position: &mut position }), watch_scan: None,
                files: Some(FileList { paths: Cow::Borrowed(&paths), bindings: &bindings, options: ViewOptions::default(), undo_unavailable: None }),
                details: None, nvda: &nvda, visible: Vec::new(), name_jump: NameJump::default(), return_focus: null_mut(), query, list,
                accept, manage: null_mut(), favorite_views: [null_mut(); FavoriteView::OPTIONS.len()],
                close: null_mut(), done: false, result: None,
            };
            picker.refresh_entries(Some(0));
            let describe = |picker: &Picker<'_>, key, modifiers, focus| {
                picker.result_key_description(key, modifiers, bindings.action_for_key(key, modifiers), focus)
            };
            let digit = Modifiers { alt: true, shift: true, control: false };
            for (key, modifiers, expected) in [
                (VK_DELETE, Modifiers::NONE, "Usuń wpis"), (VK_RETURN, Modifiers::NONE, "Otwórz wskazany plik"),
                (VK_RETURN, Modifiers::CONTROL, "folderu pliku"), (u16::from(b'1'), digit, "Dokumenty"),
                (u16::from(b'0'), digit, "Wyczyść"), (u16::from(b'F'), digit, "szybkie filtry"),
                (VK_LEFT, Modifiers::NONE, "szczegóły"), (u16::from(b'O'), Modifiers::ALT, "przycisk Otwórz"),
                (VK_F4, Modifiers::ALT, "Zamknij"), (VK_F5, Modifiers::NONE, "bez polecenia"),
            ] {
                let text = describe(&picker, key, modifiers, list);
                assert!(text.as_ref().is_some_and(|text| text.contains(expected)), "{key} {text:?}");
            }
            assert!(describe(&picker, VK_SPACE, Modifiers::NONE, accept).unwrap().contains("przycisk"));
            for key in [VK_UP, VK_DOWN, VK_HOME, VK_TAB, VK_ESCAPE, u16::from(b'R')] {
                assert_eq!(describe(&picker, key, Modifiers::NONE, list), None);
            }
            for key in [VK_BACK, VK_DELETE, VK_SPACE, VK_LEFT, u16::from(b'R'), u16::from(b'7')] {
                assert_eq!(describe(&picker, key, Modifiers::NONE, query), None, "{key}");
            }
            assert!(describe(&picker, VK_RETURN, Modifiers::NONE, query).is_some());

            let press = |picker: &mut Picker<'_>, key: u16, focus| {
                let message = MSG { message: WM_KEYDOWN, wParam: usize::from(key), ..std::mem::zeroed() };
                picker.handle_file_key(null_mut(), &message, focus)
            };
            for key in [VK_DELETE, VK_RETURN, VK_LEFT, VK_F5, VK_SPACE] {
                assert!(press(&mut picker, key, list));
                assert!(!picker.done && picker.result.is_none() && picker.details.is_none());
            }
            assert!(!press(&mut picker, VK_SPACE, query));
            assert!(press(&mut picker, VK_ESCAPE, accept));
            assert!(!picker.result_help && !picker.done);
            assert!(!press(&mut picker, VK_DELETE, list));
            drop(picker);
            for window in [list, query, accept] { DestroyWindow(window); }
        }
        assert!(view.marked.is_empty());
    }

    #[test]
    fn favorite_and_destination_jumps_use_names_instead_of_annotations_or_paths() {
        let favorite = Entry {
            target: Target::Favorite { index: 0, kind: FavoriteKind::File, action: None },
            label: "Robocze materiały.md, folder Projekty, 1".into(),
            search_name: Some("Robocze materiały.md".into()),
        };
        let destination = Entry {
            target: Target::Choice(0),
            label: "Rozliczenia".into(),
            search_name: Some(r"D:\Dokumenty\Rozliczenia".into()),
        };
        let folder = Entry {
            target: Target::Favorite { index: 1, kind: FavoriteKind::Folder, action: None },
            label: "Rejestr.2026, 2".into(),
            search_name: Some("Rejestr.2026".into()),
        };
        assert_eq!(jump_entry_names(&favorite, &[]), ("Robocze materiały.md", "Robocze materiały"));
        assert_eq!(jump_entry_names(&favorite, &["Mój plik roboczy".into()]), ("Mój plik roboczy", "Mój plik roboczy"));
        assert_eq!(jump_entry_names(&destination, &[]), ("Rozliczenia", "Rozliczenia"));
        assert_eq!(jump_entry_names(&folder, &[]), ("Rejestr.2026", "Rejestr.2026"));
    }

    #[test]
    fn file_marks_precede_details_and_leave_the_original_search_name_intact() {
        let mut entry = Entry {
            target: Target::RecentFile { index: 0, action: HistoryAction::Open },
            label: r"Raport, folder 01.txt, folder D:\Dane".into(),
            search_name: Some("Raport, folder 01.txt".into()),
        };
        assert!(entry.marked_label(ViewOptions::default()).starts_with("zaznaczone Raport"));
        let options = ViewOptions { mark_after_name: true, ..Default::default() };
        assert_eq!(entry.marked_label(options), r"Raport, folder 01.txt, zaznaczone, folder D:\Dane");
        assert_eq!(entry.search_name.as_deref(), Some("Raport, folder 01.txt"));
        entry.target = Target::ChangedFile { index: 0, action: HistoryAction::Open };
        entry.label = "Zmieniono. Raport, folder 01.txt. Wykryto dziś.".into();
        assert_eq!(entry.marked_label(options), "Raport, folder 01.txt, zaznaczone. Zmieniono. Wykryto dziś.");
        entry.target = Target::IndexedFile { index: 0, action: HistoryAction::Open };
        entry.label = "Raport, folder 01.txt. Zmieniono dziś.".into();
        assert_eq!(entry.marked_label(options), "Raport, folder 01.txt, zaznaczone. Zmieniono dziś.");
    }

    #[test]
    fn file_patterns_can_match_the_entire_name_or_the_displayed_folder() {
        let rows = [
            Entry {
                target: Target::RecentFile { index: 0, action: HistoryAction::Open },
                label: r"Raport, folder 01.txt, folder D:\Archiwum".into(),
                search_name: Some("Raport, folder 01.txt".into()),
            },
            Entry {
                target: Target::RecentFile { index: 1, action: HistoryAction::Open },
                label: r"Raport.md, folder D:\Dokumenty".into(),
                search_name: Some("Raport.md".into()),
            },
        ];
        for (query, expected) in [(r"re:^Raport, folder \d+\.txt$", 0), (r"re:D:\\Dokumenty$", 1)] {
            let pattern = Pattern::filter_expression(query, Scope::FileFilter).unwrap().unwrap();
            assert_eq!(matching_pattern_entries(&rows, &pattern, Mode::RecentFiles), [expected]);
        }
        let rows = [rows[0].clone(), Entry {
            target: Target::RecentFile { index: 1, action: HistoryAction::Open },
            label: r"Raport.txt.bak, folder D:\Kopia.txt".into(),
            search_name: Some("Raport.txt.bak".into()),
        }];
        let pattern = Pattern::file_filter("*.txt").unwrap();
        assert_eq!(matching_pattern_entries(&rows, &pattern, Mode::RecentFiles), [0]);
    }

    #[test]
    fn filter_preserves_action_identity_and_matches_in_any_word_order() {
        let entries = [
            Entry {
                search_name: None,
                target: Target::Panel(PanelAction::Refresh),
                label: "Ctrl+R - Odśwież panel".into(),
            },
            Entry {
                search_name: None,
                target: Target::Panel(PanelAction::Move),
                label: "F6 - Przenieś do drugiego panelu".into(),
            },
        ];
        assert_eq!(matching_entries(&entries, " PANEL  CTRL+r ", Mode::Help), vec![0]);
        assert_eq!(matching_entries(&entries, "F6 prZeNieŚ", Mode::Help), vec![1]);
        assert!(matching_entries(&entries, "Ctrl+Q", Mode::Help).is_empty());
    }

    #[test]
    fn palette_prioritizes_names_and_can_match_descriptions_without_polish_diacritics() {
        let search = [
            ("Plik – F4", "Edytuj wskazany plik"),
            ("Ścieżka pliku – Ctrl+I", "Odczytaj położenie"),
            ("Otwórz w aplikacji z listy Amiga FM – Shift+Enter", "Zarządzaj aplikacjami i zmień ścieżkę programu"),
        ]
        .map(|(caption, description)| PaletteSearch {
            caption: fold_search_text(caption),
            description: fold_search_text(description),
        });
        assert_eq!(matching_palette_entries(&search, "sciezk"), vec![1, 2]);
        assert_eq!(matching_palette_entries(&search, "shift+enter zarządzaj"), vec![2]);
        assert_eq!(matching_palette_entries(&search, "EDYTUJ F4"), vec![0]);
        assert_eq!(matching_palette_entries(&search, "  "), vec![0, 1, 2]);
        assert!(matching_palette_entries(&search, "programu F4").is_empty());
    }

    #[test]
    fn favorite_letter_help_is_available_in_the_views_that_open_folders() {
        for view in [FavoriteView::All, FavoriteView::Folders] {
            let mode = Mode::Favorites(view);
            assert!(mode.opens_unique_favorite_folder());
            assert_eq!(mode.selection_help(), Some(panel_commands::FAVORITE_LETTER_HELP));
        }
        for mode in [Mode::Favorites(FavoriteView::Files), Mode::FavoriteAssignments, Mode::RecentFiles] {
            assert!(!mode.opens_unique_favorite_folder());
            assert_ne!(mode.selection_help(), Some(panel_commands::FAVORITE_LETTER_HELP));
        }
    }

    #[test]
    fn favorite_view_uses_entry_kind_even_with_the_same_spoken_name() {
        let entries = [FavoriteKind::File, FavoriteKind::Folder]
            .into_iter()
            .enumerate()
            .map(|(index, kind)| Entry {
                search_name: None,
                target: Target::Favorite {
                    index,
                    kind,
                    action: None,
                },
                label: "folder pracy".into(),
            })
            .collect::<Vec<_>>();
        assert_eq!(
            matching_entries(&entries, "folder", Mode::Favorites(FavoriteView::All)),
            vec![0, 1]
        );
        assert_eq!(
            matching_entries(&entries, "folder", Mode::Favorites(FavoriteView::Folders)),
            vec![1]
        );
        assert_eq!(
            matching_entries(&entries, "folder", Mode::Favorites(FavoriteView::Files)),
            vec![0]
        );
        assert!(matching_entries(&entries, "obcy", Mode::Favorites(FavoriteView::Folders)).is_empty());
    }

    #[test]
    fn clipboard_shortcuts_in_destination_lists_leave_the_search_edit_and_other_views_alone() {
        for moving in [false, true] {
            for frequent in [false, true] {
                let mode = Mode::TransferDestinations { frequent, moving };
                for key in [b'C', b'X', b'V'].map(WPARAM::from) {
                    for modifiers in [Modifiers::CONTROL, Modifiers::CONTROL_SHIFT] {
                        assert!(destination_clipboard_key(mode, false, key, modifiers));
                        assert!(!destination_clipboard_key(mode, true, key, modifiers));
                        assert!(!destination_clipboard_key(Mode::RecentFiles, false, key, modifiers));
                    }
                    assert!(!destination_clipboard_key(mode, false, key, Modifiers::NONE));
                }
                assert!(!destination_clipboard_key(mode, false, b'A' as usize, Modifiers::CONTROL));
            }
        }
    }

    #[test]
    fn both_transfer_views_match_unaccented_names_without_changing_labels_or_keys() {
        let entries = [
            Entry { search_name: Some(r"D:\Archiwum".into()), label: "Archiwum".into(), target: Target::Choice(0) },
            Entry { search_name: Some(r"D:\Zażółć\Zlecenia".into()), label: "Zlecenia".into(), target: Target::Choice(1) },
        ];
        for frequent in [false, true] {
            let mode = Mode::TransferDestinations { frequent, moving: false };
            assert!(mode.numbered());
            assert_eq!(matching_entries(&entries, "zazolc zlecenia", mode), vec![1]);
            assert_eq!(numbered_choices::label(1, &entries[1].label), "2. Zlecenia");
        }
    }
}

#[cfg(test)]
#[test]
#[ignore = "Tworzy okna wyłącznie na oddzielnym pulpicie testowym"]
fn transfer_picker_keyboard_reactivation_cancel_and_reopen() {
    use std::{thread, time::Duration};
    use windows_sys::Win32::System::StationsAndDesktops::{
        CloseDesktop, CreateDesktopW, SetThreadDesktop, DESKTOP_CREATEMENU,
        DESKTOP_CREATEWINDOW, DESKTOP_READOBJECTS, DESKTOP_WRITEOBJECTS,
    };
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled;
    unsafe {
        let desktop = CreateDesktopW(
            wide(&format!("AmigaTransfer{}", std::process::id())).as_ptr(),
            null(), null(), 0, DESKTOP_CREATEWINDOW | DESKTOP_CREATEMENU
                | DESKTOP_READOBJECTS | DESKTOP_WRITEOBJECTS, null(),
        );
        assert!(!desktop.is_null());
        let id = desktop as usize;
        let result = thread::spawn(move || {
            assert_ne!(SetThreadDesktop(id as _), 0);
            register().unwrap();
            let owner = CreateWindowExW(
                0, wide("STATIC").as_ptr(), wide("Test").as_ptr(), WS_OVERLAPPEDWINDOW,
                0, 0, 400, 200, null_mut(), null_mut(), GetModuleHandleW(null()), null_mut(),
            );
            assert!(!owner.is_null());
            ShowWindow(owner, SW_SHOW);
            SetFocus(owner);
            let rows = ["Muzyka", "Dokumenty"].into_iter().enumerate()
                .map(|(i, label)| Entry { label: label.to_owned(), search_name: None, target: Target::Choice(i) })
                .collect::<Vec<_>>();
            for moving in [false, true, false] {
                let mode = Mode::TransferDestinations { moving, frequent: false };
                let root = owner as usize;
                let keys = thread::spawn(move || {
                    assert_ne!(SetThreadDesktop(id as _), 0);
                    let wait = || thread::sleep(Duration::from_millis(40));
                    let owner = root as HWND;
                    for _ in 0..100 {
                        wait();
                        let h = GetWindow(owner, GW_ENABLEDPOPUP);
                        if h.is_null() || h == owner || IsWindowVisible(h) == 0 { continue; }
                        let list = GetDlgItem(h, RESULT_ID as i32);
                        let focus = || {
                            let mut info: GUITHREADINFO = std::mem::zeroed();
                            info.cbSize = std::mem::size_of_val(&info) as u32;
                            GetGUIThreadInfo(GetWindowThreadProcessId(h, null_mut()), &mut info);
                            info.hwndFocus
                        };
                        if list.is_null() || focus() != list { continue; }
                        let caption = read_window_text(h);
                        let owned = GetWindow(h, GW_OWNER) == owner && IsWindowEnabled(owner) == 0;
                        let switchable = GetWindowLongPtrW(h, GWL_EXSTYLE) as u32 & WS_EX_APPWINDOW != 0;
                        PostMessageW(list, WM_KEYDOWN, VK_DOWN as usize, 0);
                        wait();
                        let row = SendMessageW(list, LB_GETCURSEL, 0, 0);
                        PostMessageW(list, WM_KEYDOWN, VK_TAB as usize, 0);
                        wait();
                        let before = focus();
                        // Replay the activation messages without switching the user's desktop.
                        SendMessageW(h, WM_ACTIVATE, WA_INACTIVE as usize, 0);
                        SendMessageW(h, WM_SETFOCUS, 0, 0);
                        let restored = before != list && IsChild(h, before) != 0 && focus() == before;
                        PostMessageW(h, WM_KEYDOWN, VK_ESCAPE as usize, 0);
                        for _ in 0..50 {
                            wait();
                            if IsWindow(h) == 0 { break; }
                        }
                        if IsWindow(h) != 0 { PostMessageW(h, WM_CLOSE, 0, 0); }
                        return Some((caption, owned, switchable, row, restored));
                    }
                    let h = GetWindow(owner, GW_ENABLEDPOPUP);
                    if !h.is_null() && h != owner { PostMessageW(h, WM_CLOSE, 0, 0); }
                    None
                });
                let answer = show(owner, mode, &rows, &NvdaController::silent()).unwrap();
                assert!(answer.is_none());
                assert_eq!(keys.join().unwrap(), Some((mode.title().to_owned(), true, true, 1, true)));
                assert_ne!(IsWindowEnabled(owner), 0);
                assert_eq!(GetFocus(), owner);
            }
            DestroyWindow(owner);
        }).join();
        CloseDesktop(desktop);
        result.unwrap();
    }
}
