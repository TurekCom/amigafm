use windows::Win32::System::Com::{CLSCTX_INPROC_SERVER, CoCreateInstance};
use windows::Win32::UI::Accessibility::{
    CLSID_AccPropServices, IAccPropServices, Name_Property_GUID, PROPID_ACC_NAME,
};
use windows::core::PCWSTR;
use windows_sys::Win32::Graphics::Gdi::DEFAULT_GUI_FONT;
use windows_sys::Win32::UI::Controls::{
    BST_CHECKED, ICC_TAB_CLASSES, NMHDR, TCIF_TEXT, TCITEMW, TCM_GETCURSEL, TCM_INSERTITEMW,
    TCM_SETCURSEL, TCN_SELCHANGE,
};
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
    IsWindowEnabled, VK_DOWN, VK_ESCAPE, VK_LCONTROL, VK_LSHIFT, VK_RCONTROL, VK_RETURN, VK_RSHIFT,
    VK_TAB, VK_UP,
};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    BM_CLICK, BM_GETCHECK, BM_SETCHECK, BN_CLICKED, BS_AUTOCHECKBOX, CB_GETDROPPEDSTATE,
    CB_SHOWDROPDOWN, CBN_CLOSEUP, CBN_DROPDOWN, CBN_SELENDCANCEL, CHILDID_SELF, CREATESTRUCTW,
    EN_CHANGE, EN_SETFOCUS, ES_AUTOHSCROLL, ES_AUTOVSCROLL, ES_MULTILINE, ES_WANTRETURN, HWND_BOTTOM,
    IsChild, IsDialogMessageW, IsWindow, OBJID_CLIENT, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE,
    SetWindowPos, WM_NOTIFY, WM_SETFONT, WM_SYSCHAR, WM_SYSKEYDOWN, WS_GROUP,
};

use super::*;
use file_apps::ExtensionGroups;
use indexed_recent::ExcludedFolders;
use progress_io::ProgressSpeech;
use shortcut_bindings::{Bindings, KeyChord};
#[path = "reading_page.rs"]
mod reading_page;

const CLASS: &str = "AmigaFmPreferences";
const SEARCH: u16 = 3801;
const COMMANDS: u16 = 3802;
const CHANGE: u16 = 3803;
const REMOVE: u16 = 3804;
const RESTORE: u16 = 3805;
const RESTORE_ALL: u16 = 3806;
const SAVE: u16 = 3807;
const CANCEL: u16 = 3808;
const PROGRESS: u16 = 3809;
const EXTENSIONS: u16 = 3810;
const RECENT_EXCLUSIONS: u16 = 3811;
const MARK_ORDER: u16 = 3812;
const MARK_ORDER_LABEL: &str = "Położenie informacji o zaznaczeniu";
const WM_RESTORE_COMBO_SELECTION: u32 = WM_APP + 1;
const GENERAL_PAGE: u8 = 0;
const SHORTCUTS_PAGE: u8 = 1;
const APPLICATIONS_PAGE: u8 = 2;
const ACCESSIBILITY_PAGE: u8 = 3;
const AUDIO_PAGE: u8 = 4;
const FILE_OPERATIONS_PAGE: u8 = 5;
const HISTORY_PAGE: u8 = 6;
const READING_PAGE: u8 = 7;
const DRIVES_PAGE: u8 = 8;
const PAGES: [&str; 9] = ["Ogólne", "Skróty klawiszowe", "Aplikacje według rozszerzenia", "Dostępność", "Audio", "Operacje plikowe", "Historia plików", "Odczyt", "Dyski"];
const EXTENSIONS_LABEL: &str = "Rozszerzenia we wspólnych listach";
const EXTENSIONS_HINT: &str = "Wpisz jedną grupę w każdym wierszu, np. .md, .markdown, .txt. Pierwsze rozszerzenie wskazuje listę aplikacji i przypisania dla całej grupy. Puste pole pozostawia osobną listę dla każdego rozszerzenia.";
const EXCLUSIONS_LABEL: &str = "Wykluczone foldery";
const EXCLUSIONS_HINT: &str = "Wpisz jedną pełną ścieżkę w każdym wierszu. Foldery i ich podfoldery będą pomijane w nowych i zmienionych plikach z indeksu Windows i chmur.";

const GENERAL_OPTION_COUNT: usize = 12;
const AUDIO_OPTIONS_START: usize = GENERAL_OPTION_COUNT + 10;
const FILE_OPTIONS_START: usize = AUDIO_OPTIONS_START + 5;
const DRIVE_OPTIONS_START: usize = FILE_OPTIONS_START + 3;
const CHECK_OPTIONS: [&str; DRIVE_OPTIONS_START + 5] = [
    "Podawaj rozmiar pliku",
    "Podawaj typ pliku",
    "Podawaj datę utworzenia",
    "Podawaj datę modyfikacji",
    "Wyświetlaj katalogi na początku listy",
    "Pokazuj ukryte pliki i foldery",
    "Odczytuj nazwę panelu przy przełączaniu",
    "Otwieraj od razu ulubiony plik przypisany do cyfry",
    "Sprawdzaj aktualizacje programu przy uruchomieniu",
    "Otwieraj nowy plik tekstowy po utworzeniu",
    "Pomijaj foldery systemu i aplikacji w nowych i zmienionych plikach",
    "Zachowaj rozszerzenie pliku, jeśli pominięto je podczas zmiany nazwy",
    "Odczytuj krótki komunikat po zmianie zaznaczenia",
    "Pokazuj krótki komunikat brajlowski po zmianie zaznaczenia",
    "Potwierdzaj wybór cyfrą klawiszem Enter",
    "Odczytuj komunikat przy otwieraniu widoków historii plików",
    "Odczytuj dodatkowe komunikaty o wykonanych operacjach",
    "Odczytuj ścieżkę folderu w historii plików i wynikach wyszukiwania",
    "Odczytuj parametry pliku w historii i wynikach wyszukiwania",
    "Odczytuj liczbę elementów po wejściu do folderu lub odświeżeniu listy",
    "Licz znaki i wyrazy w dokumentach przy odczycie szczegółów folderu",
    "Otwieraj tekst PDF automatycznie po naciśnięciu F3",
    "Rozpoczynaj odtwarzanie po naciśnięciu F3",
    "Zapamiętuj miejsce odtwarzania lokalnych plików",
    "Zapamiętuj miejsce w lokalnych tekstach i książkach pod F3",
    media_window::AUDIO_ANNOUNCEMENTS_LABEL,
    "Aktualizuj narzędzia multimedialne w tle przy uruchomieniu",
    "Potwierdzaj przenoszenie plików do Kosza Windows",
    "Potwierdzaj trwałe usuwanie plików",
    "Automatycznie odświeżaj lokalne foldery po zmianach w innych programach",
    "Podawaj całkowity rozmiar dysku",
    "Podawaj zajęte miejsce",
    "Podawaj wolne miejsce",
    "Podawaj system plików",
    "Podawaj procent zajętości dysku",
];
const PROGRESS_LABEL: &str = "Odczyt procentów pozostałych operacji";
const PROGRESS_OPTIONS: [(ProgressSpeech, &str); 5] = [
    (ProgressSpeech::One, "Co 1 punkt procentowy"),
    (ProgressSpeech::Five, "Co 5 punktów procentowych"),
    (
        ProgressSpeech::Ten,
        "Co 10 punktów procentowych",
    ),
    (ProgressSpeech::TwentyFive, "Co 25 punktów procentowych"),
    (ProgressSpeech::ResultOnly, "Bez odczytu postępu (domyślnie)"),
];
const ACCESSIBLE_NAME_PROPERTIES: [windows::core::GUID; 2] = [PROPID_ACC_NAME, Name_Property_GUID];

#[derive(Clone)]
struct Draft {
    view: ViewOptions,
    open_favorites: bool,
    auto_update: bool,
    auto_media: bool,
    progress_speech: ProgressSpeech,
    shortcuts: Bindings,
    extension_groups: ExtensionGroups,
    excluded_recent_folders: ExcludedFolders,
}

impl Draft {
    fn checks(&self) -> [bool; CHECK_OPTIONS.len()] {
        [
            self.view.show_size,
            self.view.show_type,
            self.view.show_created,
            self.view.show_modified,
            self.view.sort.folders_first,
            self.view.show_hidden,
            self.view.announce_panel_switches,
            self.open_favorites,
            self.auto_update,
            self.view.open_new_text_file,
            self.view.omit_application_folders_from_recent,
            self.view.keep_rename_extension,
            self.view.speak_mark_changes,
            self.view.braille_mark_changes,
            self.view.confirm_numbered_choice_with_enter,
            self.view.announce_history_views,
            self.view.announce_extra_actions,
            self.view.announce_collection_folder,
            self.view.announce_collection_details,
            self.view.announce_folder_item_count,
            self.view.count_folder_text,
            self.view.open_pdf_text_in_preview,
            self.view.audio_autoplay,
            self.view.audio_resume,
            self.view.text_resume,
            self.view.audio_announcements,
            self.auto_media,
            self.view.confirm_recycle,
            self.view.confirm_permanent_delete,
            self.view.auto_refresh_local,
            self.view.drives.total,
            self.view.drives.used,
            self.view.drives.free,
            self.view.drives.filesystem,
            self.view.drives.percent,
        ]
    }

    fn update_checks(&mut self, values: [bool; CHECK_OPTIONS.len()]) {
        let [
            size,
            kind,
            created,
            modified,
            folders,
            show_hidden,
            announce_panel_switches,
            open_favorites,
            auto_update,
            open_new_text_file,
            omit_application_folders_from_recent,
            keep_rename_extension,
            speak_mark_changes,
            braille_mark_changes,
            confirm_numbered_choice_with_enter,
            announce_history_views,
            announce_extra_actions,
            announce_collection_folder,
            announce_collection_details,
            announce_folder_item_count,
            count_folder_text,
            open_pdf_text_in_preview,
            audio_autoplay,
            audio_resume,
            text_resume,
            audio_announcements,
            auto_media,
            confirm_recycle,
            confirm_permanent_delete,
            auto_refresh_local,
            total, used, free, filesystem, percent,
        ] = values;
        self.view.show_size = size;
        self.view.show_type = kind;
        self.view.show_created = created;
        self.view.show_modified = modified;
        self.view.sort.folders_first = folders;
        self.view.show_hidden = show_hidden;
        self.view.announce_panel_switches = announce_panel_switches;
        self.open_favorites = open_favorites;
        self.auto_update = auto_update;
        self.auto_media = auto_media;
        self.view.open_new_text_file = open_new_text_file;
        self.view.omit_application_folders_from_recent = omit_application_folders_from_recent;
        self.view.keep_rename_extension = keep_rename_extension;
        self.view.speak_mark_changes = speak_mark_changes;
        self.view.braille_mark_changes = braille_mark_changes;
        self.view.confirm_numbered_choice_with_enter = confirm_numbered_choice_with_enter;
        self.view.announce_history_views = announce_history_views;
        self.view.announce_extra_actions = announce_extra_actions;
        self.view.announce_collection_folder = announce_collection_folder;
        self.view.announce_collection_details = announce_collection_details;
        self.view.announce_folder_item_count = announce_folder_item_count;
        self.view.count_folder_text = count_folder_text;
        self.view.open_pdf_text_in_preview = open_pdf_text_in_preview;
        self.view.audio_autoplay = audio_autoplay;
        self.view.audio_resume = audio_resume;
        self.view.text_resume = text_resume;
        self.view.audio_announcements = audio_announcements;
        self.view.confirm_recycle = confirm_recycle;
        self.view.confirm_permanent_delete = confirm_permanent_delete;
        self.view.auto_refresh_local = auto_refresh_local;
        self.view.drives = crate::drive_info::Options { total, used, free, filesystem, percent };
    }
}

struct Row {
    action: PanelAction,
    name: String,
}

struct Capture {
    action: PanelAction,
    // Which key of the command is changing. The place after the last one adds a key.
    place: usize,
    pending: Option<KeyChord>,
}

struct Dialog<'a> {
    draft: Draft,
    rows: &'a [Row],
    visible: Vec<usize>,
    nvda: &'a NvdaController,
    tabs: HWND,
    page: u8,
    checks: [HWND; CHECK_OPTIONS.len()],
    reading: reading_page::ReadingPage,
    progress_label: HWND,
    progress_combo: HWND,
    mark_order_label: HWND,
    mark_order_combo: HWND,
    combo_before_drop: Option<usize>,
    search_label: HWND,
    search: HWND,
    list_label: HWND,
    list: HWND,
    change: HWND,
    remove: HWND,
    restore: HWND,
    restore_all: HWND,
    status: HWND,
    extension_hint: HWND,
    extension_label: HWND,
    extension_groups: HWND,
    extension_status: HWND,
    exclusions_hint: HWND,
    exclusions_label: HWND,
    exclusions: HWND,
    exclusions_status: HWND,
    save: HWND,
    cancel: HWND,
    capture: Option<Capture>,
    event: u16,
}

pub(super) unsafe fn register() -> Result<(), String> {
    let mut controls = INITCOMMONCONTROLSEX {
        dwSize: std::mem::size_of::<INITCOMMONCONTROLSEX>() as u32,
        dwICC: ICC_TAB_CLASSES,
    };
    if InitCommonControlsEx(&mut controls) == 0 {
        return Err(last_error_message(
            "Nie udało się przygotować kart ustawień",
        ));
    }
    register_class(CLASS, Some(window_proc))
}

impl AppState {
    pub(super) unsafe fn show_preferences(&mut self) {
        self.show_preferences_at(GENERAL_PAGE);
    }

    pub(super) unsafe fn show_recent_file_preferences(&mut self) {
        self.show_preferences_at(HISTORY_PAGE);
    }

    unsafe fn show_preferences_at(&mut self, mut page: u8) {
        let mut rows: Vec<_> = shortcut_bindings::actions()
            .filter(|&action| shortcut_bindings::editable(action))
            .map(|action| {
                let name = match action {
                    PanelAction::FavoriteSlot(digit) => {
                        format!("Przejdź do ulubionego, klawisz {}", favorites::slot_label(digit))
                    }
                    PanelAction::AssignFavoriteSlot(digit) => {
                        format!("Przypisz do ulubionego, klawisz {}", favorites::slot_label(digit))
                    }
                    PanelAction::QuickFilterSlot(digit) => format!("Zastosuj szybki filtr przypisany do cyfry {digit}"),
                    _ => panel_commands::menu_name_for_action(action)
                        .unwrap_or_else(|| self.action_description(action))
                        .trim_end_matches('…')
                        .to_string(),
                };
                Row { action, name }
            })
            .collect();
        rows.sort_by_cached_key(|row| row.name.to_lowercase());
        let mut draft = Draft {
            view: self.view_options,
            open_favorites: self.settings.favorites.options.open_file_on_shortcut,
            auto_update: self.settings.check_updates_on_start,
            auto_media: !self.settings.disable_media_updates,
            progress_speech: self.settings.progress_speech,
            shortcuts: self.settings.keyboard_shortcuts.clone(),
            extension_groups: self.settings.file_application_groups.clone(),
            excluded_recent_folders: self.settings.excluded_recent_folders.clone(),
        };
        loop {
            let result = show(self.hwnd, &rows, &self.nvda, draft, page);
            let (next, selected_page) = match result {
                Ok(Some(values)) => values,
                Ok(None) => return,
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            };
            draft = next;
            page = selected_page;
            let old_view = self.view_options;
            let old_settings = self.settings.clone();
            let reload_local = old_view.show_hidden != draft.view.show_hidden
                || old_view.auto_refresh_local != draft.view.auto_refresh_local;
            let changed_view = ViewOptions {
                drives: draft.view.drives,
                announce_panel_switches: draft.view.announce_panel_switches,
                speak_mark_changes: draft.view.speak_mark_changes,
                keep_rename_extension: draft.view.keep_rename_extension,
                braille_mark_changes: draft.view.braille_mark_changes,
                open_new_text_file: draft.view.open_new_text_file,
                omit_application_folders_from_recent: draft.view.omit_application_folders_from_recent,
                confirm_numbered_choice_with_enter: draft.view.confirm_numbered_choice_with_enter,
                announce_history_views: draft.view.announce_history_views,
                announce_extra_actions: draft.view.announce_extra_actions,
                announce_collection_details: draft.view.announce_collection_details,
                announce_folder_item_count: draft.view.announce_folder_item_count,
                count_folder_text: draft.view.count_folder_text,
                open_pdf_text_in_preview: draft.view.open_pdf_text_in_preview,
                audio_autoplay: draft.view.audio_autoplay,
                audio_resume: draft.view.audio_resume,
                text_resume: draft.view.text_resume,
                audio_announcements: draft.view.audio_announcements,
                confirm_recycle: draft.view.confirm_recycle,
                confirm_permanent_delete: draft.view.confirm_permanent_delete,
                ..old_view
            } != draft.view;
            self.view_options = draft.view;
            self.settings.favorites.options.open_file_on_shortcut = draft.open_favorites;
            self.settings.check_updates_on_start = draft.auto_update;
            self.settings.disable_media_updates = !draft.auto_media;
            self.settings.progress_speech = draft.progress_speech;
            self.settings.keyboard_shortcuts = draft.shortcuts.clone();
            self.settings.file_application_groups = draft.extension_groups.clone();
            self.settings.excluded_recent_folders = draft.excluded_recent_folders.clone();
            match self.save_settings() {
                Ok(()) => {
                    self.update_detail_title(true);
                    if old_view.drives != draft.view.drives {
                        for index in 0..self.panels.len() {
                            if matches!(self.panels[index].location, PanelLocation::Drives)
                                && !self.panels[index].is_search_active()
                            {
                                self.start_panel_load(index, None);
                            }
                        }
                    }
                    if changed_view {
                        if let Err(error) = self.refresh_view_options(reload_local) {
                            self.report_error(error);
                        }
                    } else {
                        self.create_menu();
                    }
                    self.notify("Zapisano ustawienia");
                    return;
                }
                Err(error) => {
                    self.settings = old_settings;
                    self.view_options = old_view;
                    self.report_error(format!("Nie udało się zapisać ustawień. {error}"));
                }
            }
        }
    }
}

unsafe fn show(
    owner: HWND,
    rows: &[Row],
    nvda: &NvdaController,
    draft: Draft,
    page: u8,
) -> Result<Option<(Draft, u8)>, String> {
    let previous_focus = GetFocus();
    let mut dialog = Dialog {
        draft,
        rows,
        visible: Vec::new(),
        nvda,
        page,
        tabs: null_mut(),
        checks: [null_mut(); CHECK_OPTIONS.len()],
        reading: reading_page::ReadingPage::default(),
        progress_label: null_mut(),
        progress_combo: null_mut(),
        mark_order_label: null_mut(),
        mark_order_combo: null_mut(),
        combo_before_drop: None,
        search_label: null_mut(),
        search: null_mut(),
        list_label: null_mut(),
        list: null_mut(),
        change: null_mut(),
        remove: null_mut(),
        restore: null_mut(),
        restore_all: null_mut(),
        status: null_mut(),
        extension_hint: null_mut(),
        extension_label: null_mut(),
        extension_groups: null_mut(),
        extension_status: null_mut(),
        exclusions_hint: null_mut(),
        exclusions_label: null_mut(),
        exclusions: null_mut(),
        exclusions_status: null_mut(),
        save: null_mut(),
        cancel: null_mut(),
        capture: None,
        event: 0,
    };
    EnableWindow(owner, 0);
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(CLASS).as_ptr(),
        wide("Ustawienia Amiga FM").as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        778,
        525,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        (&mut dialog as *mut Dialog<'_>).cast(),
    );
    if hwnd.is_null() {
        EnableWindow(owner, 1);
        SetFocus(previous_focus);
        return Err(last_error_message("Nie udało się otworzyć ustawień"));
    }
    let _apartment = ComApartment::new();
    let accessibility: Option<IAccPropServices> =
        CoCreateInstance(&CLSID_AccPropServices, None, CLSCTX_INPROC_SERVER).ok();
    let named_controls = [
        (windows::Win32::Foundation::HWND(dialog.mark_order_combo), MARK_ORDER_LABEL),
        (windows::Win32::Foundation::HWND(dialog.reading.group), reading_page::GROUP_LABEL),
        (
            windows::Win32::Foundation::HWND(dialog.progress_combo),
            PROGRESS_LABEL,
        ),
        (
            windows::Win32::Foundation::HWND(dialog.extension_groups),
            EXTENSIONS_LABEL,
        ),
        (windows::Win32::Foundation::HWND(dialog.exclusions), EXCLUSIONS_LABEL),
    ];
    if let Some(services) = &accessibility {
        for (control, name) in named_controls {
            let label = wide(name);
            for property in ACCESSIBLE_NAME_PROPERTIES {
                let _ = services.SetHwndPropStr(
                    control,
                    OBJID_CLIENT as u32,
                    CHILDID_SELF,
                    property,
                    PCWSTR(label.as_ptr()),
                );
            }
        }
    }
    ShowWindow(hwnd, SW_SHOW);
    SetFocus(if page == HISTORY_PAGE { dialog.exclusions } else { dialog.tabs });
    #[cfg(test)]
    tests::send_native_step(hwnd);

    let mut message: MSG = std::mem::zeroed();
    let saved = loop {
        match GetMessageW(&mut message, null_mut(), 0, 0) {
            -1 => break false,
            0 => {
                PostQuitMessage(message.wParam as i32);
                break false;
            }
            _ => {}
        }
        #[cfg(test)]
        if message.hwnd==hwnd && message.message==tests::NATIVE_STEP {
            tests::native_step(hwnd,&dialog);
            continue;
        }
        let consumed_key = matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN)
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
            && dialog.key(hwnd, &message);
        let consumed_access_key = dialog.capture.is_none()
            && message.message == WM_SYSCHAR
            && IsDialogMessageW(hwnd, &mut message) != 0;
        if !consumed_key && !consumed_access_key {
            TranslateMessage(&message);
            DispatchMessageW(&message);
        }
        match std::mem::take(&mut dialog.event) {
            SAVE => {
                if dialog.read_edit_settings() {
                    break true;
                }
            }
            CANCEL => break false,
            0 => {}
            event => dialog.manage(hwnd, event),
        }
    };
    if saved {
        dialog.draft.view.mark_after_name = SendMessageW(dialog.mark_order_combo, CB_GETCURSEL, 0, 0) == 1;
        let selected = SendMessageW(dialog.progress_combo, CB_GETCURSEL, 0, 0);
        if let Some(&(mode, _)) = PROGRESS_OPTIONS.get(selected as usize) {
            dialog.draft.progress_speech = mode;
        }
    }
    if let Some(services) = &accessibility {
        for (control, _) in named_controls {
            let _ = services.ClearHwndProps(
                control,
                OBJID_CLIENT as u32,
                CHILDID_SELF,
                &ACCESSIBLE_NAME_PROPERTIES,
            );
        }
    }
    EnableWindow(owner, 1);
    DestroyWindow(hwnd);
    let focus = if !previous_focus.is_null() && IsWindow(previous_focus) != 0 {
        previous_focus
    } else {
        owner
    };
    SetFocus(focus);
    Ok(saved.then_some((dialog.draft, dialog.page)))
}

// The keys of a command and, when there is room, one place for a new key.
fn changed_key_count(shortcuts: &Bindings, action: PanelAction) -> usize {
    let count = shortcuts.chords(action).len();
    count + usize::from(count < Bindings::chord_limit(action))
}

fn changed_key_label(shortcuts: &Bindings, action: PanelAction, place: usize) -> String {
    let chords = shortcuts.chords(action);
    match chords.get(place).and_then(|chord| chord.label()) {
        Some(key) if chords.len() > 1 => format!("Zmieniasz {key}. Pozostałe klawisze zostaną."),
        Some(key) => format!("Zmieniasz {key}."),
        None => "Dodajesz nowy klawisz.".to_owned(),
    }
}

impl Dialog<'_> {
    unsafe fn read_edit_settings(&mut self) -> bool {
        self.read_checks();
        let groups = match ExtensionGroups::from_text(&read_window_text(self.extension_groups)) {
            Ok(groups) => groups,
            Err(error) => {
                self.edit_error(APPLICATIONS_PAGE, self.extension_groups, self.extension_status, &error);
                return false;
            }
        };
        let exclusions = match ExcludedFolders::from_text(&read_window_text(self.exclusions), self.draft.view) {
            Ok(exclusions) => exclusions,
            Err(error) => {
                self.edit_error(HISTORY_PAGE, self.exclusions, self.exclusions_status, &error);
                return false;
            }
        };
        self.draft.extension_groups = groups;
        self.draft.excluded_recent_folders = exclusions;
        true
    }

    unsafe fn edit_error(&mut self, page: u8, edit: HWND, status: HWND, error: &str) {
        self.select_page(page);
        SetWindowTextW(status, wide(error).as_ptr());
        SetFocus(edit);
        self.nvda.speak_non_interrupting(error);
    }

    unsafe fn key(&mut self, hwnd: HWND, message: &MSG) -> bool {
        let key = message.wParam as u16;
        let modifiers = panel_key_modifiers();
        let focused = GetFocus();
        if super::is_repeated_dialog_action(message)
            && (key == VK_ESCAPE || (focused != self.extension_groups && focused != self.exclusions))
        {
            return true;
        }
        if self.capture.is_some() {
            if matches!(key, VK_ESCAPE | VK_RETURN) && modifiers == Modifiers::NONE {
                if key == VK_ESCAPE {
                    self.capture = None;
                    self.set_status("Anulowano zmianę skrótu");
                    SetFocus(self.list);
                } else if let Some(Capture {
                    action,
                    place,
                    pending: Some(chord),
                }) = self.capture.as_ref()
                {
                    let (action, place, chord) = (*action, *place, *chord);
                    self.capture = None;
                    let chords = self.draft.shortcuts.with_changed_chord(action, place, chord);
                    self.change_bindings(hwnd, action, chords);
                } else {
                    self.set_status("Najpierw naciśnij nową kombinację klawiszy");
                }
                return true;
            }
            if message.lParam & (1 << 30) != 0
                || matches!(
                    key,
                    VK_CONTROL
                        | VK_SHIFT
                        | VK_MENU
                        | VK_LCONTROL
                        | VK_RCONTROL
                        | VK_LSHIFT
                        | VK_RSHIFT
                        | VK_LMENU
                        | VK_RMENU
                )
            {
                return true;
            }
            if matches!(key, VK_UP | VK_DOWN) && modifiers == Modifiers::NONE {
                self.choose_changed_key(key == VK_DOWN);
                return true;
            }
            let chord = KeyChord::new(key, modifiers);
            let capture = self.capture.as_mut().unwrap();
            let chords = self.draft.shortcuts.chords(capture.action);
            if chords.iter().enumerate().any(|(place, &known)| known == chord && place != capture.place) {
                capture.pending = None;
                self.set_status("To polecenie ma już ten skrót. Wybierz inny.");
                return true;
            }
            if !chord.can_assign() || (modifiers.control && modifiers.alt && !left_alt_only()) {
                capture.pending = None;
                self.set_status("Ta kombinacja jest zarezerwowana. Wybierz inny skrót.");
                return true;
            }
            capture.pending = Some(chord);
            let label = chord.label().unwrap_or_default();
            self.set_status(&format!("{label}. Enter zatwierdza, Escape anuluje."));
            return true;
        }
        let mut reading_modifiers = modifiers;
        if message.message == WM_SYSKEYDOWN && message.lParam & (1 << 29) != 0 {
            reading_modifiers.alt = true;
        }
        if self.reading_key(focused,key,reading_modifiers) { return true; }
        if (focused == self.progress_combo || focused == self.mark_order_combo)
            && modifiers == Modifiers::NONE
            && matches!(key, VK_ESCAPE | VK_RETURN)
        {
            if SendMessageW(focused, CB_GETDROPPEDSTATE, 0, 0) != 0 {
                if key == VK_ESCAPE {
                    let previous = self.combo_before_drop.take();
                    SendMessageW(focused, CB_SHOWDROPDOWN, 0, 0);
                    if let Some(previous) = previous {
                        SendMessageW(focused, CB_SETCURSEL, previous, 0);
                    }
                    return true;
                }
                return false;
            }
            if key == VK_RETURN {
                SendMessageW(focused, CB_SHOWDROPDOWN, 1, 0);
                return true;
            }
        }
        match key {
            VK_ESCAPE => self.event = CANCEL,
            VK_TAB if ctrl_pressed() => {
                let step = if modifiers.shift { PAGES.len() - 1 } else { 1 };
                self.select_page(((usize::from(self.page) + step) % PAGES.len()) as u8);
                SetFocus(self.tabs);
                self.announce_page();
            }
            VK_TAB => {
                let mut order = vec![self.tabs];
                match self.page {
                    GENERAL_PAGE => {
                        order.extend_from_slice(&self.checks[..GENERAL_OPTION_COUNT]);
                        order.push(self.progress_combo);
                    }
                    SHORTCUTS_PAGE => order.extend([
                        self.search,
                        self.list,
                        self.change,
                        self.remove,
                        self.restore,
                        self.restore_all,
                    ]),
                    APPLICATIONS_PAGE => order.push(self.extension_groups),
                    ACCESSIBILITY_PAGE => {
                        order.extend_from_slice(&self.checks[GENERAL_OPTION_COUNT..AUDIO_OPTIONS_START]);
                        order.push(self.mark_order_combo);
                    }
                    AUDIO_PAGE => order.extend_from_slice(&self.checks[AUDIO_OPTIONS_START..FILE_OPTIONS_START]),
                    FILE_OPERATIONS_PAGE => order.extend_from_slice(&self.checks[FILE_OPTIONS_START..DRIVE_OPTIONS_START]),
                    DRIVES_PAGE => order.extend_from_slice(&self.checks[DRIVE_OPTIONS_START..]),
                    HISTORY_PAGE => order.push(self.exclusions),
                    READING_PAGE => self.reading.tab_order(&mut order),
                    _ => {}
                }
                order.extend([self.save, self.cancel]);
                order.retain(|&control| IsWindowEnabled(control) != 0);
                focus_in_order(&order, focused, modifiers.shift);
            }
            VK_DOWN if focused == self.search && !self.visible.is_empty() => {
                SetFocus(self.list);
            }
            VK_RETURN if focused == self.list && !self.visible.is_empty() => self.event = CHANGE,
            VK_RETURN if focused == self.search && !self.visible.is_empty() => {
                SetFocus(self.list);
            }
            VK_RETURN if focused == self.extension_groups || focused == self.exclusions => return false,
            VK_RETURN if focused == self.reading.group => return false,
            VK_RETURN if focused != self.tabs && focused != self.search && focused != self.list => {
                SendMessageW(focused, BM_CLICK, 0, 0);
            }
            _ => return false,
        }
        true
    }

    unsafe fn set_status(&self, message: &str) {
        SetWindowTextW(self.status, wide(message).as_ptr());
        self.nvda.speak_non_interrupting(message);
    }

    unsafe fn manage(&mut self, hwnd: HWND, event: u16) {
        self.capture = None;
        if event == RESTORE_ALL {
            if confirm_yes_no(
                hwnd,
                "Przywróć domyślne skróty",
                "Przywrócić domyślne przypisania wszystkich skrótów?".into(),
                self.nvda,
            ) {
                self.draft.shortcuts = Bindings::default();
                self.rebuild_list();
                self.set_status(
                    "Przywrócono domyślne skróty. Zapisz ustawienia, aby zastosować zmiany.",
                );
                self.focus_results();
            }
            return;
        }
        let Some(row) = self.selection().map(|index| &self.rows[index]) else {
            return;
        };
        let action = row.action;
        match event {
            CHANGE => {
                self.capture = Some(Capture {
                    action,
                    place: 0,
                    pending: None,
                });
                let label = self.draft.shortcuts.labels(action);
                let label = if label.is_empty() {
                    "brak przypisanego skrótu"
                } else {
                    &label
                };
                let choice = if changed_key_count(&self.draft.shortcuts, action) > 1 {
                    format!(" {} Strzałki w górę i w dół wybierają inny klawisz.", changed_key_label(&self.draft.shortcuts, action, 0))
                } else {
                    String::new()
                };
                self.set_status(&format!(
                    "{}, {label}.{choice} Naciśnij nową kombinację. Escape anuluje.",
                    row.name
                ));
                SetFocus(self.change);
            }
            REMOVE => self.change_bindings(hwnd, action, Vec::new()),
            RESTORE => self.change_bindings(hwnd, action, Bindings::default_chords(action)),
            _ => {}
        }
    }

    unsafe fn choose_changed_key(&mut self, forward: bool) {
        let Some(capture) = &mut self.capture else { return; };
        let count = changed_key_count(&self.draft.shortcuts, capture.action);
        capture.place = (capture.place + if forward { 1 } else { count - 1 }) % count;
        capture.pending = None;
        let label = changed_key_label(&self.draft.shortcuts, capture.action, capture.place);
        self.set_status(&format!("{label} Naciśnij nową kombinację."));
    }

    unsafe fn change_bindings(&mut self, hwnd: HWND, action: PanelAction, chords: Vec<KeyChord>) {
        let conflicts = self.draft.shortcuts.conflicts(action, &chords);
        if conflicts
            .iter()
            .any(|&item| !shortcut_bindings::editable(item))
        {
            self.set_status("Ta kombinacja służy do poruszania się po panelach");
        } else {
            let names = conflicts
                .iter()
                .filter_map(|&item| self.rows.iter().find(|row| row.action == item))
                .map(|row| row.name.as_str())
                .collect::<Vec<_>>()
                .join(", ");
            if names.is_empty()
                || confirm_yes_no(
                    hwnd,
                    "Zastąp przypisanie skrótu",
                    format!(
                        "Skrót jest używany w panelach przez: {names}. Zastąpić to przypisanie?"
                    ),
                    self.nvda,
                )
            {
                self.draft.shortcuts.replace(action, chords);
                self.rebuild_list();
                let keys = self.draft.shortcuts.labels(action);
                self.set_status(&if keys.is_empty() {
                    "Usunięto skrót. Zapisz ustawienia, aby zastosować zmiany.".to_owned()
                } else {
                    format!("Zmieniono przypisanie. Klawisze polecenia: {keys}. Zapisz ustawienia, aby zastosować zmiany.")
                });
            } else {
                self.set_status("Zachowano dotychczasowe przypisania");
            }
        }
        self.focus_results();
    }

    unsafe fn focus_results(&self) {
        SetFocus(if self.visible.is_empty() {
            self.search
        } else {
            self.list
        });
    }

    unsafe fn selection(&self) -> Option<usize> {
        let index = SendMessageW(self.list, LB_GETCURSEL, 0, 0);
        self.visible.get(index as usize).copied()
    }

    unsafe fn rebuild_list(&mut self) {
        let prior = self.selection();
        self.visible.clear();
        let filter = read_window_text(self.search).to_lowercase();
        SendMessageW(self.list, LB_RESETCONTENT, 0, 0);
        for (index, row) in self.rows.iter().enumerate() {
            let labels = self.draft.shortcuts.labels(row.action);
            let name = row_label(row, &labels, self.draft.shortcuts.has_override(row.action));
            let matching = name.to_lowercase();
            if filter
                .split_whitespace()
                .all(|word| matching.contains(word))
            {
                self.visible.push(index);
                SendMessageW(self.list, LB_ADDSTRING, 0, wide(&name).as_ptr() as LPARAM);
            }
        }
        if self.visible.is_empty() {
            SendMessageW(
                self.list,
                LB_ADDSTRING,
                0,
                wide("Brak wyników").as_ptr() as LPARAM,
            );
        } else {
            let selected = prior
                .and_then(|index| self.visible.iter().position(|&item| item == index))
                .unwrap_or(0);
            SendMessageW(self.list, LB_SETCURSEL, selected, 0);
        }
        self.set_button_availability();
    }

    unsafe fn set_button_availability(&self) {
        let action = self.selection().map(|index| self.rows[index].action);
        EnableWindow(self.change, i32::from(action.is_some()));
        EnableWindow(
            self.remove,
            i32::from(action.is_some_and(|action| !self.draft.shortcuts.chords(action).is_empty())),
        );
        EnableWindow(
            self.restore,
            i32::from(action.is_some_and(|action| self.draft.shortcuts.has_override(action))),
        );
        EnableWindow(
            self.restore_all,
            i32::from(self.draft.shortcuts != Bindings::default()),
        );
    }

    unsafe fn select_page(&mut self, page: u8) {
        self.page = page;
        SendMessageW(self.tabs, TCM_SETCURSEL, usize::from(page), 0);
        self.show_page();
    }

    fn announce_page(&self) {
        self.nvda.speak_non_interrupting(PAGES[usize::from(self.page)]);
    }

    unsafe fn show_page(&mut self) {
        self.read_checks();
        self.reading.render(self.draft.view,self.page==READING_PAGE);
        let visibility = |page| if self.page == page { SW_SHOW } else { SW_HIDE };
        for &control in self.checks[..GENERAL_OPTION_COUNT].iter().chain([&self.progress_label, &self.progress_combo]) {
            ShowWindow(control, visibility(GENERAL_PAGE));
        }
        for &control in self.checks[GENERAL_OPTION_COUNT..AUDIO_OPTIONS_START].iter().chain([&self.mark_order_label, &self.mark_order_combo]) {
            ShowWindow(control, visibility(ACCESSIBILITY_PAGE));
        }
        for &control in &self.checks[AUDIO_OPTIONS_START..FILE_OPTIONS_START] {
            ShowWindow(control, visibility(AUDIO_PAGE));
        }
        for &control in &self.checks[FILE_OPTIONS_START..DRIVE_OPTIONS_START] {
            ShowWindow(control, visibility(FILE_OPERATIONS_PAGE));
        }
        for &control in &self.checks[DRIVE_OPTIONS_START..] {
            ShowWindow(control, visibility(DRIVES_PAGE));
        }
        for control in [
            self.search_label,
            self.search,
            self.list_label,
            self.list,
            self.change,
            self.remove,
            self.restore,
            self.restore_all,
            self.status,
        ] {
            ShowWindow(control, visibility(SHORTCUTS_PAGE));
        }
        for control in [
            self.extension_hint,
            self.extension_label,
            self.extension_groups,
            self.extension_status,
        ] {
            ShowWindow(control, visibility(APPLICATIONS_PAGE));
        }
        for control in [self.exclusions_hint, self.exclusions_label, self.exclusions, self.exclusions_status] {
            ShowWindow(control, visibility(HISTORY_PAGE));
        }
    }
}

fn row_label(row: &Row, shortcuts: &str, changed: bool) -> String {
    if shortcuts.is_empty() {
        format!("{}, brak przypisanego skrótu", row.name)
    } else {
        let status = if changed { "zmieniony" } else { "domyślny" };
        format!("{}, {shortcuts}, {status}", row.name)
    }
}

unsafe extern "system" fn window_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let create = &*(lparam as *const CREATESTRUCTW);
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, create.lpCreateParams as isize);
            return DefWindowProcW(hwnd, msg, wparam, lparam);
        }
        WM_NCDESTROY => {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
        }
        _ => {}
    }
    let state = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as *mut Dialog<'_>;
    if let Some(dialog) = state.as_mut() {
        match msg {
            WM_CREATE => return if create_controls(hwnd, dialog) { 0 } else { -1 },
            WM_CLOSE => {
                dialog.event = CANCEL;
                return 0;
            }
            reading_page::RESTORE_GROUP => {
                dialog.restore_reading_group(wparam);
                return 0;
            }
            WM_RESTORE_COMBO_SELECTION => {
                let combo = if lparam == MARK_ORDER as isize { dialog.mark_order_combo } else { dialog.progress_combo };
                SendMessageW(combo, CB_SETCURSEL, wparam, 0);
                return 0;
            }
            WM_NOTIFY => {
                let header = &*(lparam as *const NMHDR);
                if header.hwndFrom == dialog.tabs && header.code == TCN_SELCHANGE {
                    dialog.capture = None;
                    dialog.page = SendMessageW(dialog.tabs, TCM_GETCURSEL, 0, 0)
                        .clamp(0, PAGES.len() as isize - 1) as u8;
                    dialog.show_page();
                    dialog.announce_page();
                }
            }
            WM_COMMAND => {
                let id = loword(wparam as u32);
                let code = hiword(wparam as u32);
                if dialog.reading_event(hwnd,id,code){return 0;}
                match (id, code) {
                    (PROGRESS | MARK_ORDER, code) if code == CBN_DROPDOWN as u16 => {
                        let selected = SendMessageW(lparam as HWND, CB_GETCURSEL, 0, 0);
                        dialog.combo_before_drop = usize::try_from(selected).ok();
                    }
                    (PROGRESS | MARK_ORDER, code) if code == CBN_SELENDCANCEL as u16 => {
                        if let Some(previous) = dialog.combo_before_drop.take() {
                            // Apply the original value after the native popup finishes closing.
                            PostMessageW(hwnd, WM_RESTORE_COMBO_SELECTION, previous, id as isize);
                        }
                    }
                    (PROGRESS | MARK_ORDER, code) if code == CBN_CLOSEUP as u16 => {
                        dialog.combo_before_drop = None;
                    }
                    (SEARCH, code) if code == EN_CHANGE as u16 && !dialog.list.is_null() => {
                        dialog.rebuild_list()
                    }
                    (SEARCH, code) if code == EN_SETFOCUS as u16 => dialog
                        .nvda
                        .speak_non_interrupting("Szukaj polecenia, pole edycji"),
                    (EXTENSIONS, code) if code == EN_CHANGE as u16 && !dialog.extension_status.is_null() => {
                        SetWindowTextW(dialog.extension_status, wide("").as_ptr());
                    }
                    (EXTENSIONS, code) if code == EN_SETFOCUS as u16 => {
                        dialog
                            .nvda
                            .speak_non_interrupting(&format!("{EXTENSIONS_LABEL}. {EXTENSIONS_HINT}"));
                    }
                    (RECENT_EXCLUSIONS, code) if code == EN_CHANGE as u16 && !dialog.exclusions_status.is_null() => {
                        SetWindowTextW(dialog.exclusions_status, wide("").as_ptr());
                    }
                    (RECENT_EXCLUSIONS, code) if code == EN_SETFOCUS as u16 => {
                        dialog.nvda.speak_non_interrupting("Jedna pełna ścieżka folderu w każdym wierszu.");
                    }
                    (COMMANDS, code) if code == LBN_SELCHANGE as u16 => {
                        dialog.set_button_availability()
                    }
                    (COMMANDS, code) if code == LBN_DBLCLK as u16 => dialog.event = CHANGE,
                    (CHANGE | REMOVE | RESTORE | RESTORE_ALL | SAVE | CANCEL, code)
                        if code == BN_CLICKED as u16 =>
                    {
                        dialog.event = id
                    }
                    _ => {}
                }
                return 0;
            }
            _ => {}
        }
    }
    DefWindowProcW(hwnd, msg, wparam, lparam)
}

unsafe fn create_controls(hwnd: HWND, dialog: &mut Dialog<'_>) -> bool {
    let font = GetStockObject(DEFAULT_GUI_FONT) as WPARAM;
    let control = |class: &str, title: &str, id: u16, style: u32, rect: [i32; 4]| {
        let [left, top, width, height] = rect;
        let handle = CreateWindowExW(
            0,
            wide(class).as_ptr(),
            wide(title).as_ptr(),
            WS_CHILD | WS_VISIBLE | style,
            left,
            top,
            width,
            height,
            hwnd,
            usize::from(id) as HMENU,
            GetModuleHandleW(null()),
            null_mut(),
        );
        if !handle.is_null() {
            SendMessageW(handle, WM_SETFONT, font, 1);
        }
        handle
    };
    let button = |label: &str, id, rect| {
        control("BUTTON", label, id, WS_TABSTOP | BS_PUSHBUTTON as u32, rect)
    };
    dialog.tabs = control(
        "SysTabControl32",
        "",
        0,
        WS_TABSTOP | WS_CLIPSIBLINGS,
        [10, 10, 737, 413],
    );
    if dialog.tabs.is_null() {
        return false;
    }
    for (index, label) in PAGES.iter().enumerate() {
        let mut title = wide(label);
        let mut item: TCITEMW = std::mem::zeroed();
        item.mask = TCIF_TEXT;
        item.pszText = title.as_mut_ptr();
        if SendMessageW(
            dialog.tabs,
            TCM_INSERTITEMW,
            index,
            (&item as *const TCITEMW) as LPARAM,
        ) == -1
        {
            return false;
        }
    }
    SendMessageW(dialog.tabs, TCM_SETCURSEL, usize::from(dialog.page), 0);
    if !dialog.reading.create(&control){return false;}
    for (index, label) in CHECK_OPTIONS.iter().enumerate() {
        let row = match index {
            DRIVE_OPTIONS_START.. => index - DRIVE_OPTIONS_START,
            FILE_OPTIONS_START.. => index - FILE_OPTIONS_START,
            AUDIO_OPTIONS_START.. => index - AUDIO_OPTIONS_START,
            GENERAL_OPTION_COUNT.. => index - GENERAL_OPTION_COUNT,
            _ => index,
        };
        let check = control(
            "BUTTON",
            label,
            0,
            WS_TABSTOP | BS_AUTOCHECKBOX as u32,
            [26, 48 + row as i32 * 27, 696, 26],
        );
        let value = dialog.draft.checks()[index];
        SendMessageW(
            check,
            BM_SETCHECK,
            if value { BST_CHECKED as usize } else { 0 },
            0,
        );
        dialog.checks[index] = check;
    }
    dialog.mark_order_label = control("STATIC", MARK_ORDER_LABEL, 0, 0, [26, 326, 696, 20]);
    dialog.mark_order_combo = control("COMBOBOX", "", MARK_ORDER,
        WS_TABSTOP | CBS_DROPDOWNLIST as u32, [26, 348, 696, 100]);
    for label in ["Przed nazwą elementu", "Po nazwie elementu"] {
        if SendMessageW(dialog.mark_order_combo, CB_ADDSTRING, 0, wide(label).as_ptr() as LPARAM) < 0 {
            return false;
        }
    }
    SendMessageW(dialog.mark_order_combo, CB_SETCURSEL, dialog.draft.view.mark_after_name as usize, 0);
    dialog.progress_label = control("STATIC", PROGRESS_LABEL, 0, 0, [26, 374, 696, 20]);
    dialog.progress_combo = control(
        "COMBOBOX",
        "",
        PROGRESS,
        WS_TABSTOP | WS_VSCROLL | CBS_DROPDOWNLIST as u32,
        [26, 396, 696, 138],
    );
    for (index, &(mode, label)) in PROGRESS_OPTIONS.iter().enumerate() {
        if SendMessageW(
            dialog.progress_combo,
            CB_ADDSTRING,
            0,
            wide(label).as_ptr() as LPARAM,
        ) < 0
        {
            return false;
        }
        if mode == dialog.draft.progress_speech {
            SendMessageW(dialog.progress_combo, CB_SETCURSEL, index, 0);
        }
    }
    dialog.search_label = control("STATIC", "&Szukaj polecenia", 0, WS_GROUP, [26, 49, 696, 20]);
    dialog.search = control(
        "EDIT",
        "",
        SEARCH,
        WS_TABSTOP | WS_BORDER | ES_AUTOHSCROLL as u32,
        [26, 71, 696, 26],
    );
    dialog.list_label = control(
        "STATIC",
        "Polecenia i przypisania",
        0,
        0,
        [26, 105, 696, 20],
    );
    dialog.list = control(
        "LISTBOX",
        "",
        COMMANDS,
        WS_TABSTOP | WS_BORDER | WS_VSCROLL | LBS_NOTIFY as u32,
        [26, 128, 696, 185],
    );
    dialog.change = button("Zmień skrót…", CHANGE, [26, 322, 138, 30]);
    dialog.remove = button("Usuń skrót", REMOVE, [174, 322, 122, 30]);
    dialog.restore = button("Przywróć domyślny", RESTORE, [306, 322, 162, 30]);
    dialog.restore_all = button(
        "Przywróć wszystkie domyślne…",
        RESTORE_ALL,
        [478, 322, 244, 30],
    );
    dialog.status = control("STATIC", "", 0, 0, [26, 360, 696, 48]);
    dialog.extension_hint = control(
        "STATIC",
        EXTENSIONS_HINT,
        0,
        0,
        [26, 49, 696, 55],
    );
    dialog.extension_label = control(
        "STATIC",
        "&Rozszerzenia we wspólnych listach",
        0,
        WS_GROUP,
        [26, 108, 696, 20],
    );
    dialog.extension_groups = control(
        "EDIT",
        &dialog.draft.extension_groups.text(),
        EXTENSIONS,
        WS_TABSTOP | WS_BORDER | WS_VSCROLL | (ES_AUTOVSCROLL | ES_MULTILINE | ES_WANTRETURN) as u32,
        [26, 130, 696, 176],
    );
    dialog.extension_status = control("STATIC", "", 0, 0, [26, 316, 696, 50]);
    dialog.exclusions_hint = control("STATIC", EXCLUSIONS_HINT, 0, 0, [26, 49, 696, 53]);
    dialog.exclusions_label = control("STATIC", "&Wykluczone foldery", 0, WS_GROUP, [26, 108, 696, 20]);
    dialog.exclusions = control(
        "EDIT",
        &dialog.draft.excluded_recent_folders.text(),
        RECENT_EXCLUSIONS,
        WS_TABSTOP | WS_BORDER | WS_VSCROLL | (ES_AUTOVSCROLL | ES_MULTILINE | ES_WANTRETURN) as u32,
        [26, 130, 696, 176],
    );
    dialog.exclusions_status = control("STATIC", "", 0, 0, [26, 316, 696, 50]);
    dialog.save = button("&Zapisz", SAVE, [510, 437, 104, 31]);
    dialog.cancel = button("&Anuluj", CANCEL, [628, 437, 104, 31]);
    let valid = dialog
        .checks
        .iter()
        .chain(
            [
                dialog.progress_label,
                dialog.progress_combo,
                dialog.mark_order_label,
                dialog.mark_order_combo,
                dialog.search_label,
                dialog.search,
                dialog.list_label,
                dialog.list,
                dialog.change,
                dialog.remove,
                dialog.restore,
                dialog.restore_all,
                dialog.status,
                dialog.extension_hint,
                dialog.extension_label,
                dialog.extension_groups,
                dialog.extension_status,
                dialog.exclusions_hint,
                dialog.exclusions_label,
                dialog.exclusions,
                dialog.exclusions_status,
                dialog.save,
                dialog.cancel,
            ]
            .iter(),
        )
        .all(|control| !control.is_null());
    if valid {
        SetWindowPos(
            dialog.tabs,
            HWND_BOTTOM,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
        dialog.rebuild_list();
        dialog.show_page();
    }
    valid
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shortcut_change_says_which_key_it_replaces() {
        let action = PanelAction::NewFolder;
        let mut shortcuts = Bindings::default();
        let [first, second] = Bindings::default_chords(action)[..] else { panic!("two default keys") };
        let text = |shortcuts: &Bindings, place| changed_key_label(shortcuts, action, place);
        assert_eq!(changed_key_count(&shortcuts, action), 2);
        assert_eq!(text(&shortcuts, 1), format!("Zmieniasz {}. Pozostałe klawisze zostaną.", second.label().unwrap()));
        shortcuts.replace(action, vec![first]);
        assert_eq!(changed_key_count(&shortcuts, action), 2);
        assert_eq!(text(&shortcuts, 0), format!("Zmieniasz {}.", first.label().unwrap()));
        assert_eq!(text(&shortcuts, 1), "Dodajesz nowy klawisz.");
        shortcuts.replace(action, Vec::new());
        assert_eq!(changed_key_count(&shortcuts, action), 1);
        assert_eq!(text(&shortcuts, 0), "Dodajesz nowy klawisz.");
    }

    thread_local! {
        static STEPS: std::cell::Cell<Option<(usize,bool,bool)>> = const {std::cell::Cell::new(None)};
    }

    pub(super) const NATIVE_STEP:u32=WM_APP+88;
    pub(super) unsafe fn send_native_step(window: HWND) {
        if STEPS.get().is_some() { PostMessageW(window,NATIVE_STEP,0,0); }
    }

    pub(super) unsafe fn native_step(window:HWND, dialog: &Dialog<'_>) {
        use windows_sys::Win32::UI::WindowsAndMessaging::WM_KEYUP;
        let Some((step,save,initial))=STEPS.get() else { return; };
        let group = dialog.reading.group;
        let selected = || SendMessageW(group, CB_GETCURSEL, 0, 0);
        let focus=GetFocus();
        let press = |key:u16| {
            assert_ne!(IsChild(window,focus),0);
            PostMessageW(focus, WM_KEYDOWN, key as usize, 0);
            PostMessageW(focus, WM_KEYUP, key as usize, 0);
        };
        let checked = || SendMessageW(focus, BM_GETCHECK, 0, 0)==BST_CHECKED as isize;
        eprintln!("Krok {step}, zapis {save}, fokus {}",read_window_text(focus));
        match step {
            0 => {
                assert_eq!(focus, dialog.tabs);
                assert_eq!(SendMessageW(focus, TCM_GETCURSEL, 0, 0),READING_PAGE as isize);
                press(VK_TAB);
            }
            1 => {
                assert_eq!(focus,group);
                assert_eq!(selected(),0);
                assert_eq!(read_window_text(group),"Szczegóły pliku na żądanie");
                press(VK_RETURN);
            }
            2 => {
                assert_ne!(SendMessageW(group,CB_GETDROPPEDSTATE,0,0),0);
                press(VK_DOWN);
            }
            3 => press(VK_ESCAPE),
            4 => {
                assert_eq!(SendMessageW(group,CB_GETDROPPEDSTATE,0,0),0);
                assert_eq!(selected(),0);
                press(VK_DOWN);
            }
            5 => {
                assert_eq!(selected(),1);
                assert_eq!(read_window_text(group),"Szczegóły folderu na żądanie");
                press(VK_TAB);
            }
            6..=9 => {
                assert!(read_window_text(focus).ends_with(&format!("{} z 8",step-5)));
                press(VK_TAB);
            }
            10 => {
                assert_eq!(read_window_text(focus),"Liczba dokumentów z policzonym tekstem, 5 z 8");
                press(VK_TAB);
            }
            11 => {
                assert_eq!(read_window_text(focus),"Liczba znaków ze spacjami, 6 z 8");
                PostMessageW(focus, WM_SYSKEYDOWN, 38, 1<<29);
            }
            12 => {
                assert_eq!(read_window_text(focus),"Liczba znaków ze spacjami, 5 z 8");
                PostMessageW(focus, WM_SYSKEYDOWN, VK_DOWN as usize, 1<<29);
            }
            13 => {
                assert_eq!(read_window_text(focus),"Liczba znaków ze spacjami, 6 z 8");
                press(VK_TAB);
            }
            14 => {
                assert_eq!(read_window_text(focus),"Liczba wyrazów, 7 z 8");
                assert_eq!(checked(),initial);
                press(32);
            }
            15 => {
                assert_ne!(checked(),initial);
                SetFocus(group);
            }
            16 => { assert_eq!(focus,group); press(38); }
            17 => { assert_eq!(selected(),0); press(VK_TAB); }
            18 => {
                assert_eq!(read_window_text(focus),if initial {"Czas trwania nagrania, 1 z 10"} else {"Bitrate w kbps, 1 z 10"});
                if initial {PostMessageW(focus, WM_SYSKEYDOWN, VK_DOWN as usize, 1<<29);}
                else {press(VK_TAB);}
            }
            19 => {
                assert_eq!(read_window_text(focus),"Czas trwania nagrania, 2 z 10");
                assert_eq!(checked(),initial);
                press(32);
            }
            20 => { assert_ne!(checked(),initial); }
            21 => { assert_eq!(checked(), dialog.draft.view.reads(crate::detail_order::Scope::File, crate::detail_order::Field::Duration)); }
            22 => press(if save {VK_RETURN} else {VK_ESCAPE}),
            _ => panic!("Okno nie zareagowało na zapis lub anulowanie"),
        }
        STEPS.set(Some((step+1, save, initial)));
        send_native_step(window);
    }

    #[test]
    #[ignore = "Otwiera trzy razy okno ustawień na pulpicie testowym, bez zapisu profilu użytkownika"]
    fn native_reading_page_cancel_save_and_reopen() {
        let mut draft = Draft {
            view: ViewOptions::default(), open_favorites: false, auto_update: false, auto_media: true,
            progress_speech: ProgressSpeech::ResultOnly, shortcuts: Bindings::default(),
            extension_groups: ExtensionGroups::default(), excluded_recent_folders: ExcludedFolders::default(),
        };
        unsafe {
            register().unwrap();
            let owner = CreateWindowExW(0, wide("STATIC").as_ptr(), wide("Test opcji").as_ptr(),
                WS_OVERLAPPEDWINDOW, 0, 0, 400, 200, null_mut(), null_mut(), GetModuleHandleW(null()), null_mut());
            assert!(!owner.is_null());
            let panel = create_listbox(owner, 101).unwrap();
            let status = create_status_bar(owner).unwrap();
            {
                use windows_sys::Win32::UI::Controls::{SB_SETTEXTW, SB_GETTEXTW};
                let mut out = [0u16; 64];
                SendMessageW(status, SB_SETTEXTW, 0, wide("Nagranie, 3:56").as_ptr() as LPARAM);
                let length = SendMessageW(status, SB_GETTEXTW, 0, out.as_mut_ptr() as LPARAM) as usize & 65535;
                assert_eq!(String::from_utf16_lossy(&out[..length]), "Nagranie, 3:56");
            }
            ShowWindow(owner, SW_SHOW);
            SetFocus(panel);
            for (save, expected) in [(false, true), (true, true), (false, false)] {
                STEPS.set(Some((0, save, expected)));
                let result = show(owner, &[], &NvdaController::silent(), draft.clone(), READING_PAGE).unwrap();
                assert_eq!(STEPS.take(), Some((23,save,expected)));
                assert_eq!(GetFocus(), panel);
                assert_eq!(result.is_some(), save);
                if let Some((new, page)) = result {
                    assert_eq!(page, READING_PAGE);
                    draft = new;
                }
            }
            assert!(!draft.view.reads(crate::detail_order::Scope::File, crate::detail_order::Field::Duration));
            assert!(!draft.view.reads(crate::detail_order::Scope::Directory, crate::detail_order::Field::Words));
            assert!(draft.view.reads(crate::detail_order::Scope::Directory, crate::detail_order::Field::Text));
            DestroyWindow(owner);
        }
    }


    #[test]
    fn drive_checkboxes_round_trip_independently() {
        let mut draft = Draft {
            view: serde_json::from_str("{}").unwrap(),
            open_favorites: false, auto_update: false, auto_media: true, progress_speech: ProgressSpeech::ResultOnly,
            shortcuts: Bindings::default(), extension_groups: ExtensionGroups::default(),
            excluded_recent_folders: ExcludedFolders::default(),
        };
        let initial = draft.checks();
        assert_eq!(&initial[DRIVE_OPTIONS_START..], &[true; 5]);
        for at in DRIVE_OPTIONS_START..CHECK_OPTIONS.len() {
            let mut values = initial;
            values[at] = false;
            draft.update_checks(values);
            draft.view = serde_json::from_str(&serde_json::to_string(&draft.view).unwrap()).unwrap();
            assert_eq!(draft.checks(), values);
            let options = draft.view.drives;
            assert_eq!([options.total, options.used, options.free, options.filesystem, options.percent],
                values[DRIVE_OPTIONS_START..]);
        }
    }

    #[test]
    fn rename_and_mark_settings_preserve_old_profiles_and_round_trip() {
        let mut draft = Draft {
            view: serde_json::from_str("{}").unwrap(),
            open_favorites: false, auto_update: false, auto_media: true, progress_speech: ProgressSpeech::ResultOnly,
            shortcuts: Bindings::default(), extension_groups: ExtensionGroups::default(),
            excluded_recent_folders: ExcludedFolders::default(),
        };
        let at = CHECK_OPTIONS.iter().position(|label| label.starts_with("Zachowaj rozszerzenie")).unwrap();
        assert!(at < GENERAL_OPTION_COUNT);
        let mut checks = draft.checks();
        assert!(checks[at]);
        assert!(!draft.view.mark_after_name);
        let rename = |view: ViewOptions| crate::complete_rename(view.rename_source("A.MP3", true), "B");
        assert_eq!(rename(draft.view), "B.MP3");
        checks[at] = false;
        draft.update_checks(checks);
        draft.view.mark_after_name = true;
        let saved: ViewOptions = serde_json::from_str(&serde_json::to_string(&draft.view).unwrap()).unwrap();
        assert_eq!(rename(saved), "B");
        assert_eq!(saved.item_mark_message("A.MP3", true), "A.MP3, zaznaczone");
    }

    #[test]
    fn folder_text_is_a_persistent_accessibility_option() {
        let mut draft = Draft {
            view: serde_json::from_str("{}").unwrap(),
            open_favorites: false, auto_update: false, auto_media: true, progress_speech: ProgressSpeech::ResultOnly,
            shortcuts: Bindings::default(), extension_groups: ExtensionGroups::default(),
            excluded_recent_folders: ExcludedFolders::default(),
        };
        let at = CHECK_OPTIONS.iter().position(|label| label.starts_with("Licz znaki i wyrazy")).unwrap();
        assert!((GENERAL_OPTION_COUNT..AUDIO_OPTIONS_START).contains(&at));
        let mut values = draft.checks();
        assert!(values[at]);
        values[at] = false;
        draft.update_checks(values);
        assert_eq!(draft.checks(), values);
        let saved: ViewOptions = serde_json::from_str(&serde_json::to_string(&draft.view).unwrap()).unwrap();
        assert!(!saved.count_folder_text);
        assert!(saved == ViewOptions { count_folder_text: false, ..Default::default() });
    }

    #[test]
    #[ignore = "Otwiera trzy razy okno ustawień na pulpicie testowym, bez zapisu profilu użytkownika"]
    fn native_folder_counts_cancel_save_and_reopen() {
        use windows_sys::Win32::UI::WindowsAndMessaging::{
            GUITHREADINFO, GetGUIThreadInfo, GetLastActivePopup, GetWindowThreadProcessId,
            IsWindowVisible, WM_KEYUP,
        };
        use std::{thread, time::Duration};
        let at = CHECK_OPTIONS.iter().position(|label| label.starts_with("Licz znaki i wyrazy")).unwrap();
        let mut draft = Draft {
            view: ViewOptions::default(), open_favorites: false, auto_update: false, auto_media: true,
            progress_speech: ProgressSpeech::ResultOnly, shortcuts: Bindings::default(),
            extension_groups: ExtensionGroups::default(), excluded_recent_folders: ExcludedFolders::default(),
        };
        unsafe {
            register().unwrap();
            let owner = CreateWindowExW(0, wide("STATIC").as_ptr(), wide("Test opcji").as_ptr(),
                WS_OVERLAPPEDWINDOW, 0, 0, 400, 200, null_mut(), null_mut(), GetModuleHandleW(null()), null_mut());
            assert!(!owner.is_null());
            let panel = create_listbox(owner, 101).unwrap();
            ShowWindow(owner, SW_SHOW);
            SetFocus(panel);
            for (save, expected) in [(false, true), (true, true), (false, false)] {
                let root = owner as usize;
                let keys = thread::spawn(move || {
                    let wait = || thread::sleep(Duration::from_millis(45));
                    for _ in 0..100 {
                        wait();
                        let h = GetLastActivePopup(root as HWND);
                        if h.is_null() || h == root as HWND || IsWindowVisible(h) == 0 { continue; }
                        let focus = || {
                            let mut info: GUITHREADINFO = std::mem::zeroed();
                            info.cbSize = std::mem::size_of_val(&info) as u32;
                            GetGUIThreadInfo(GetWindowThreadProcessId(h, null_mut()), &mut info);
                            info.hwndFocus
                        };
                        let key = |vk: u16| {
                            let target = focus();
                            if IsChild(h, target) != 0 {
                                PostMessageW(target, WM_KEYDOWN, vk as usize, 0);
                                PostMessageW(target, WM_KEYUP, vk as usize, 0);
                                wait();
                            }
                        };
                        wait();
                        let tabs = focus();
                        let mut valid = !tabs.is_null()
                            && SendMessageW(tabs, TCM_GETCURSEL, 0, 0) == ACCESSIBILITY_PAGE as isize;
                        for _ in GENERAL_OPTION_COUNT..=at { key(VK_TAB); }
                        let checkbox = focus();
                        valid &= read_window_text(checkbox) == CHECK_OPTIONS[at];
                        let checked = || SendMessageW(checkbox, BM_GETCHECK, 0, 0) == BST_CHECKED as isize;
                        valid &= checked() == expected;
                        key(32);
                        valid &= checked() != expected;
                        for _ in at..AUDIO_OPTIONS_START { key(VK_TAB); }
                        let combo = focus();
                        valid &= SendMessageW(combo, CB_GETCURSEL, 0, 0) == (!expected) as isize;
                        key(if expected { 0x28 } else { 0x26 });
                        valid &= SendMessageW(combo, CB_GETCURSEL, 0, 0) == expected as isize;
                        if save {
                            key(VK_TAB);
                            valid &= read_window_text(focus()) == "&Zapisz";
                            if valid { key(VK_RETURN); }
                        }
                        if IsWindow(h) != 0 { PostMessageW(h, WM_KEYDOWN, VK_ESCAPE as usize, 0); }
                        return valid;
                    }
                    false
                });
                let result = show(owner, &[], &NvdaController::silent(), draft.clone(), ACCESSIBILITY_PAGE).unwrap();
                assert!(keys.join().unwrap());
                assert_eq!(GetFocus(), panel);
                assert_eq!(result.is_some(), save);
                if let Some((new, page)) = result {
                    assert_eq!(page, ACCESSIBILITY_PAGE);
                    draft = new;
                }
            }
            assert!(!draft.view.count_folder_text);
            assert!(draft.view.mark_after_name);
            DestroyWindow(owner);
        }
    }

    #[test]
    #[ignore = "Otwiera trzy razy okno ustawień na pulpicie testowym, bez zapisu profilu użytkownika"]
    fn native_media_update_cancel_save_and_reopen() {
        use windows_sys::Win32::UI::WindowsAndMessaging::{
            GUITHREADINFO, GetGUIThreadInfo, GetLastActivePopup, GetWindowThreadProcessId,
            IsWindowVisible, WM_KEYUP,
        };
        use std::{thread, time::Duration};
        use windows_sys::Win32::System::StationsAndDesktops::{
            CreateDesktopW, SetThreadDesktop, DESKTOP_CREATEWINDOW,
            DESKTOP_READOBJECTS, DESKTOP_WRITEOBJECTS,
        };
        let at = CHECK_OPTIONS.iter().position(|label| label.starts_with("Aktualizuj narzędzia multimedialne")).unwrap();
        let mut draft = Draft {
            view: ViewOptions::default(), open_favorites: false, auto_update: false, auto_media: true,
            progress_speech: ProgressSpeech::ResultOnly, shortcuts: Bindings::default(),
            extension_groups: ExtensionGroups::default(), excluded_recent_folders: ExcludedFolders::default(),
        };
        unsafe {
            // Keep the entire check and the simulated keys off the user's desktop.
            let name = wide(&format!("AmigaMediaTest{}", std::process::id()));
            let desktop = CreateDesktopW(name.as_ptr(), null(), null(), 0,
                DESKTOP_CREATEWINDOW | DESKTOP_READOBJECTS | DESKTOP_WRITEOBJECTS, null());
            assert!(!desktop.is_null() && SetThreadDesktop(desktop) != 0);
            let desktop_id = desktop as usize;
            register().unwrap();
            let owner = CreateWindowExW(0, wide("STATIC").as_ptr(), wide("Test opcji").as_ptr(),
                WS_OVERLAPPEDWINDOW, 0, 0, 400, 200, null_mut(), null_mut(), GetModuleHandleW(null()), null_mut());
            assert!(!owner.is_null());
            let panel = create_listbox(owner, 101).unwrap();
            ShowWindow(owner, SW_SHOW);
            SetFocus(panel);
            for (save, expected) in [(false, true), (true, true), (false, false)] {
                let root = owner as usize;
                let keys = thread::spawn(move || {
                    assert_ne!(SetThreadDesktop(desktop_id as _), 0);
                    let wait = || thread::sleep(Duration::from_millis(45));
                    for _ in 0..100 {
                        wait();
                        let h = GetLastActivePopup(root as HWND);
                        if h.is_null() || h == root as HWND || IsWindowVisible(h) == 0 { continue; }
                        let focus = || {
                            let mut info: GUITHREADINFO = std::mem::zeroed();
                            info.cbSize = std::mem::size_of_val(&info) as u32;
                            GetGUIThreadInfo(GetWindowThreadProcessId(h, null_mut()), &mut info);
                            info.hwndFocus
                        };
                        let key = |vk: u16| {
                            let target = focus();
                            if IsChild(h, target) != 0 {
                                PostMessageW(target, WM_KEYDOWN, vk as usize, 0);
                                PostMessageW(target, WM_KEYUP, vk as usize, 0);
                                wait();
                            }
                        };
                        wait();
                        let tabs = focus();
                        let mut valid = !tabs.is_null()
                            && SendMessageW(tabs, TCM_GETCURSEL, 0, 0) == AUDIO_PAGE as isize;
                        for _ in AUDIO_OPTIONS_START..=at { key(VK_TAB); }
                        let checkbox = focus();
                        valid &= read_window_text(checkbox) == CHECK_OPTIONS[at];
                        let checked = || SendMessageW(checkbox, BM_GETCHECK, 0, 0) == BST_CHECKED as isize;
                        valid &= checked() == expected;
                        key(32);
                        valid &= checked() != expected;
                        if save {
                            for _ in at..FILE_OPTIONS_START { key(VK_TAB); }
                            valid &= read_window_text(focus()) == "&Zapisz";
                            if valid { key(VK_RETURN); }
                        }
                        if IsWindow(h) != 0 { PostMessageW(h, WM_KEYDOWN, VK_ESCAPE as usize, 0); }
                        return valid;
                    }
                    false
                });
                let result = show(owner, &[], &NvdaController::silent(), draft.clone(), AUDIO_PAGE).unwrap();
                assert!(keys.join().unwrap());
                assert_eq!(GetFocus(), panel);
                assert_eq!(result.is_some(), save);
                if let Some((new, page)) = result {
                    assert_eq!(page, AUDIO_PAGE);
                    draft = new;
                }
            }
            assert!(!draft.auto_media && !draft.auto_update);
            DestroyWindow(owner);
        }
    }

    #[test]
    fn audio_options_are_independent_of_program_updates_and_file_operations() {
        let mut draft = Draft {
            view: ViewOptions::default(), open_favorites: false, auto_update: false, auto_media: true,
            progress_speech: ProgressSpeech::ResultOnly, shortcuts: Bindings::default(),
            extension_groups: ExtensionGroups::default(), excluded_recent_folders: ExcludedFolders::default(),
        };
        let index = |prefix: &str| CHECK_OPTIONS.iter().position(|label| label.starts_with(prefix)).unwrap();
        let resume = index("Zapamiętuj miejsce w lokalnych tekstach");
        let update = index("Aktualizuj narzędzia multimedialne");
        let recycle = index("Potwierdzaj przenoszenie plików do Kosza");
        assert!((AUDIO_OPTIONS_START..FILE_OPTIONS_START).contains(&resume));
        assert!((AUDIO_OPTIONS_START..FILE_OPTIONS_START).contains(&update));
        assert_eq!(recycle, FILE_OPTIONS_START);
        let mut checks = draft.checks();
        checks[resume] = true;
        checks[update] = false;
        draft.update_checks(checks);
        assert!(draft.view.text_resume && draft.view.confirm_recycle);
        assert!(!draft.view.audio_resume && !draft.auto_media && !draft.auto_update);
        assert_eq!(draft.checks(), checks);
    }

    #[test]
    fn shortcut_rows_use_intentional_names_and_status() {
        let row = Row {
            action: PanelAction::Refresh,
            name: "Odśwież".into(),
        };
        assert_eq!(
            row_label(&row, "Ctrl+R, F12", false),
            "Odśwież, Ctrl+R, F12, domyślny"
        );
        assert_eq!(
            row_label(&row, "", true),
            "Odśwież, brak przypisanego skrótu"
        );
    }
}
