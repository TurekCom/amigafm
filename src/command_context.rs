use super::*;
use command_picker::{Entry, Mode, Target};
use shortcut_bindings::KeyChord;
use std::borrow::Cow;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
    VK_DOWN, VK_ESCAPE, VK_F4, VK_LCONTROL, VK_LEFT, VK_LMENU, VK_LSHIFT, VK_RCONTROL, VK_RMENU,
    VK_RETURN, VK_RSHIFT, VK_UP,
};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    CheckMenuItem, EnableMenuItem, GetMenuItemCount, GetMenuItemID, GetMenuStringW, GetSubMenu,
    MENUITEMINFOW, MIIM_STRING, MF_BYCOMMAND, MF_BYPOSITION, MF_ENABLED, MF_GRAYED, SetMenuItemInfoW,
};

const LEFT_ARROW: KeyChord = KeyChord::new(VK_LEFT, Modifiers::NONE);
#[cfg(test)]
use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_RIGHT;
#[cfg(test)]
const RIGHT_ARROW: KeyChord = KeyChord::new(VK_RIGHT, Modifiers::NONE);
pub(super) const WINDOWS_OPEN_WITH_IN_PROGRESS: &str = "Trwa systemowy wybór aplikacji";
const SEARCH_RESULTS_ARE_NO_FOLDER: &str = "Wyniki wyszukiwania nie są folderem. Najpierw otwórz folder docelowy";
const SETTINGS_FILE_COMMANDS: &[(u16, &str, &str)] = &[
    (IDM_EXPORT_SETTINGS, "Zapisz kopię ustawień…", "Zapisz aktualną konfigurację, w tym skróty i Ulubione, do wybranego pliku JSON"),
    (IDM_IMPORT_SETTINGS, "Wczytaj kopię ustawień…", "Wybierz zapisaną konfigurację. Amiga FM wczyta ją po ponownym uruchomieniu"),
];

pub(super) fn settings_file_command(id: u16) -> Option<(&'static str, &'static str)> {
    SETTINGS_FILE_COMMANDS.iter().find(|row| row.0 == id).map(|row| (row.1, row.2))
}
pub(super) const ARCHIVE_MENU_COMMANDS: &[(u16, &str, &str)] = &[
    (IDM_EXTRACT_HERE, "Wypakuj tutaj", "Wypakuj archiwum lub wskazane pozycje obok pliku archiwum."),
    (IDM_EXTRACT_TO_FOLDER, "Wypakuj do katalogu z nazwą archiwum", "Wypakuj archiwum lub wskazane pozycje do folderu o nazwie archiwum."),
];
const LOCAL_FILE_COMMANDS: &[(u16, &str, &str)] = &[
    (IDM_WEBDAV_COPIES, remote_edit::COPIES_LABEL, remote_edit::COPIES_HELP),
    (IDM_JOIN_SPLIT_ARCHIVE, JOIN_SPLIT_ARCHIVE_LABEL, JOIN_SPLIT_ARCHIVE_DESCRIPTION),
    (
        IDM_CHECKSUM_CREATE,
        CHECKSUM_CREATE_LABEL,
        "Oblicz sumy zaznaczonych plików. Przy zajętej nazwie wybierz sposób zapisu lub anuluj.",
    ),
    (
        IDM_CHECKSUM_VERIFY,
        CHECKSUM_VERIFY_LABEL,
        "Sprawdź dane z wybranego pliku .sha256 lub z sumy przypisanej do wskazanego pliku.",
    ),
];

impl AppState {
    pub(super) fn shortcut_panel(&self, focused: HWND) -> Option<usize> {
        if focused == self.hwnd {
            Some(self.active_panel)
        } else {
            self.panels
                .iter()
                .position(|panel| panel.list_hwnd == focused)
        }
    }

    pub(super) fn shortcut_action(&self, key: u16, modifiers: Modifiers) -> Option<PanelAction> {
        if modifiers.control && modifiers.alt && !left_alt_only() {
            return None;
        }
        self.settings
            .keyboard_shortcuts
            .action_for_key(key, modifiers)
    }

    pub(super) fn contextual_binding(
        &self,
        panel_index: usize,
        chord: KeyChord,
        binding: Option<PanelAction>,
    ) -> Option<PanelAction> {
        if binding == Some(PanelAction::Delete) && matches!(self.panels[panel_index].location, PanelLocation::Archive(_)) {
            Some(PanelAction::DeletePermanently)
        } else if binding == Some(PanelAction::PasteToFolder)
            && !unsafe { self.clipboard_has_files() }
            && self.action_unavailable(panel_index, PanelAction::MoveToFolder).is_none()
        {
            Some(PanelAction::MoveToFolder)
        } else if chord == KeyChord::new(VK_RETURN, Modifiers::CONTROL) && self.panels[panel_index].is_search_active()
            && binding == Some(PanelAction::QuickFileApplication)
        {
            Some(PanelAction::ShowResultFolder)
        } else if chord == LEFT_ARROW
            && (binding.is_none()
                || (binding == Some(PanelAction::FileDetails)
                    && self.action_unavailable(panel_index, PanelAction::FileDetails).is_some()))
        {
            Some(PanelAction::SwitchPanel)
        } else if chord == KeyChord::new(VK_UP, Modifiers::ALT)
            && binding == Some(PanelAction::JumpMarked(false))
            && self.panels[panel_index].marked.is_empty()
        {
            Some(PanelAction::Up)
        } else {
            binding
        }
    }

    fn contextual_bindings(
        &self,
        panel_index: usize,
    ) -> impl Iterator<Item = (PanelAction, String)> + '_ {
        let left_unbound = self.shortcut_action(VK_LEFT, Modifiers::NONE).is_none();
        self.settings
            .keyboard_shortcuts
            .bindings()
            .map(|(action, chord, label)| (Some(action), chord, label))
            .chain(left_unbound.then(|| {
                (None, LEFT_ARROW, panel_commands::LEFT_ARROW_LABEL.to_owned())
            }))
            .filter_map(move |(action, chord, label)| {
                self.contextual_binding(panel_index, chord, action)
                    .map(|action| (action, label))
            })
    }

    pub(super) fn action_description(&self, action: PanelAction) -> &'static str {
        self.description_for_panel(self.active_panel, action)
    }

    fn description_for_panel(&self, panel_index: usize, action: PanelAction) -> &'static str {
        let panel = &self.panels[panel_index];
        let remote = match &panel.location {
            PanelLocation::Remote(remote) => Some(remote),
            _ => None,
        };
        let working_copy = |purpose| remote.is_some_and(|remote| {
            self.application_file_path(panel_index, purpose)
                .is_some_and(|file| remote_edit::supports(&remote.resource, &file))
        });
        let archive = matches!(&self.panels[panel_index].location, PanelLocation::Archive(_));
        match action {
            PanelAction::Open if self.remote_location_for_panel(panel_index).is_some_and(|remote| {
                self.panels[panel_index].selected_entry().is_some_and(|entry| {
                    entry.kind == EntryKind::File
                        && entry.path.as_deref().is_some_and(|path| crate::remote_edit::supports(&remote.resource, path))
                })
            }) => {
                "Otwórz dokument WebDAV w aplikacji Windows. Zapis wraca na serwer, gdy wersja na serwerze się nie zmieniła. Przy konflikcie program zachowuje kopię roboczą"
            }
            PanelAction::Open if archive && self.panels[panel_index].selected_entry()
                .is_some_and(|entry| entry.kind == EntryKind::File) => "Otwórz tymczasową kopię pliku z archiwum w domyślnej aplikacji Windows",
            PanelAction::Open => "Otwórz wskazany element",
            PanelAction::Up => "Przejdź do katalogu nadrzędnego lub listy lokalizacji",
            PanelAction::ToggleMark => "Zaznacz lub odznacz wskazany element. Kolejność odczytu i komunikaty mowy i brajla ustawisz na karcie Dostępność",
            PanelAction::ExtendSelection(false) => "Zaznacz zakres o jeden wiersz w górę. Zmiana kierunku skraca zakres. Wcześniejsze zaznaczenia pozostają",
            PanelAction::ExtendSelection(true) => "Zaznacz zakres o jeden wiersz w dół. Zmiana kierunku skraca zakres. Wcześniejsze zaznaczenia pozostają",
            PanelAction::ExtendToEdge(false) => "Zaznacz do początku listy wraz z bieżącą pozycją. Filtr ogranicza zakres. Wcześniejsze pojedyncze zaznaczenia pozostają",
            PanelAction::ExtendToEdge(true) => "Zaznacz do końca listy wraz z bieżącą pozycją. Filtr ogranicza zakres. Wcześniejsze pojedyncze zaznaczenia pozostają",
            PanelAction::ClipboardCopy if matches!(&self.panels[panel_index].location, PanelLocation::Remote(_)) => {
                "Skopiuj zaznaczone pliki z serwera do schowka. Escape przerywa oczekiwanie podczas sprawdzania źródła"
            }
            PanelAction::ClipboardCopy => "Skopiuj do schowka widoczne zaznaczenie lub wskazaną pozycję. Po skopiowaniu usłyszysz liczbę elementów",
            PanelAction::ClipboardCut if matches!(&self.panels[panel_index].location, PanelLocation::Remote(_)) => {
                "Wytnij pliki z serwera do schowka. Escape przerywa oczekiwanie podczas sprawdzania źródła. Poza Amiga FM pliki zostaną wklejone jako kopie"
            }
            PanelAction::ClipboardCut => "Wytnij do schowka widoczne zaznaczenie lub wskazaną pozycję. Usłyszysz liczbę elementów. Pliki zostaną przeniesione dopiero po wklejeniu",
            PanelAction::ClipboardPaste => {
                "Wklej pliki ze schowka do folderu w aktywnym panelu. Usłyszysz liczbę wklejonych elementów. Kopie między folderami NTFS zachowują dodatkowe strumienie. Strzałki odczytują szczegóły, a Escape przerywa operację. Po wycięciu możesz ponowić wklejenie pominiętych pozycji. Przy zgodnych nazwach sprawdź rozmiary i daty. Wybranie „Zachowaj obie wersje” dodaje numer do nazwy. W chmurze poprzednia wersja po zastąpieniu może pozostać obok pliku. Między folderami różnych chmur program porównuje lokalną kopię przed usunięciem źródła. Przy blokadzie ponawia próbę"
            }
            PanelAction::UnmarkAll => "Odznacz wszystko",
            PanelAction::InvertMarks => "Odwróć zaznaczenie",
            PanelAction::SwitchPanel => "Przełącz do drugiego panelu",
            PanelAction::ContextMenu => "Pokaż menu kontekstowe Amiga FM. Na końcu jest klasyczne menu kontekstowe Windows, jeśli jest dostępne",
            PanelAction::Rename if archive => "Zmień nazwę pliku lub folderu w archiwum. Kursor jest na początku dotychczasowej nazwy. Jeśli pominiesz rozszerzenie pliku, jego zachowanie zależy od ustawienia na karcie Ogólne. Ctrl+Z przywraca poprzednią nazwę w tej sesji",
            PanelAction::Rename if remote.as_ref().is_some_and(|location| location.resource.protocol == NetworkProtocol::WebDav) =>
                "Zmień nazwę na serwerze WebDAV. Kursor jest na początku dotychczasowej nazwy. Jeśli pominiesz rozszerzenie pliku, jego zachowanie zależy od ustawienia na karcie Ogólne. Ctrl+Z może przywrócić poprzednią nazwę pliku, gdy serwer potwierdzi jego wersję",
            PanelAction::Rename => "Zmień nazwę wskazanego pliku lub folderu. Kursor jest na początku dotychczasowej nazwy. Jeśli pominiesz rozszerzenie pliku, jego zachowanie zależy od ustawienia na karcie Ogólne. Ctrl+A zaznacza całość",
            PanelAction::Copy if archive => {
                "Wypakuj wskazane pozycje z archiwum do drugiego panelu. Fokus zostaje w panelu źródłowym"
            }
            PanelAction::Copy if matches!(&self.panels[1 - panel_index].location, PanelLocation::Archive(_)) => {
                "Kopiuj do bieżącego folderu w archiwum drugiego panelu. Escape anuluje zapis przed podmianą archiwum. Fokus zostaje w panelu źródłowym"
            }
            PanelAction::Copy => {
                "Kopiuj widoczne zaznaczenie lub wskazaną pozycję do drugiego panelu. Po skopiowaniu grupy usłyszysz liczbę elementów. Potwierdzenie podaje pliki i cel. Kopie między folderami NTFS zachowują dodatkowe strumienie. Strzałki odczytują szczegóły, a Escape przerywa operację. Fokus zostaje w panelu źródłowym"
            }
            PanelAction::Move if archive => {
                "Przenieś pliki lub foldery z archiwum do lokalnego folderu drugiego panelu. Wpisy zostaną usunięte z archiwum po sprawdzeniu zapisanych kopii. Fokus zostaje w panelu źródłowym"
            }
            PanelAction::Move if matches!(&self.panels[1 - panel_index].location, PanelLocation::Archive(_)) => {
                "Przenieś do bieżącego folderu w archiwum drugiego panelu. Zmienione źródło pozostaje na dysku. Escape anuluje zapis przed podmianą archiwum. Fokus zostaje w panelu źródłowym"
            }
            PanelAction::Move if remote.as_ref().zip(self.remote_location_for_panel(1 - panel_index))
                .is_some_and(|(source, target)| source.resource.protocol == NetworkProtocol::WebDav
                    && source.resource.stable_key() == target.resource.stable_key()) => {
                "Przenieś do drugiego panelu na tym samym serwerze WebDAV. Ctrl+Z może cofnąć przeniesienie pliku na wolną ścieżkę, gdy serwer potwierdzi jego wersję. Fokus zostaje w panelu źródłowym"
            }
            PanelAction::Move => {
                "Przenieś widoczne zaznaczenie lub wskazaną pozycję do drugiego panelu. Po przeniesieniu grupy usłyszysz liczbę elementów. Potwierdzenie podaje pliki i cel. Przy dłuższym przenoszeniu strzałki odczytują szczegóły, a Escape przerywa operację. Jeśli przeniesienie wymaga kopii, wykrycie zmiany źródła wstrzymuje jego usunięcie. Fokus zostaje w panelu źródłowym. Przy zgodnych nazwach sprawdź rozmiary i daty. Wybranie „Zachowaj obie wersje” dodaje numer do nazwy. W chmurze poprzednia wersja po zastąpieniu może pozostać obok pliku. Między folderami różnych chmur program porównuje lokalną kopię przed usunięciem źródła. Przy blokadzie ponawia próbę"
            }
            PanelAction::NewFolder if archive => "Utwórz pusty folder w bieżącym katalogu archiwum",
            PanelAction::NewFolder => "Utwórz folder w aktywnym panelu",
            PanelAction::Delete | PanelAction::DeletePermanently if archive && self.view_options.confirm_numbered_choice_with_enter => {
                "Usuń wpisy z archiwum. Cyfra wskazuje odpowiedź, Enter zatwierdza, Escape anuluje. Ctrl+Z przywraca wpisy w tej sesji"
            }
            PanelAction::Delete | PanelAction::DeletePermanently if archive => {
                "Usuń wpisy z archiwum. Cyfra od razu wykonuje wybór, Escape anuluje. Ctrl+Z przywraca wpisy w tej sesji"
            }
            PanelAction::Delete if !self.view_options.confirm_recycle => {
                "Przenieś widoczne zaznaczenie lub wskazaną pozycję bezpośrednio do Kosza Windows. Podgląd wybranego nagrania zakończy się także podczas pauzy. Po przeniesieniu grupy usłyszysz liczbę elementów. Przy odmowie podsumowanie podaje przyczynę"
            }
            PanelAction::Delete if self.view_options.confirm_numbered_choice_with_enter => {
                "Przenieś widoczne zaznaczenie lub wskazaną pozycję do Kosza Windows. Cyfra wskazuje odpowiedź. Enter zatwierdza. Escape anuluje. Po zatwierdzeniu podgląd wybranego nagrania zakończy się także podczas pauzy. Po przeniesieniu grupy usłyszysz liczbę elementów. Przy odmowie podsumowanie podaje przyczynę"
            }
            PanelAction::Delete => {
                "Przenieś widoczne zaznaczenie lub wskazaną pozycję do Kosza Windows. Cyfra od razu wykonuje wybór. Escape anuluje. Po zatwierdzeniu podgląd wybranego nagrania zakończy się także podczas pauzy. Po przeniesieniu grupy usłyszysz liczbę elementów. Przy odmowie podsumowanie podaje przyczynę"
            }
            PanelAction::DeletePermanently if !self.view_options.confirm_permanent_delete => {
                "Usuń widoczne zaznaczenie lub wskazaną pozycję trwale, z pominięciem Kosza, bez pytania. Po usunięciu grupy usłyszysz liczbę elementów. Trwałe usunięcie zamyka historię cofania"
            }
            PanelAction::DeletePermanently if self.view_options.confirm_numbered_choice_with_enter => {
                "Usuń widoczne zaznaczenie lub wskazaną pozycję trwale, z pominięciem Kosza. Po usunięciu grupy usłyszysz liczbę elementów. Trwałe usunięcie zamyka historię cofania. Cyfra wskazuje odpowiedź. Enter zatwierdza. Escape anuluje"
            }
            PanelAction::DeletePermanently => {
                "Usuń widoczne zaznaczenie lub wskazaną pozycję trwale, z pominięciem Kosza. Po usunięciu grupy usłyszysz liczbę elementów. Trwałe usunięcie zamyka historię cofania. Cyfra od razu wykonuje wybór. Escape anuluje"
            }
            PanelAction::Refresh if self.view_options.auto_refresh_local
                && matches!(&panel.location, PanelLocation::Filesystem(path) if !is_unc_path(path))
                && !panel.is_search_active() => {
                "Odśwież aktywny panel. W folderach lokalnych nowe pliki pojawiają się też automatycznie w kolejności sortowania. Odczyt liczby elementów przy ręcznym odświeżeniu można włączyć na karcie Dostępność"
            }
            PanelAction::Refresh => {
                "Odśwież aktywny panel. Odczyt liczby elementów można włączyć na karcie Dostępność. Przy nieudanym odświeżeniu folderu sieciowego zachowaj ostatnią wczytaną listę"
            }
            PanelAction::Sort(by) => by.command_name(),
            PanelAction::UndoFileOperation => "Cofnij operację plikową z tej sesji, w tym przeniesienie do Kosza, utworzenie pliku lub folderu, przeniesienie z archiwum oraz kopiowanie lub przeniesienie do archiwum. Zastąpione pozycje można przywrócić, gdy Amiga zachowała ich kopię. Na WebDAV można cofnąć zmianę nazwy lub przeniesienie pliku na wolną ścieżkę na tym samym serwerze, jeśli serwer potwierdzi jego wersję",
            PanelAction::SelectFirst => "Przejdź do pierwszej pozycji na liście",
            PanelAction::SelectLast => "Przejdź do ostatniej pozycji na liście",
            PanelAction::SelectPage(false) => "Przejdź o stronę w górę listy",
            PanelAction::SelectPage(true) => "Przejdź o stronę w dół listy",
            PanelAction::JumpMarked(false) => "Przejdź do poprzedniej widocznej zaznaczonej pozycji bez zmiany zaznaczenia",
            PanelAction::JumpMarked(true) => "Przejdź do następnej widocznej zaznaczonej pozycji bez zmiany zaznaczenia",
            PanelAction::PreviousSameExtension => "Przejdź do poprzedniego widocznego pliku o tym samym rozszerzeniu",
            PanelAction::NextSameExtension => "Przejdź do następnego widocznego pliku o tym samym rozszerzeniu",
            PanelAction::BackgroundAudio(_) => panel_commands::menu_name_for_action(action).unwrap_or("Steruj odtwarzaniem w tle"),
            PanelAction::ConvertDocument if archive || remote.is_some() => "Konwertuj dokumenty, nagrania i obrazy. Wybierz format i folder Windows do zapisania wyniku. Dla TXT i Markdown wybierzesz kodowanie i końce wierszy. Pliki DOC, ODT i RTF do 16 MiB wymagają odpowiedniego czytnika. Zapis DOC wymaga LibreOffice i programu Pandoc.",
            PanelAction::ConvertDocument if audio_conversion::Engine::discover().is_some() => "Konwertuj dokumenty, nagrania i obrazy lub wyodrębnij dźwięk z filmu. Możesz też sprawdzić, czy pojedynczy plik o nieznanym rozszerzeniu zawiera dźwięk. Dla TXT i Markdown wybierzesz kodowanie i końce wierszy. Pliki DOC, ODT i RTF do 16 MiB wymagają odpowiedniego czytnika. Zapis DOC wymaga LibreOffice i programu Pandoc.",
            PanelAction::ConvertDocument => "Konwertuj dokumenty i obrazy. Wybierz format i folder zapisu. Dla TXT i Markdown wybierzesz kodowanie i końce wierszy. Pliki DOC, ODT i RTF do 16 MiB wymagają odpowiedniego czytnika. Zapis DOC wymaga LibreOffice i programu Pandoc.",
            PanelAction::DeferFiles => "Odłóż wskazany plik lub widoczne zaznaczenie do wspólnej listy. Każda ścieżka trafia na listę raz",
            PanelAction::DeferredFiles => "Otwórz odłożone pliki. Skopiuj zaznaczone pliki do schowka lub folderu albo usuń wpis z listy",
            PanelAction::MarkAll => "Zaznacz wszystko",
            PanelAction::Search => "Wyszukaj pliki i foldery według nazwy, maski lub wyrażenia po re:. Opcja Szukaj w podkatalogach włącza lub wyłącza wyszukiwanie rekurencyjne. Alt+Z zmienia zakres, a strzałka w dół w polu wyszukiwania pokazuje historię fraz",
            PanelAction::ExitSearch => "Wyjdź z wyników wyszukiwania",
            PanelAction::MarkByExtension => "Zaznacz pliki po rozszerzeniu",
            PanelAction::MarkByName => "Zaznacz widoczne pozycje według fragmentu nazwy, maski całej nazwy lub wyrażenia po re:",
            PanelAction::FilePreview if matches!(&self.panels[panel_index].location, PanelLocation::Archive(_)) => {
                "Otwórz tekst, PDF, inny dokument lub odtwarzacz dla pliku z archiwum. F1 pokazuje klawisze podglądu. Escape przerywa oczekiwanie lub zamyka podgląd"
            }
            PanelAction::FilePreview => "Otwórz tekst, PDF, inny dokument, książkę EPUB albo odtwarzacz. F1 pokazuje klawisze podglądu. W odtwarzaczu Ctrl+Shift+M przełącza komunikaty. NVDA+End odczytuje stan. W ustawieniach audio można osobno włączyć pamięć miejsca w nagraniach i tekstach. Escape przerywa oczekiwanie lub zamyka podgląd",
            PanelAction::EditFile if working_copy(file_apps::Purpose::Editor) => "Otwórz kopię roboczą WebDAV w przypisanym edytorze. Zapis wraca na serwer po sprawdzeniu wersji. Przy konflikcie kopia pozostaje dostępna w menu Plik",
            PanelAction::EditFile if archive => "Zapisz osobną kopię pliku z archiwum pod wybraną ścieżką i otwórz ją w edytorze",
            PanelAction::EditFile if remote.is_some() => "Zapisz kopię pliku z serwera pod wybraną ścieżką i otwórz ją w edytorze. Zmiany zapisują się w lokalnym pliku",
            PanelAction::EditFile => "Otwórz plik w edytorze przypisanym do jego typu. Przy niedostępnym edytorze można wskazać jego nową ścieżkę",
            PanelAction::NewTextFile if self.view_options.open_new_text_file => {
                "Utwórz plik tekstowy w aktywnym folderze. Alt+U zatwierdza nazwę i otwiera plik w edytorze"
            }
            PanelAction::NewTextFile => "Utwórz plik tekstowy w aktywnym folderze. Alt+U zatwierdza nazwę. Otwieranie pliku po utworzeniu ustawisz na karcie Ogólne",
            PanelAction::FileApplications if working_copy(file_apps::Purpose::Once) => "Wybierz aplikację dla dokumentu WebDAV pod kursorem. Zapis kopii roboczej wraca na serwer po sprawdzeniu wersji",
            PanelAction::FileApplications if archive => "Wybierz aplikację i otwórz tymczasową kopię pliku z archiwum pod kursorem",
            PanelAction::FileApplications if remote.is_some() => "Wybierz aplikację i otwórz tymczasową kopię pliku z serwera pod kursorem",
            PanelAction::FileApplications => {
                "Pokaż aplikacje dla pliku pod kursorem. Wybierz cyfrą lub strzałkami. Na liście możesz też wpisać początek nazwy lub inicjały. Lewa strzałka lub Escape wraca do pliku. Alt+S przechodzi do pola szukania. Dodaj aplikację pokazuje wykryte programy, a Zarządzaj aplikacjami pozwala zmienić przypisania"
            }
            PanelAction::QuickFileApplication if working_copy(file_apps::Purpose::Quick) => "Otwórz kopię roboczą WebDAV w szybkiej aplikacji. Zapis wraca na serwer po sprawdzeniu wersji",
            PanelAction::QuickFileApplication if archive => "Otwórz tymczasową kopię pliku z archiwum w szybkiej aplikacji",
            PanelAction::QuickFileApplication if remote.is_some() => "Otwórz tymczasową kopię pliku z serwera w szybkiej aplikacji",
            PanelAction::QuickFileApplication => {
                "Otwórz w szybkiej aplikacji dla tego typu pliku. Przy pierwszym użyciu wybierz aplikację cyfrą lub strzałkami i zatwierdź Enterem. Przy niedostępnym programie można wskazać jego nową ścieżkę"
            }
            PanelAction::WindowsOpenWith => "Otwórz systemowy dialog Otwórz za pomocą",
            PanelAction::MediaUpdate => media_update::DESCRIPTION,
            PanelAction::CheckUpdate => {
                "Sprawdź aktualizację Amiga FM wraz z FFmpeg, FFprobe i Pandoc. Po zgodzie program pobierze i sprawdzi pakiet, zapisze kopię ustawień i zamknie się na czas instalacji w tle. Escape anuluje pobieranie. Podczas synchronizacji WebDAV możesz ponowić próbę po zakończeniu zapisu"
            }
            PanelAction::Preferences => "Otwórz ustawienia Amiga FM. Ctrl+Tab zmienia kartę. Na karcie Odczyt wybierz miejsce odczytu. Spacja przełącza pole, Alt ze strzałką w górę lub w dół zmienia jego miejsce. Alt+Z zapisuje ustawienia",
            PanelAction::SystemContextMenu => "Otwórz klasyczne menu kontekstowe Windows. Zmień nazwę otwiera pole edycji dla jednej pozycji",
            PanelAction::CopyPath => "Skopiuj pełne ścieżki zaznaczonych pozycji jako tekst",
            PanelAction::WindowsShare => "Otwórz systemowy panel udostępniania dla wskazanego pliku",
            PanelAction::PasteToFolder => {
                "Wybierz folder lokalny lub sieciowy dla plików ze schowka. Wybór folderu rozpoczyna operację bez dodatkowego pytania. Escape zamyka listę celów bez zmiany schowka. W trakcie transferu Escape anuluje dalszą pracę. Alt+Tab pozwala do niej wrócić. Kopiuj do otwiera się dla skopiowanych plików, a Przenieś do dla wyciętych. Użyj strzałek, cyfry lub wyszukiwania. Po wycięciu możesz ponowić wklejenie pominiętych pozycji. Przy zgodnych nazwach sprawdź rozmiary i daty. Wybranie „Zachowaj obie wersje” dodaje numer do nazwy. W chmurze poprzednia wersja po zastąpieniu może pozostać obok pliku. Między folderami różnych chmur program porównuje lokalną kopię przed usunięciem źródła. Przy blokadzie ponawia próbę"
            }
            PanelAction::CopyToFolder => {
                "Skopiuj zaznaczone pliki do wskazanego folderu lokalnego lub sieciowego. Wybór folderu rozpoczyna operację bez dodatkowego pytania. Escape zamyka listę celów bez zmiany schowka. W trakcie transferu Escape anuluje dalszą pracę. Alt+Tab pozwala do niej wrócić. Szukaj bez polskich znaków albo wybierz cel cyfrą lub strzałkami. Po udanych transferach dostępne są najczęściej używane cele"
            }
            PanelAction::MoveToFolder => {
                "Przenieś zaznaczone pliki do wskazanego folderu lokalnego lub sieciowego. Wybór folderu rozpoczyna operację bez dodatkowego pytania. Escape zamyka listę celów bez zmiany schowka. W trakcie transferu Escape anuluje dalszą pracę. Alt+Tab pozwala do niej wrócić. Skrót w panelu wybiera te pliki, gdy schowek nie zawiera plików. Szukaj bez polskich znaków albo wybierz cel cyfrą lub strzałkami. Po udanych transferach dostępne są najczęściej używane cele. Jeśli przenoszenie wymaga kopii, wykrycie zmiany źródła wstrzymuje jego usunięcie. Przy zgodnych nazwach sprawdź rozmiary i daty. Wybranie „Zachowaj obie wersje” dodaje numer do nazwy. W chmurze poprzednia wersja po zastąpieniu może pozostać obok pliku. Między folderami różnych chmur program porównuje lokalną kopię przed usunięciem źródła. Przy blokadzie ponawia próbę"
            }
            PanelAction::MediaPreview if archive => {
                "Włącz lub wyłącz odtwarzanie w tle podczas poruszania się po nagraniach w archiwum"
            }
            PanelAction::MediaPreview => {
                "Włącz lub wyłącz odtwarzanie w tle podczas poruszania się po liście"
            }
            PanelAction::ToggleKeyboardHelp => {
                if self.keyboard_help {
                    "Wyłącz tryb pomocy klawiaturowej"
                } else {
                    "Włącz tryb pomocy klawiaturowej"
                }
            }
            PanelAction::ShortcutList => "Pokaż skróty klawiaturowe",
            PanelAction::CommandPalette => "Otwórz paletę poleceń. W polu szukania wpisz nazwę, skrót lub fragment opisu. Na liście można wpisać początek nazwy lub inicjały. Alt+S wraca do pola szukania",
            PanelAction::Filter => "Filtruj aktywny panel według fragmentu nazwy, maski całej nazwy lub wyrażenia po re:",
            PanelAction::QuickFilters => "Pokaż szybkie filtry panelu i zmień ich przypisania do cyfr. Po zastosowaniu filtra program podaje jego nazwę",
            PanelAction::QuickFilterSlot(_) => "Zastosuj przypisany szybki filtr w aktywnym panelu",
            PanelAction::ClearPanelFilter => "Wyczyść filtr aktywnego panelu",
            PanelAction::ReadContainingFolder => "Odczytaj ścieżkę folderu wskazanego pliku",
            PanelAction::ShowResultFolder => "Przejdź do folderu wyniku wyszukiwania i wskaż plik w panelu",
            PanelAction::Favorites => {
                "Otwórz ulubione z fokusem na pierwszej pozycji. Wpisz początek nazwy lub inicjały, aby od razu przejść do jednoznacznie dopasowanego folderu. Alt+S przechodzi do filtrowania. Skrót pojawia się po nazwie wpisu. Alt+W pokazuje wszystkie wpisy, Alt+F foldery, a Alt+P pliki. Skróty przejścia i przypisania działają w panelu, podczas filtrowania i na liście ulubionych"
            }
            PanelAction::ToggleFavorite => "Dodaj plik lub folder pod kursorem do ulubionych albo usuń jego zapisany wpis",
            PanelAction::FavoriteSlot(_) => "Przejdź do przypisanego ulubionego z panelu, filtra lub listy ulubionych",
            PanelAction::AssignFavoriteSlot(_) => "Przypisz wskazany plik lub folder do klawisza. Na liście ulubionych fokus zostaje na wpisie. Dla zajętego klawisza sprawdź oba wpisy i wybierz Zastąp albo Anuluj",
            PanelAction::GoToPath => "Wpisz ścieżkę pliku lub folderu",
            PanelAction::GoToProfile => "Otwórz folder profilu Windows w aktywnym panelu",
            PanelAction::GoToDocuments => "Otwórz systemowy folder Dokumenty w aktywnym panelu",
            PanelAction::GoToDownloads => "Otwórz systemowy folder Pobrane w aktywnym panelu",
            PanelAction::GoToCloud(provider) => provider.description(),
            PanelAction::CopyToCloud(provider) => provider.copy_description(),
            PanelAction::MoveToCloud(_) => "Wybierz lokalny folder tej chmury i potwierdź przeniesienie wskazanych pozycji. Przed usunięciem źródła między chmurami program porównuje lokalną kopię. Synchronizację wykonuje aplikacja chmury",
            PanelAction::CloudWindowsMenu(_) => "Otwórz menu chmury dla zaznaczenia. Najpierw dostępne polecenia przechowywania offline i zwalniania miejsca z Eksploratora. Escape wraca do panelu",
            PanelAction::RevealInExplorer => "Otwórz Eksplorator plików i zaznacz wskazane pozycje w ich folderze",
            PanelAction::CloudLinks => "Skopiuj łącze, gdy klient chmury udostępnia jedno rozpoznane polecenie kopiowania. W pozostałych przypadkach otwórz menu udostępniania i łączy",
            PanelAction::ConfigureCloudFolders => "Przypisz lub usuń lokalny folder OneDrive, Google Drive, iCloud Drive lub Dropbox",
            PanelAction::DrivePicker(0) => "Wybierz dysk lewego panelu",
            PanelAction::DrivePicker(_) => "Wybierz dysk prawego panelu",
            PanelAction::HistoryBack => "Wróć do poprzedniego miejsca w aktywnym panelu",
            PanelAction::HistoryForward => "Przejdź dalej w historii aktywnego panelu",
            PanelAction::RecentFiles => "Pokaż ostatnio otwierane w Amiga FM pliki dostępne dla Windows. Enter otwiera plik, Ctrl+Enter przechodzi do folderu, a Delete usuwa wpis z historii",
            PanelAction::ChangedFiles => "Pokaż ostatnie pliki z indeksu Windows i chmur lub zapisane wyniki obserwowanych folderów. F5 odświeża listę w tle. Obie listy obsługują filtry, zaznaczenia i operacje na plikach. F1 podaje dostępne skróty. Ctrl+Enter przechodzi do folderu. W obserwowanych folderach Delete ukrywa wpis historii",
            PanelAction::FolderSync => folder_sync::HELP,
            PanelAction::Properties => "Pokaż właściwości pliku, folderu lub dysku",
            PanelAction::FileDetails if self.panels[panel_index].selected_entry().is_some_and(|entry| {
                file_details::can_inspect_folder(entry, &self.panels[panel_index].location)
            }) => file_details::folder_help(self.view_options),
            PanelAction::FileDetails => "Odczytaj dostępne szczegóły pliku wybrane na karcie Odczyt. Możesz wybrać między innymi czas trwania, bitrate, rozmiar, znaki ze spacjami i wyrazy w dokumentach, wymiary obrazu lub podpis lokalnego EXE",
            PanelAction::FileDates => "Odczytaj daty modyfikacji i utworzenia wskazanego pliku lub folderu, gdy są dostępne",
            PanelAction::CreateArchive => "Spakuj wybrane pliki lub foldery. W oknie wybierz format, nazwę i kompresję. Fokus pozostaje w panelu źródłowym",
            PanelAction::ExtractArchive => "Wypakuj archiwum lub zaznaczone pozycje z archiwum do lokalnego folderu drugiego panelu. Fokus zostaje w panelu źródłowym",
        }
    }

    pub(super) fn action_unavailable(
        &self,
        panel_index: usize,
        action: PanelAction,
    ) -> Option<&'static str> {
        if action == PanelAction::MediaUpdate {
            return media_update::unavailable();
        }
        if action == PanelAction::FolderSync {
            return self.sync_unavailable();
        }
        let panel = &self.panels[panel_index];
        let other = &self.panels[1 - panel_index];
        if matches!(panel.location, PanelLocation::Media(_)) {
            return downloads::unavailable(panel, other, action);
        }
        let targets = || self.has_targets(panel_index);
        let entry = panel.selected_entry();
        let has_item = || entry.is_some_and(|entry| entry.is_operable());
        let has_rows = || panel.visible_entries().any(|entry| entry.is_markable());
        let writable = writable_directory(&panel.location);
        let archive = matches!(panel.location, PanelLocation::Archive(_));
        if action == PanelAction::Copy && matches!(other.location, PanelLocation::Partition(_))
            && matches!(panel.location, PanelLocation::Filesystem(_)) {
            if !other.partition_writable() { return Some("Partycja docelowa jest tylko do odczytu"); }
            return (!targets()).then_some("Wybierz plik lub katalog do skopiowania");
        }
        if matches!(panel.location, PanelLocation::Partition(_)) {
            match action {
                PanelAction::ExitSearch => return None,
                PanelAction::NewFolder | PanelAction::ClipboardPaste =>
                    return (!panel.partition_writable()).then_some("Ten katalog jest tylko do odczytu lub trwa ładowanie"),
                PanelAction::Copy | PanelAction::ClipboardCopy => {
                    if panel.only_hidden_marks() { return Some(panel_filter::HIDDEN_MARKS_MESSAGE); }
                    if panel.marked.is_empty() && !has_item() { return Some("Wybierz plik lub katalog"); }
                    return (action == PanelAction::Copy && !writable_directory(&other.location) && !other.partition_writable())
                        .then_some("Drugi panel musi wskazywać dostępny cel");
                }
                PanelAction::ClipboardCut | PanelAction::Delete | PanelAction::DeletePermanently
                | PanelAction::Rename | PanelAction::Move =>
                    return Some("Do tej operacji otwórz literę dysku zamontowaną przez sterownik"),
                _ => {}
            }
        }
        // The location behind the results is only the first searched folder.
        if panel.is_search_active()
            && matches!(action, PanelAction::ClipboardPaste | PanelAction::NewFolder | PanelAction::NewTextFile)
        {
            return Some(SEARCH_RESULTS_ARE_NO_FOLDER);
        }
        if matches!(
            action,
            PanelAction::Copy
                | PanelAction::Move
                | PanelAction::CopyToFolder
                | PanelAction::CopyToCloud(_)
                | PanelAction::MoveToCloud(_)
                | PanelAction::MoveToFolder
                | PanelAction::CreateArchive
                | PanelAction::ExtractArchive
                | PanelAction::ClipboardCopy
                | PanelAction::ClipboardCut
                | PanelAction::Delete
                | PanelAction::DeletePermanently
                | PanelAction::CopyPath
                | PanelAction::SystemContextMenu
                | PanelAction::RevealInExplorer
                | PanelAction::CloudLinks
                | PanelAction::CloudWindowsMenu(_)
                | PanelAction::Properties
                | PanelAction::EditFile
                | PanelAction::QuickFileApplication
                | PanelAction::WindowsOpenWith
                | PanelAction::WindowsShare
        ) && panel.only_hidden_marks()
        {
            return Some(panel_filter::HIDDEN_MARKS_MESSAGE);
        }
        match action {
            PanelAction::CreateArchive if !matches!(panel.location, PanelLocation::Filesystem(_)) || !targets() => {
                Some("Wskaż lokalne pliki lub foldery do spakowania")
            }
            PanelAction::ExtractArchive if other.current_dir().is_none() => {
                Some("Drugi panel musi wskazywać lokalny folder")
            }
            PanelAction::ExtractArchive if !self.archive_extract_destination(panel_index, ExtractMode::OtherPanel)
                .is_ok_and(|_| self.has_archive_to_extract(panel_index)) => {
                Some("Wskaż lokalne archiwum lub pozycje wewnątrz archiwum")
            }
            PanelAction::CreateArchive | PanelAction::ExtractArchive if seven_zip_executable().is_err() => {
                Some("Polecenie wymaga 7-Zip")
            }
            PanelAction::FileDetails if !entry.is_some_and(|entry| {
                entry.kind == EntryKind::File || file_details::can_inspect_folder(entry, &panel.location)
            }) => {
                Some("Wskaż plik lub folder dostępny dla Windows")
            }
            PanelAction::FileDates if !entry.is_some_and(PanelEntry::is_operable) => {
                Some("Wskaż plik lub folder")
            }
            PanelAction::HistoryBack if panel.loading || !panel.history.can_step(false) => {
                Some("Brak poprzedniej lokalizacji do wybrania")
            }
            PanelAction::HistoryForward if panel.loading || !panel.history.can_step(true) => {
                Some("Brak następnej lokalizacji do wybrania")
            }
            PanelAction::Properties
                if archive
                    || self.remote_location_for_panel(panel_index).is_some()
                    || self.properties_target(panel_index).is_err() =>
            {
                Some("Wybierz jeden lokalny plik, folder lub dysk")
            }
            PanelAction::FavoriteSlot(digit)
                if self.settings.favorites.assigned_to(digit).is_none() =>
            {
                Some("Ten klawisz jest jeszcze wolny")
            }
            PanelAction::FavoriteSlot(digit)
                if self
                    .settings
                    .favorites
                    .assigned_to(digit)
                    .is_some_and(|favorite| !self.favorite_profile_available(favorite)) =>
            {
                Some("Połączenie sieciowe ulubionej pozycji jest niedostępne")
            }
            PanelAction::ToggleFavorite | PanelAction::AssignFavoriteSlot(_)
                if !self.can_add_favorite(panel_index) =>
            {
                Some("Wskaż plik lub folder lokalny albo z zapisanego połączenia")
            }
            PanelAction::Open
                if entry.is_none_or(|entry| {
                    matches!(
                        entry.kind,
                        EntryKind::Loading | EntryKind::SearchLoading | EntryKind::SearchEmpty | EntryKind::EmptyFolder
                    )
                }) =>
            {
                Some("Brak pozycji do otwarcia")
            }
            PanelAction::Open
                if entry.is_some_and(|entry| match &panel.location {
                    PanelLocation::Archive(_) => matches!(entry.kind, EntryKind::Directory | EntryKind::File),
                    PanelLocation::Remote(_) => false,
                    _ => entry.kind == EntryKind::File
                        && entry.path.as_deref().is_some_and(enter_opens_archive)
                        && !entry.link_target.as_deref().is_some_and(Path::exists),
                }) && seven_zip_executable().is_err() =>
            {
                Some(ARCHIVE_REQUIRES_7ZIP)
            }
            PanelAction::Refresh | PanelAction::FilePreview | PanelAction::EditFile
            | PanelAction::FileApplications | PanelAction::QuickFileApplication
                if archive && seven_zip_executable().is_err() =>
            {
                Some(ARCHIVE_REQUIRES_7ZIP)
            }
            PanelAction::Sort(_) if !panel.location.can_sort() => Some("Otwórz folder, wyniki wyszukiwania lub archiwum, aby sortować listę"),
            PanelAction::UndoFileOperation => self.file_undo.unavailable(),
            PanelAction::GoToCloud(provider) | PanelAction::CopyToCloud(provider) | PanelAction::MoveToCloud(provider)
                if !self.cloud_folders.available(provider) => {
                Some("Brak lokalnego folderu tej chmury. W Nawigacji wybierz „Przypisz folder chmury”")
            }
            PanelAction::CloudWindowsMenu(provider) if self.selection_cloud_provider(panel_index) != Some(provider) => {
                Some(provider.windows_selection_required())
            }
            PanelAction::CloudLinks if self.cloud_link_provider(panel_index).is_none() => {
                Some("Wskaż jeden plik lub folder na rozpoznanym dysku chmurowym")
            }
            PanelAction::RevealInExplorer => self.explorer_selection_unavailable(panel_index),
            PanelAction::NewFolder if let PanelLocation::Archive(archive) = &panel.location => {
                archive_folder_unavailable(archive)
            }
            PanelAction::NewFolder if !writable => Some("Wybierz folder z możliwością zapisu"),
            PanelAction::Rename if entry.is_some_and(|entry| entry.network_resource.is_some()) => {
                Some("Aby zmienić to połączenie, wybierz w menu kontekstowym „Edytuj połączenie sieciowe”")
            }
            PanelAction::Delete | PanelAction::DeletePermanently
                if entry.is_some_and(|entry| entry.network_resource.is_some()) =>
            {
                Some("Aby usunąć to połączenie, wybierz w menu kontekstowym „Usuń połączenie sieciowe”")
            }
            PanelAction::Rename if !has_item() || read_only_remote(&panel.location) => {
                Some("Wybierz plik lub folder, którego nazwę można zmienić")
            }
            PanelAction::Rename if let PanelLocation::Archive(archive) = &panel.location => archive_folder_unavailable(archive),
            PanelAction::Delete | PanelAction::DeletePermanently if !targets() || read_only_remote(&panel.location) => {
                Some("Brak pozycji dostępnych do usunięcia")
            }
            PanelAction::DeletePermanently if let PanelLocation::Archive(archive) = &panel.location => archive_folder_unavailable(archive),
            PanelAction::Delete if !self.recycle_selection_available(panel_index) => {
                Some("Kosz Windows jest niedostępny dla tego wyboru. Możesz użyć polecenia Usuń trwale")
            }
            PanelAction::ClipboardCopy if archive && targets() => {
                Some("Schowek nie działa w archiwum. Polecenie „Kopiuj” wypakowuje do drugiego panelu")
            }
            PanelAction::ClipboardCut if targets() && let PanelLocation::Archive(archive) = &panel.location => {
                archive_folder_unavailable(archive)
                    .or(Some("Schowek nie działa w archiwum. Polecenie „Przenieś” przenosi do drugiego panelu"))
            }
            PanelAction::ClipboardPaste if let PanelLocation::Archive(archive) = &panel.location => {
                archive_folder_unavailable(archive)
                    .or(Some("Schowek nie działa w archiwum. Aby dodać pliki, użyj polecenia „Kopiuj” w drugim panelu"))
            }
            PanelAction::ClipboardCopy if !targets() => {
                Some("Brak pozycji dostępnych do skopiowania do schowka")
            }
            PanelAction::ClipboardCut
                if !targets() || read_only_remote(&panel.location) =>
            {
                Some("Brak pozycji dostępnych do wycięcia")
            }
            PanelAction::ClipboardPaste if !writable => {
                Some("Wybierz folder docelowy z możliwością zapisu")
            }
            PanelAction::ClipboardPaste | PanelAction::PasteToFolder
                if !unsafe { self.clipboard_has_files() } =>
            {
                Some("Schowek nie zawiera plików ani katalogów")
            }
            PanelAction::CopyToFolder | PanelAction::CopyToCloud(_) | PanelAction::MoveToCloud(_) | PanelAction::MoveToFolder
                if archive || !targets() => {
                Some("Wybierz pliki lub foldery dostępne do transferu")
            }
            PanelAction::MoveToFolder | PanelAction::MoveToCloud(_) if read_only_remote(&panel.location) => {
                Some("Z tej lokalizacji można kopiować dostępne pliki")
            }
            PanelAction::Copy | PanelAction::Move => {
                if !targets() {
                    Some("Wybierz pliki lub foldery do przeniesienia albo skopiowania")
                } else if (archive || matches!(other.location, PanelLocation::Archive(_)))
                    && seven_zip_executable().is_err()
                {
                    Some(ARCHIVE_REQUIRES_7ZIP)
                } else if action == PanelAction::Move && read_only_remote(&panel.location) {
                    Some("Z tej lokalizacji można kopiować dostępne pliki")
                } else if action == PanelAction::Move && let PanelLocation::Archive(source) = &panel.location
                    && !archive_can_be_updated(source)
                {
                    Some("Archiwum źródłowe jest tylko do odczytu")
                } else if archive && other.current_dir().is_none() {
                    Some("Drugi panel musi wskazywać lokalny folder")
                } else if let PanelLocation::Archive(archive) = &other.location
                    && !archive_can_be_updated(archive)
                {
                    Some("Archiwum w drugim panelu jest tylko do odczytu")
                } else if !writable_directory(&other.location)
                    && !(matches!(other.location, PanelLocation::Archive(_))
                        && panel.current_dir().is_some())
                {
                    Some("Drugi panel musi wskazywać dostępny cel")
                } else {
                    None
                }
            }
            PanelAction::ExitSearch if !panel.is_search_active() => {
                Some("Ten panel nie pokazuje wyników wyszukiwania")
            }
            PanelAction::QuickFilterSlot(digit) => self.quick_filter_unavailable(panel_index, digit),
            PanelAction::ClearPanelFilter if !panel.filter.field_visible() => Some("W tym panelu nie ma filtru do wyczyszczenia"),
            PanelAction::ReadContainingFolder if !panel.selected_entry().is_some_and(|entry| {
                entry.kind == EntryKind::File && entry.path.as_deref().and_then(Path::parent).is_some()
            }) => Some("Najpierw wybierz plik"),
            PanelAction::ShowResultFolder if !panel.is_search_active() || !panel.selected_entry().is_some_and(|entry| {
                matches!(entry.kind, EntryKind::File | EntryKind::Directory) && entry.path.as_deref().and_then(Path::parent).is_some()
            }) => Some("Najpierw wybierz wynik wyszukiwania"),
            PanelAction::SelectFirst | PanelAction::SelectLast | PanelAction::SelectPage(_)
                if panel.filter.len(panel.entries.len()) == 0 => {
                Some("Lista jest pusta")
            }
            PanelAction::PreviousSameExtension | PanelAction::NextSameExtension
                if !panel.selected_entry().is_some_and(|entry| entry.kind == EntryKind::File) => {
                Some("Najpierw ustaw fokus na pliku")
            }
            PanelAction::ToggleMark if !has_item() => Some("Wybierz element do zaznaczenia"),
            PanelAction::ExtendSelection(forward) | PanelAction::ExtendToEdge(forward)
                if panel.adjacent_selection_row(forward).is_none() => {
                Some(if forward { "To ostatni wiersz listy" } else { "To pierwszy wiersz listy" })
            }
            PanelAction::MarkAll
            | PanelAction::InvertMarks
            | PanelAction::MarkByName
            | PanelAction::MarkByExtension
                if !has_rows() =>
            {
                Some("Brak pozycji do zaznaczenia")
            }
            PanelAction::JumpMarked(_) | PanelAction::UnmarkAll if panel.marked.is_empty() => Some("Brak zaznaczonych pozycji"),
            PanelAction::UnmarkAll if panel.only_hidden_marks() => {
                Some("Brak widocznych zaznaczeń. Wyczyść filtr, aby je zobaczyć")
            }
            PanelAction::FilePreview => self.file_preview_unavailable(panel_index),
            PanelAction::BackgroundAudio(index) if !self.media_preview.as_ref().is_some_and(|preview| preview.background_action_available(index)) => {
                Some("Polecenie jest dostępne podczas obsługiwanego odtwarzania w tle")
            }
            PanelAction::ConvertDocument => self.panel_conversion_unavailable(panel_index),
            PanelAction::DeferFiles => self.deferred_panel_sources(panel_index).err(),
            PanelAction::WindowsOpenWith if self.windows_open_with.is_some() => {
                Some(WINDOWS_OPEN_WITH_IN_PROGRESS)
            }
            PanelAction::WindowsOpenWith | PanelAction::WindowsShare
                if !windows_actions::system_dialog_desktop_available() =>
            {
                Some("To okno systemu Windows jest dostępne na aktywnym pulpicie")
            }
            PanelAction::FileApplications if self.application_file_path(panel_index, file_apps::Purpose::Once).is_none() => {
                Some(if archive { "Ustaw fokus na pliku w archiwum" } else { file_apps::FOCUSED_FILE_REQUIRED })
            }
            PanelAction::EditFile | PanelAction::QuickFileApplication
                if self.application_file_path(panel_index, file_apps::Purpose::Editor).is_none() =>
            {
                Some(if archive { "Wybierz jeden plik w archiwum" } else { file_apps::SINGLE_FILE_REQUIRED })
            }
            PanelAction::WindowsOpenWith | PanelAction::WindowsShare
                if self.windows_file(panel_index).is_none() =>
            {
                Some(file_apps::WINDOWS_FILE_REQUIRED)
            }
            PanelAction::NewTextFile if self.new_file_directory(panel_index).is_none() => {
                Some("Wybierz lokalny folder z możliwością zapisu")
            }
            PanelAction::SystemContextMenu
                if self.shared_folder_targets(panel_index).is_none() =>
            {
                Some(
                    "Wybierz plik lub folder dostępny dla Windows albo kilka pozycji z tego samego katalogu",
                )
            }
            PanelAction::CopyPath if self.windows_target_paths(panel_index).is_none() => {
                Some("Wybierz pliki lub foldery dostępne dla Windows")
            }
            PanelAction::MediaPreview
                if !self
                    .media_preview
                    .as_ref()
                    .is_some_and(|preview| preview.enabled)
                    && (self.media_preview.is_none()
                        || !entry.is_some_and(|entry| Self::media_preview_source(&panel.location, entry).is_ok())) =>
            {
                Some("Wybierz obsługiwany plik multimedialny")
            }
            PanelAction::MediaPreview if archive
                && !self.media_preview.as_ref().is_some_and(|preview| preview.enabled)
                && seven_zip_executable().is_err() =>
            {
                Some(ARCHIVE_REQUIRES_7ZIP)
            }
            _ => None,
        }
    }

    pub(super) fn unavailable_action_message(
        &self,
        panel_index: usize,
        action: PanelAction,
    ) -> Option<Cow<'static, str>> {
        let reason = self.action_unavailable(panel_index, action)?;
        if reason == SEARCH_RESULTS_ARE_NO_FOLDER {
            let show = PanelAction::ShowResultFolder;
            let keys = self.command_keys(panel_index, show);
            return Some(if keys.is_empty() || self.action_unavailable(panel_index, show).is_some() {
                Cow::Borrowed(reason)
            } else {
                Cow::Owned(format!("{reason}. {keys} przechodzi do folderu wskazanego wyniku"))
            });
        }
        let file_apps = PanelAction::FileApplications;
        if reason != WINDOWS_OPEN_WITH_IN_PROGRESS
            || self.action_unavailable(panel_index, file_apps).is_some()
        {
            return Some(Cow::Borrowed(reason));
        }
        let keys = self.settings.keyboard_shortcuts.labels(file_apps);
        let hint = if !keys.is_empty() {
            format!("Lista Amiga FM jest dostępna pod {keys}")
        } else if let Some(name) = panel_commands::menu_name_for_action(file_apps) {
            format!("W menu lub palecie wybierz „{name}”")
        } else {
            return Some(Cow::Borrowed(reason));
        };
        Some(Cow::Owned(format!("{reason}. {hint}")))
    }

    unsafe fn clipboard_has_files(&self) -> bool {
        let sequence = GetClipboardSequenceNumber();
        self.clipboard.as_ref().is_some_and(|clipboard| {
            clipboard.clipboard_sequence == sequence && !clipboard.entries.is_empty()
        }) || clipboard_files::has_file_paths()
    }

    pub(super) fn menu_command_available(&self, panel_index: usize, id: u16) -> bool {
        if let Some(action) = panel_commands::action_for_menu_id(id) {
            return self.action_unavailable(panel_index, action).is_none();
        }
        let panel = &self.panels[panel_index];
        if matches!(panel.location, PanelLocation::Media(_))
            && matches!(id, IDM_PROPERTIES | IDM_PERMISSIONS | IDM_ADMIN_PROGRAM | IDM_TERMINAL
                | IDM_CHECKSUM_CREATE | IDM_CHECKSUM_VERIFY | IDM_ADD_TO_FAVORITES
                | IDM_EXTRACT_HERE | IDM_EXTRACT_TO_FOLDER | IDM_JOIN_SPLIT_ARCHIVE) {
            return false;
        }
        if id == IDM_FOLDERS_FIRST || SortBy::from_direction_menu_id(id).is_some() {
            return panel.location.can_sort();
        }
        let archive = matches!(panel.location, PanelLocation::Archive(_));
        let local = self.remote_location_for_panel(panel_index).is_none() && !archive;
        let available = |action| self.action_unavailable(panel_index, action).is_none();
        match id {
            IDM_SAVED_SEARCHES => true,
            IDM_SAVE_SEARCH => panel.is_search_active(),
            IDM_SEARCH_DETAILS => panel.is_search_active() && !panel.loading,
            IDM_ADD_CURRENT_FOLDER => !panel.is_search_active() && self.can_favorite_current_folder(panel_index),
            IDM_ADMIN_APP => !admin_launch::elevated(),
            IDM_ADMIN_PROGRAM => self.admin_program(panel_index).is_some(),
            IDM_TERMINAL => self.terminal_command(panel_index).is_some(),
            IDM_PROPERTIES => local && self.properties_target(panel_index).is_ok(),
            IDM_PERMISSIONS => {
                if local {
                    self.current_single_target(panel_index).is_ok()
                } else {
                    self.remote_location_for_panel(panel_index)
                        .is_some_and(|remote| remote.resource.protocol == NetworkProtocol::Sftp)
                        && self.has_targets(panel_index)
                }
            }
            IDM_ADD_TO_FAVORITES => {
                (local || self.can_favorite_current_folder(panel_index))
                    && self.target_paths(panel_index).is_ok_and(|paths| paths.take(2).count() > 1)
            }
            IDM_EDIT_NETWORK_CONNECTION | IDM_REMOVE_NETWORK_CONNECTION => {
                self.selected_network_resource(panel_index).is_some()
            }
            IDM_UNMARK_ALL => available(PanelAction::UnmarkAll),
            IDM_INVERT_MARKS => available(PanelAction::InvertMarks),
            IDM_MARK_NAME => available(PanelAction::MarkByName),
            IDM_MARK_EXTENSION => available(PanelAction::MarkByExtension),
            IDM_EXTRACT_HERE | IDM_EXTRACT_TO_FOLDER => {
                let mode = if id == IDM_EXTRACT_HERE { ExtractMode::Here } else { ExtractMode::NamedFolder };
                seven_zip_executable().is_ok()
                    && self
                        .archive_extract_destination(panel_index, mode)
                        .is_ok_and(|_| self.has_archive_to_extract(panel_index))
            }
            IDM_CHECKSUM_CREATE => {
                panel.current_dir().is_some() && self.has_targets(panel_index)
            }
            IDM_CHECKSUM_VERIFY => {
                // Search results do not list the whole folder, so there the command itself looks for the file.
                panel.current_dir().is_some() && self.current_single_target(panel_index).is_ok_and(|path| {
                    let sums = format!("{}.sha256", display_name(&path)).to_lowercase();
                    is_sha256_checksum_path(&path) || panel.is_search_active()
                        || panel.entries.iter().any(|entry| entry.name.to_lowercase() == sums)
                })
            }
            IDM_JOIN_SPLIT_ARCHIVE => {
                self.has_split_archive_parts(panel_index)
            }
            _ => true,
        }
    }

    pub(super) unsafe fn refresh_cloud_folders_for_menu(&mut self, menu: HMENU) {
        if (0..GetMenuItemCount(menu)).any(|position| {
            let id = GetMenuItemID(menu, position);
            id == u32::from(IDM_GO_TO_ONEDRIVE) || id == u32::from(IDM_CLOUD_LINKS)
        }) {
            self.refresh_cloud_folders();
        }
    }

    pub(super) unsafe fn refresh_command_menu(&self, menu: HMENU) {
        let count = GetMenuItemCount(menu).max(0) as u32;
        for position in 0..count {
            let submenu = GetSubMenu(menu, position as i32);
            if !submenu.is_null() {
                self.refresh_command_menu(submenu);
                continue;
            }
            let id = GetMenuItemID(menu, position as i32);
            if let Ok(id) = u16::try_from(id)
                && id != 0
            {
                let enabled = self.menu_command_available(self.active_panel, id);
                EnableMenuItem(
                    menu,
                    u32::from(id),
                    MF_BYCOMMAND | if enabled { MF_ENABLED } else { MF_GRAYED },
                );
                if matches!(id, IDM_QUICK_FILE_APP | IDM_DELETE_PERMANENTLY | IDM_MOVE_TO_FOLDER | IDM_PASTE_TO_FOLDER) {
                    self.refresh_context_command_caption(menu, self.active_panel, id);
                }
            }
        }
    }

    // The menu bar shows every command, but a context menu only lists what can be
    // done here. Otherwise extracting is read out on a document and most of the
    // menu on a drive is dead.
    pub(super) unsafe fn remove_unavailable_commands(&self, menu: HMENU, panel_index: usize) {
        use windows_sys::Win32::UI::WindowsAndMessaging::DeleteMenu;
        // Going from the end, a separator stays only between two kept groups.
        let mut follows_command = false;
        for position in (0..GetMenuItemCount(menu).max(0)).rev() {
            let submenu = GetSubMenu(menu, position);
            let id = GetMenuItemID(menu, position);
            let keep = if !submenu.is_null() {
                self.remove_unavailable_commands(submenu, panel_index);
                GetMenuItemCount(submenu) > 0
            } else if id == 0 {
                std::mem::take(&mut follows_command)
            } else {
                u16::try_from(id).is_ok_and(|id| self.menu_command_available(panel_index, id))
            };
            if !keep {
                DeleteMenu(menu, position as u32, MF_BYPOSITION);
            } else if id != 0 {
                follows_command = true;
            }
        }
        if GetMenuItemCount(menu) > 0 && GetSubMenu(menu, 0).is_null() && GetMenuItemID(menu, 0) == 0 {
            DeleteMenu(menu, 0, MF_BYPOSITION);
        }
    }

    pub(super) fn toggle_keyboard_help(&mut self) {
        self.panels[self.active_panel].name_jump.reset();
        self.keyboard_help = !self.keyboard_help;
        unsafe {
            CheckMenuItem(
                GetMenu(self.hwnd),
                u32::from(IDM_KEYBOARD_HELP),
                MF_BYCOMMAND
                    | if self.keyboard_help {
                        MF_CHECKED
                    } else {
                        MF_UNCHECKED
                    },
            );
        }
        let message = if self.keyboard_help {
            let keys = self
                .settings
                .keyboard_shortcuts
                .labels(PanelAction::ToggleKeyboardHelp);
            let exit = if keys.is_empty() {
                "Escape".to_string()
            } else {
                format!("{keys} lub Escape")
            };
            format!(
                "Pomoc klawiaturowa włączona. Naciśnij skrót, aby poznać jego działanie. {exit} wyłącza pomoc."
            )
        } else {
            "Pomoc klawiaturowa wyłączona".to_string()
        };
        self.notify(message);
    }

    pub(super) fn handle_keyboard_help_key(
        &mut self,
        key: u16,
        modifiers: Modifiers,
        repeated: bool,
    ) -> bool {
        let binding = self.contextual_binding(
            self.active_panel,
            KeyChord::new(key, modifiers),
            self.shortcut_action(key, modifiers),
        );
        if binding == Some(PanelAction::ToggleKeyboardHelp)
            || (self.keyboard_help && key == VK_ESCAPE && modifiers == Modifiers::NONE)
        {
            if !repeated {
                self.toggle_keyboard_help();
            }
            return true;
        }
        if !self.keyboard_help {
            return false;
        }
        if repeated
            || matches!(
                key,
                VK_CONTROL
                    | VK_MENU
                    | VK_SHIFT
                    | VK_LCONTROL
                    | VK_RCONTROL
                    | VK_LMENU
                    | VK_RMENU
                    | VK_LSHIFT
                    | VK_RSHIFT
            )
        {
            return true;
        }
        if let Some(action) = binding {
            if matches!(action, PanelAction::GoToCloud(_) | PanelAction::CopyToCloud(_) | PanelAction::MoveToCloud(_) | PanelAction::CloudWindowsMenu(_) | PanelAction::CloudLinks) {
                self.refresh_cloud_folders();
            }
            let label = shortcut_bindings::KeyChord::new(key, modifiers)
                .label()
                .unwrap_or_default();
            let description = self.command_surface_description(self.active_panel, action);
            let message = if let Some(reason) =
                self.unavailable_action_message(self.active_panel, action)
            {
                format!("{label}, {description}. {reason}")
            } else {
                format!("{label}, {description}")
            };
            self.notify(message);
        } else {
            self.notify(
                native_key_help(key, modifiers).unwrap_or("Skrót bez przypisanego polecenia"),
            );
        }
        true
    }

    pub(super) unsafe fn show_picker(&mut self, panel_index: usize, mode: Mode) {
        self.refresh_cloud_folders();
        let mut entries = Vec::new();
        if mode == Mode::Palette {
            let mut seen = HashSet::new();
            self.collect_menu_commands(
                GetMenu(self.hwnd),
                panel_index,
                &mut seen,
                &mut entries,
            );
            let context = self.create_panel_context_menu(panel_index);
            self.collect_menu_commands(context, panel_index, &mut seen, &mut entries);
            DestroyMenu(context);
            // A command already coming from a menu keeps a single entry in the palette.
            for action in shortcut_bindings::actions() {
                let target = Target::Panel(action);
                if panel_commands::menu_id_for_action(action).is_none()
                    && self.action_unavailable(panel_index, action).is_none()
                    && !entries.iter().any(|entry| entry.target == target)
                {
                    let keys = self
                        .contextual_bindings(panel_index)
                        .filter_map(|(candidate, key)| (candidate == action).then_some(key))
                        .collect::<Vec<_>>()
                        .join(", ");
                    let name = self.command_surface_description(panel_index, action);
                    entries.push(Entry {
                        search_name: None,
                        target,
                        label: if keys.is_empty() {
                            name.into_owned()
                        } else {
                            format!("{keys} – {name}")
                        },
                    });
                }
            }
        } else {
            entries.extend(self.shortcut_help_entries(panel_index));
            for (menu, id) in [("Menu Nawigacja", IDM_CONFIGURE_CLOUD_FOLDERS), ("Menu Plik", IDM_REVEAL_IN_EXPLORER), ("Menu Plik", IDM_FOLDER_SYNC)]
                .into_iter()
                .chain(panel_commands::CLOUD_FOLDERS.iter().map(|command| ("Menu Nawigacja", command.menu_id)))
                .chain(panel_commands::cloud_context_commands().map(|command| ("Menu kontekstowe", command.menu_id)))
            {
                let Some(action) = panel_commands::action_for_menu_id(id) else { continue };
                if self.menu_command_available(panel_index, id) && self.settings.keyboard_shortcuts.chords(action).is_empty() {
                    entries.push(Entry {
                        search_name: None,
                        target: Target::Menu(0),
                        label: format!("{menu} – {}. {}", panel_commands::menu_name_for_action(action).unwrap_or_default(), self.description_for_panel(panel_index, action)),
                    });
                }
            }
            entries.extend(LOCAL_FILE_COMMANDS.iter().chain(ARCHIVE_MENU_COMMANDS).chain(wide_search::MENU_COMMANDS).chain(SETTINGS_FILE_COMMANDS).filter_map(|&(id, _, _)| {
                self.local_file_command_help(panel_index, id)
            }));
            for line in NATIVE_HELP {
                entries.push(Entry {
                    search_name: None,
                    target: Target::Menu(0),
                    label: line.to_string(),
                });
            }
        }
        entries.sort_by_cached_key(|entry| entry.label.to_lowercase());
        let result = if mode == Mode::Palette {
            command_picker::show_palette(self.hwnd, &entries, &self.nvda, |target| {
                self.palette_description(panel_index, target)
            })
        } else {
            command_picker::show(self.hwnd, mode, &entries, &self.nvda)
        };
        match result {
            Ok(Some(Target::Panel(action))) => self.handle_panel_action(panel_index, action),
            Ok(Some(Target::Menu(id))) if self.menu_command_available(panel_index, id) => {
                self.activate_panel(panel_index, false);
                self.handle_command(WPARAM::from(id), 0);
            }
            Ok(Some(_)) => self.notify("Polecenie nie jest już dostępne"),
            Ok(None) => {}
            Err(error) => self.report_error(error),
        }
    }

    pub(super) unsafe fn create_panel_context_menu(&self, panel_index: usize) -> HMENU {
        let windows = self.selection_cloud_provider(panel_index).and_then(|provider| {
            panel_commands::CLOUD_WINDOWS_COMMANDS.iter().find(|command| command.action == PanelAction::CloudWindowsMenu(provider))
        });
        let menu = create_context_popup_menu(
            self.terminal_command(panel_index).is_some(),
            &self.settings.keyboard_shortcuts,
            panel_commands::CLOUD_COPY_COMMANDS.iter()
                .filter(|command| self.menu_command_available(panel_index, command.menu_id)),
            panel_commands::CLOUD_MOVE_COMMANDS.iter()
                .filter(|command| self.menu_command_available(panel_index, command.menu_id)),
            windows,
            self.cloud_link_provider(panel_index).is_some(),
            self.menu_command_available(panel_index, IDM_ADD_TO_FAVORITES),
        );
        if self.admin_program(panel_index).is_some() {
            windows_sys::Win32::UI::WindowsAndMessaging::InsertMenuW(menu, 0,
                windows_sys::Win32::UI::WindowsAndMessaging::MF_BYPOSITION | MF_STRING,
                IDM_ADMIN_PROGRAM as usize, wide("Uruchom jako administrator").as_ptr());
        }
        for id in [IDM_MOVE_TO_FOLDER, IDM_PASTE_TO_FOLDER] {
            self.refresh_context_command_caption(menu, panel_index, id);
        }
        if matches!(self.panels[panel_index].location, PanelLocation::Archive(_)) {
            use windows_sys::Win32::UI::WindowsAndMessaging::DeleteMenu;
            DeleteMenu(menu, u32::from(IDM_DELETE), MF_BYCOMMAND);
            self.refresh_context_command_caption(menu, panel_index, IDM_DELETE_PERMANENTLY);
        }
        menu
    }

    fn palette_description(&self, panel_index: usize, target: Target) -> Option<&'static str> {
        if let Target::Menu(id) = target
            && let Some(&(_, _, description)) = LOCAL_FILE_COMMANDS.iter().chain(ARCHIVE_MENU_COMMANDS).chain(wide_search::MENU_COMMANDS).chain(SETTINGS_FILE_COMMANDS).find(|entry| entry.0 == id)
        {
            return self
                .menu_command_available(panel_index, id)
                .then_some(description);
        }
        let action = match target {
            Target::Panel(action) => Some(action),
            Target::Menu(id) => panel_commands::action_for_menu_id(id),
            _ => None,
        }?;
        Some(self.description_for_panel(panel_index, action))
    }

    fn local_file_command_help(&self, panel_index: usize, id: u16) -> Option<Entry> {
        let &(_, name, _) = LOCAL_FILE_COMMANDS.iter().chain(ARCHIVE_MENU_COMMANDS).chain(wide_search::MENU_COMMANDS).chain(SETTINGS_FILE_COMMANDS).find(|entry| entry.0 == id)?;
        let description = self.palette_description(panel_index, Target::Menu(id))?;
        Some(Entry {
            search_name: None,
            target: Target::Menu(0),
            label: format!("{name} – {description}"),
        })
    }

    fn shortcut_help_entries(&self, panel_index: usize) -> impl Iterator<Item = Entry> + '_ {
        self.contextual_bindings(panel_index)
            .filter_map(move |(action, shortcut)| {
                self.action_unavailable(panel_index, action)
                    .is_none()
                    .then(|| Entry {
                        search_name: None,
                        target: Target::Panel(action),
                        label: format!(
                            "{shortcut} – {}",
                            self.command_surface_description(panel_index, action)
                        ),
                    })
            })
    }

    fn command_surface_description(&self, panel_index: usize, action: PanelAction) -> Cow<'_, str> {
        if let PanelAction::QuickFilterSlot(digit) = action
            && let Some(label) = self.settings.quick_filters.label(digit)
        {
            return Cow::Owned(format!("Zastosuj filtr „{label}”"));
        }
        if matches!(action, PanelAction::MoveToCloud(_) | PanelAction::CloudWindowsMenu(_) | PanelAction::CloudLinks)
            && let Some(name) = panel_commands::menu_name_for_action(action)
        {
            return Cow::Owned(format!("{name}. {}", self.description_for_panel(panel_index, action)));
        }
        Cow::Borrowed(self.description_for_panel(panel_index, action))
    }

    fn command_keys(&self, panel_index: usize, action: PanelAction) -> String {
        if matches!(action, PanelAction::FileApplications | PanelAction::ShowResultFolder | PanelAction::QuickFileApplication
            | PanelAction::MoveToFolder | PanelAction::PasteToFolder)
            || (action == PanelAction::DeletePermanently && matches!(self.panels[panel_index].location, PanelLocation::Archive(_)))
        {
            self.contextual_bindings(panel_index)
                .filter_map(|(candidate, key)| (candidate == action).then_some(key))
                .collect::<Vec<_>>().join(", ")
        } else {
            self.settings.keyboard_shortcuts.labels(action)
        }
    }

    fn command_name(&self, panel_index: usize, action: PanelAction) -> Option<&'static str> {
        if action == PanelAction::DeletePermanently && matches!(self.panels[panel_index].location, PanelLocation::Archive(_)) {
            Some("Usuń z archiwum…")
        } else if action == PanelAction::PasteToFolder && self.clipboard.as_ref().is_some_and(|clipboard| {
            clipboard.operation == ClipboardOperation::Move
                && clipboard.clipboard_sequence == unsafe { GetClipboardSequenceNumber() }
        }) {
            Some("Przenieś wycięte pliki do folderu…")
        } else {
            panel_commands::menu_name_for_action(action)
        }
    }

    unsafe fn refresh_context_command_caption(&self, menu: HMENU, panel_index: usize, id: u16) {
        let Some(action) = panel_commands::action_for_menu_id(id) else { return; };
        let Some(name) = self.command_name(panel_index, action) else { return; };
        let keys = self.command_keys(panel_index, action);
        let caption = if keys.is_empty() { name.to_owned() } else { format!("{name}\t{keys}") };
        let mut caption = wide(&caption);
        let mut item: MENUITEMINFOW = std::mem::zeroed();
        item.cbSize = std::mem::size_of::<MENUITEMINFOW>() as u32;
        item.fMask = MIIM_STRING;
        item.dwTypeData = caption.as_mut_ptr();
        SetMenuItemInfoW(menu, u32::from(id), 0, &item);
    }

    unsafe fn collect_menu_commands(
        &self,
        menu: HMENU,
        panel_index: usize,
        seen: &mut HashSet<u16>,
        entries: &mut Vec<Entry>,
    ) {
        for position in 0..GetMenuItemCount(menu).max(0) as u32 {
            let mut buffer = [0u16; 256];
            let len = GetMenuStringW(
                menu,
                position,
                buffer.as_mut_ptr(),
                buffer.len() as i32,
                MF_BYPOSITION,
            );
            if len <= 0 {
                continue;
            }
            let caption = clean_caption(&String::from_utf16_lossy(&buffer[..len as usize]));
            let submenu = GetSubMenu(menu, position as i32);
            if !submenu.is_null() {
                self.collect_menu_commands(submenu, panel_index, seen, entries);
                continue;
            }
            let Ok(id) = u16::try_from(GetMenuItemID(menu, position as i32)) else {
                continue;
            };
            if id == 0
                || id == IDM_COMMAND_PALETTE
                || !self.menu_command_available(panel_index, id)
                || !seen.insert(id)
            {
                continue;
            }
            let label = if let Some(action) = panel_commands::action_for_menu_id(id) {
                let keys = self.command_keys(panel_index, action);
                let name = self.command_name(panel_index, action).unwrap_or(&caption);
                if keys.is_empty() {
                    name.to_string()
                } else {
                    format!("{name} – {keys}")
                }
            } else if let Some((by, descending)) = SortBy::from_direction_menu_id(id) {
                format!("{}, {}", by.command_name(), PanelSort::direction_label(descending).to_lowercase())
            } else {
                caption.replace('\t', " – ")
            };
            entries.push(Entry {
                search_name: None,
                target: Target::Menu(id),
                label,
            });
        }
    }
}

pub(super) fn clean_caption(caption: &str) -> String {
    let mut result = String::new();
    let mut chars = caption.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch != '&' || chars.next_if_eq(&'&').is_some() {
            result.push(ch);
        }
    }
    result
}

const NATIVE_HELP: &[&str] = &[
    "Strzałka w górę lub w dół – przejdź do poprzedniego lub następnego elementu",
    "Litery lub cyfry – wpisz początek nazwy lub inicjały. Fokus przechodzi po krótkiej pauzie",
    "Lewy Alt lub F10 – otwórz menu główne",
    "Alt+F4 – zamknij Amiga FM po potwierdzeniu",
    "Opcje, Ustawienia, Skróty klawiszowe – zmień przypisania",
];

fn native_key_help(key: u16, modifiers: Modifiers) -> Option<&'static str> {
    match (key, modifiers) {
        (VK_UP | VK_DOWN, Modifiers::NONE) => Some(NATIVE_HELP[0]),
        (VK_F10, Modifiers::NONE) => Some(NATIVE_HELP[2]),
        (
            VK_F4,
            Modifiers {
                alt: true,
                control: false,
                shift: false,
            },
        ) => Some(NATIVE_HELP[3]),
        (key, Modifiers::NONE | Modifiers::SHIFT)
            if u8::try_from(key).is_ok_and(|key| key.is_ascii_alphanumeric()) =>
        {
            Some(NATIVE_HELP[1])
        }
        _ => None,
    }
}

fn read_only_remote(location: &PanelLocation) -> bool {
    matches!(location, PanelLocation::Remote(remote) if !writable_remote_directory(remote))
}

pub(super) fn writable_remote_directory(remote: &RemoteLocation) -> bool {
    !matches!(remote.resource.protocol, NetworkProtocol::Http | NetworkProtocol::Https)
}

pub(super) fn writable_directory(location: &PanelLocation) -> bool {
    matches!(
        location,
        PanelLocation::Filesystem(_) | PanelLocation::Remote(_)
    ) && !read_only_remote(location)
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
        VK_F1, VK_F3, VK_F7, VK_F8, VK_F11, VK_OEM_COMMA, VK_RETURN,
    };

    #[test]
    fn menu_mnemonics_are_not_spoken_as_part_of_a_palette_label() {
        assert_eq!(clean_caption("&Plik"), "Plik");
        assert_eq!(clean_caption("2. &Anuluj"), "2. Anuluj");
        assert_eq!(clean_caption("A && B\tCtrl+A"), "A & B\tCtrl+A");
    }

    #[test]
    fn native_keys_do_not_claim_modified_variants() {
        assert_eq!(
            native_key_help(VK_DOWN, Modifiers::NONE),
            Some(NATIVE_HELP[0])
        );
        assert_eq!(native_key_help(VK_DOWN, Modifiers::CONTROL), None);
        assert_eq!(
            native_key_help(b'N' as u16, Modifiers::NONE),
            Some(NATIVE_HELP[1])
        );
    }

    #[test]
    fn clipboard_range_matches_targets_keyboard_and_command_descriptions() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.nvda = NvdaController::silent();
        let root = PathBuf::from(r"C:\Próba");
        let paths = ["A.txt", "B.txt", "C.txt", "D.txt"].map(|name| root.join(name));
        for index in 0..2 {
            let panel = &mut app.panels[index];
            panel.location = PanelLocation::Filesystem(root.clone());
            panel.entries = paths.iter().map(|path| {
                let mut file = PanelEntry::loading();
                file.path = Some(path.clone());
                file.kind = EntryKind::File;
                file
            }).collect();
            panel.filter.rebuild(&panel.entries);
            panel.selected = 0;
            unsafe {
                app.extend_panel_selection(index, true);
                app.extend_panel_selection(index, true);
                app.extend_panel_selection(index, false);
            }
            app.panels[index].set_selection(3);
            assert_eq!(app.recursive_targets(index).unwrap(), &paths[..2]);
            for (key, action) in [
                (b'C', PanelAction::ClipboardCopy),
                (b'X', PanelAction::ClipboardCut),
            ] {
                assert_eq!(app.shortcut_action(key.into(), Modifiers::CONTROL), Some(action));
                assert_eq!(app.action_unavailable(index, action), None);
                let description = app.description_for_panel(index, action);
                assert!(description.contains("liczbę elementów"));
                assert_eq!(app.palette_description(index, Target::Panel(action)), Some(description));
                let label = format!("Ctrl+{} – {description}", char::from(key));
                assert!(app.shortcut_help_entries(index).any(|entry| {
                    entry.target == Target::Panel(action) && entry.label == label
                }));
                if let Some(id) = panel_commands::menu_id_for_action(action) {
                    assert!(app.menu_command_available(index, id));
                    assert_eq!(app.palette_description(index, Target::Menu(id)), Some(description));
                }
            }
            app.panels[index].entries.clear();
            app.panels[index].marked.clear();
            for action in [PanelAction::ClipboardCopy, PanelAction::ClipboardCut] {
                assert!(app.action_unavailable(index, action).is_some());
                assert!(!app.shortcut_help_entries(index).any(|e| e.target == Target::Panel(action)));
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn properties_are_available_for_drives_but_not_for_other_locations() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let panel = &mut app.panels[0];
        panel.location = PanelLocation::Drives;
        panel.entries = vec![
            PanelEntry::drive(PathBuf::from("C:\\")),
            PanelEntry::network_placeholder(),
            PanelEntry::favorites_root(),
        ];
        panel.filter.rebuild(&panel.entries);
        for (row, available) in [(0, true), (1, false), (2, false)] {
            app.panels[0].selected = row;
            assert_eq!(app.action_unavailable(0, PanelAction::Properties).is_none(), available);
            assert_eq!(app.menu_command_available(0, IDM_PROPERTIES), available);
        }
        app.panels[0].selected = 0;
        assert_eq!(app.properties_target(0).unwrap(), Path::new("C:\\"));
        // Only properties: a drive is still not a target of file operations.
        assert!(app.current_targets(0).is_err());
        assert!(app.action_unavailable(0, PanelAction::DeletePermanently).is_some());
    }

    #[test]
    fn file_marks_name_first_for_space_and_repeated_shift_in_both_panels() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_SPACE;
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.view_options.mark_after_name = true;
        app.nvda = NvdaController::silent();
        assert_eq!(app.shortcut_action(VK_SPACE, Modifiers::NONE), Some(PanelAction::ToggleMark));
        for index in 0..2 {
            let panel = &mut app.panels[index];
            panel.location = PanelLocation::Filesystem(PathBuf::from(r"C:\Test"));
            panel.loading = false;
            panel.entries = ["Żuraw.txt", "Źródło.mp3", "Próba 3.txt"].map(|name| {
                let mut file = PanelEntry::loading();
                file.name = name.to_owned();
                file.path = Some(PathBuf::from(name));
                file.kind = EntryKind::File;
                file
            }).to_vec();
            panel.filter.rebuild(&panel.entries);
            panel.selected = 0;
            let spoken = |app: &AppState| app.panels[index].selection_announcement(app.view_options);
            assert_eq!(spoken(&app), "Żuraw.txt");
            unsafe { app.toggle_mark(index); }
            assert_eq!(spoken(&app), "Żuraw.txt, zaznaczone");
            unsafe { app.toggle_mark(index); }
            assert_eq!(spoken(&app), "Żuraw.txt");
            unsafe { app.extend_panel_selection(index, true); }
            assert_eq!(spoken(&app), "Źródło.mp3, zaznaczone");
            unsafe { app.extend_panel_selection(index, true); }
            assert_eq!(spoken(&app), "Próba 3.txt, zaznaczone, koniec listy");
            unsafe { app.extend_panel_selection(index, false); }
            assert_eq!(spoken(&app), "Źródło.mp3, zaznaczone");
            assert_eq!(app.panels[index].marked.len(), 2);
            assert!(!app.panels[index].marked.contains(Path::new("Próba 3.txt")));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn batch_keys_use_the_visible_range_in_both_panels() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_F5, VK_F6, VK_F8, VK_DELETE};
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.nvda = NvdaController::silent();
        let root = std::env::temp_dir();
        let paths = ["A.txt", "B.txt", "C.txt", "D.txt"].map(|name| root.join(name));
        for panel in &mut app.panels {
            panel.location = PanelLocation::Filesystem(root.clone());
            panel.entries = paths.iter().map(|path| {
                let mut file = PanelEntry::loading();
                file.path = Some(path.clone());
                file.kind = EntryKind::File;
                file
            }).collect();
            panel.filter.rebuild(&panel.entries);
            panel.selected = 0;
        }
        for index in 0..2 {
            unsafe {
                app.extend_panel_selection(index, true);
                app.extend_panel_selection(index, true);
            }
            app.panels[index].set_selection(3);
            let selected = app.recursive_targets(index).unwrap();
            assert_eq!(selected, &paths[..3]);
            assert_eq!(app.operation_selection(index, &selected), "3 elementy, A.txt, B.txt, C.txt");
            for (key, modifiers, action) in [
                (VK_DELETE, Modifiers::SHIFT, PanelAction::DeletePermanently),
                (VK_F8, Modifiers::SHIFT, PanelAction::DeletePermanently),
                (VK_F5, Modifiers::NONE, PanelAction::Copy),
                (VK_F6, Modifiers::NONE, PanelAction::Move),
                (VK_DELETE, Modifiers::NONE, PanelAction::Delete),
                (VK_F8, Modifiers::NONE, PanelAction::Delete),
            ] {
                assert_eq!(app.shortcut_action(key, modifiers), Some(action));
                let enabled = action != PanelAction::Delete || app.recycle_selection_available(index);
                assert_eq!(app.action_unavailable(index, action).is_none(), enabled);
                let description = app.description_for_panel(index, action);
                assert!(description.contains("widoczne zaznaczenie") && description.contains("liczbę elementów"));
                if action == PanelAction::Delete {
                    assert!(description.contains("także podczas pauzy"));
                }
                let menu = panel_commands::menu_id_for_action(action).unwrap();
                assert_eq!(app.menu_command_available(index, menu), enabled);
                assert_eq!(app.shortcut_help_entries(index).any(|e| e.target == Target::Panel(action)
                    && e.label.contains(description)), enabled);
                if enabled {
                    assert_eq!(app.palette_description(index, Target::Menu(menu)), Some(description));
                    assert_eq!(app.palette_description(index, Target::Panel(action)), Some(description));
                }
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn context_menu_enables_commands_before_it_is_shown() {
        use windows_sys::Win32::UI::WindowsAndMessaging::{
            EndMenu, GetMenuState, KillTimer, SetTimer, WM_ENTERIDLE, WM_INITMENUPOPUP, WM_TIMER,
        };
        use std::cell::Cell;
        thread_local! {
            static APP: Cell<*mut AppState> = const { Cell::new(null_mut()) };
            static MENU: Cell<HMENU> = const { Cell::new(null_mut()) };
            static STATES: Cell<Option<(bool, bool)>> = const { Cell::new(None) };
        }
        unsafe extern "system" fn probe(hwnd: HWND, msg: u32, w: WPARAM, l: LPARAM) -> LRESULT {
            unsafe {
                match msg {
                    WM_INITMENUPOPUP if hiword(l as u32) == 0 && MENU.get().is_null() => {
                        MENU.set(w as HMENU);
                        (*APP.get()).refresh_command_menu(w as HMENU);
                        return 0;
                    }
                    WM_ENTERIDLE | WM_TIMER => {
                        if STATES.get().is_none() && !MENU.get().is_null() {
                            let missing = |id: u16| GetMenuState(MENU.get(), u32::from(id), MF_BYCOMMAND) == u32::MAX;
                            STATES.set(Some((missing(IDM_RENAME), missing(IDM_COPY))));
                        }
                        EndMenu();
                    }
                    _ => {}
                }
                DefWindowProcW(hwnd, msg, w, l)
            }
        }
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.nvda = NvdaController::silent();
        unsafe {
            let class = "AmigaContextMenuTest";
            register_class(class, Some(probe)).unwrap();
            app.hwnd = CreateWindowExW(0, wide(class).as_ptr(), wide("Test menu").as_ptr(), WS_OVERLAPPEDWINDOW,
                0, 0, 400, 300, null_mut(), null_mut(), GetModuleHandleW(null()), null());
            assert!(!app.hwnd.is_null());
            app.create_controls().unwrap();
            app.panels[0].location = PanelLocation::Filesystem(PathBuf::from(r"C:\Test"));
            app.panels[0].entries = vec![PanelEntry {
                name: "Plik.txt".into(), kind: EntryKind::File, path: Some(PathBuf::from(r"C:\Test\Plik.txt")),
                ..PanelEntry::loading()
            }];
            app.panels[0].loading = false;
            app.panels[1].location = PanelLocation::Drives;
            APP.set(&mut app);
            SetTimer(app.hwnd, 1, 3000, None);
            app.show_context_menu(0);
            KillTimer(app.hwnd, 1);
            // Copying needs a folder in the other panel, renaming does not.
            assert_eq!(STATES.get(), Some((false, true)));
            DestroyWindow(app.hwnd);
        }
    }

    #[test]
    fn context_menu_lists_only_commands_that_work_on_the_selection() {
        let directory = tempfile::tempdir().unwrap();
        for name in ["Dokument.docx", "Paczka.zip"] {
            fs::write(directory.path().join(name), b"sample").unwrap();
        }
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        for panel in &mut app.panels {
            panel.location = PanelLocation::Filesystem(directory.path().to_owned());
            panel.entries = read_filesystem_entries(directory.path(), false, &AtomicBool::new(false)).unwrap();
        }
        app.panels[0].entries.sort_by(|a, b| a.name.cmp(&b.name));
        let ids = |app: &AppState| unsafe {
            let menu = app.create_panel_context_menu(0);
            app.remove_unavailable_commands(menu, 0);
            let ids: Vec<_> = (0..GetMenuItemCount(menu)).map(|position| {
                let submenu = GetSubMenu(menu, position);
                assert!(submenu.is_null() || GetMenuItemCount(submenu) > 0);
                GetMenuItemID(menu, position)
            }).collect();
            DestroyMenu(menu);
            assert!(ids[0] != 0 && *ids.last().unwrap() != 0, "{ids:?}");
            assert!(ids.windows(2).all(|pair| pair != [0, 0]), "{ids:?}");
            for &id in ids.iter().filter(|&&id| id != 0 && id != u32::MAX) {
                assert!(app.menu_command_available(0, id as u16));
            }
            ids
        };
        let extract = [IDM_EXTRACT_HERE, IDM_EXTRACT_TO_FOLDER, IDM_EXTRACT_TO_OTHER_PANEL].map(u32::from);
        app.panels[0].selected = 0;
        let document = ids(&app);
        assert!(document.contains(&u32::from(IDM_COPY)) && !extract.iter().any(|id| document.contains(id)));
        assert!(!document.contains(&u32::from(IDM_EDIT_NETWORK_CONNECTION)));
        app.panels[0].selected = 1;
        let archive = ids(&app);
        assert!(extract.iter().all(|id| archive.contains(id) == seven_zip_executable().is_ok()));
        app.panels[0].entries.clear();
        app.panels[0].selected = 0;
        let empty = ids(&app);
        assert!(empty.contains(&u32::from(IDM_NEW_FOLDER)) && !empty.contains(&u32::from(IDM_RENAME)));
        app.panels[0].location = PanelLocation::Drives;
        app.panels[0].entries = read_drive_entries();
        let drives = ids(&app);
        assert!(drives.contains(&u32::from(IDM_PROPERTIES)) && drives.len() < 15, "{drives:?}");
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn home_and_end_mark_every_file_and_allow_reversing_the_range() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.nvda = NvdaController::silent();
        let paths: Vec<_> = (0..100).map(|i| PathBuf::from(format!("plik-{i:03}.txt"))).collect();
        for index in 0..2 {
            let panel = &mut app.panels[index];
            panel.entries = paths.iter().map(|path| {
                let mut file = PanelEntry::loading();
                file.path = Some(path.clone());
                file.kind = EntryKind::File;
                file
            }).collect();
            panel.filter.rebuild(&panel.entries);
            panel.selected = 41;
            unsafe { app.extend_panel_range(index, false, true); }
            assert_eq!(app.panels[index].selected, 0);
            assert_eq!(app.recursive_targets(index).unwrap(), &paths[..42]);
            unsafe { app.extend_panel_range(index, true, true); }
            assert_eq!(app.panels[index].selected, 99);
            assert_eq!(app.recursive_targets(index).unwrap(), &paths[41..]);
            unsafe { app.extend_panel_selection(index, false); }
            assert_eq!(app.recursive_targets(index).unwrap(), &paths[41..99]);
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn range_selection_agrees_in_menu_palette_and_help_at_each_edge() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_HOME, VK_END};
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let panel = &mut app.panels[0];
        panel.entries = vec![PanelEntry::empty_folder(), PanelEntry::empty_folder()];
        panel.filter.rebuild(&panel.entries);
        for (command, key, shortcut, enabled_row) in [
            (&panel_commands::EXTEND_SELECTION_UP, VK_UP, "Shift+strzałka w górę", 1),
            (&panel_commands::EXTEND_SELECTION_DOWN, VK_DOWN, "Shift+strzałka w dół", 0),
            (&panel_commands::EXTEND_TO_FIRST, VK_HOME, "Shift+Home", 1),
            (&panel_commands::EXTEND_TO_LAST, VK_END, "Shift+End", 0),
        ] {
            assert_eq!(app.shortcut_action(key, Modifiers::SHIFT), Some(command.action));
            let target = Target::Menu(command.menu_id);
            let description = app.description_for_panel(0, command.action);
            assert_eq!(app.palette_description(0, target), Some(description));
            for row in [0, 1] {
                app.panels[0].set_selection(row);
                let mut palette = Vec::new();
                unsafe {
                    let menu = CreatePopupMenu();
                    append_panel_command(menu, command, &app.settings.keyboard_shortcuts);
                    app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
                    DestroyMenu(menu);
                }
                assert_eq!(app.menu_command_available(0, command.menu_id), row == enabled_row);
                assert_eq!(palette.iter().any(|entry| entry.target == target
                    && entry.label == format!("{} – {shortcut}", command.name)), row == enabled_row);
                assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(command.action)
                    && entry.label == format!("{shortcut} – {description}")), row == enabled_row);
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn folder_sync_consistent_across_both_panels_and_shortcuts() {
        use windows_sys::Win32::UI::WindowsAndMessaging::GetMenuState;
        let dir = tempfile::tempdir().unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.nvda = NvdaController::silent();
        let cmd = panel_commands::FOLDER_SYNC;
        let action = cmd.action;
        assert_eq!(action, PanelAction::FolderSync);
        assert_eq!(PanelAction::from_wparam(action.as_wparam()), Some(action));
        assert_eq!(
            panel_commands::action_for_menu_id(cmd.menu_id),
            Some(action)
        );
        for n in 0..2 {
            app.active_panel = n;
            for mode in 0..5 {
                for (i, p) in app.panels.iter_mut().enumerate() {
                    p.location = PanelLocation::Filesystem(dir.path().join(format!("panel{i}")));
                    p.loading = false;
                }
                let other = 1 - n;
                match mode {
                    1 => app.panels[other].location = PanelLocation::Drives,
                    2 => app.panels[n].location = PanelLocation::NetworkResources,
                    3 => app.panels[other].loading = true,
                    4 => app.panels[other].location = app.panels[n].location.clone(),
                    _ => {}
                }
                let enabled = mode == 0;
                let target = Target::Menu(cmd.menu_id);
                assert_eq!(
                    app.shortcut_action(b'S' as u16, Modifiers::CONTROL_SHIFT),
                    Some(action)
                );
                assert_eq!(app.menu_command_available(n, cmd.menu_id), enabled);
                assert_eq!(app.action_unavailable(n, action).is_none(), enabled);
                assert_eq!(app.action_description(action), folder_sync::HELP);
                assert_eq!(
                    app.shortcut_help_entries(n)
                        .any(|e| e.target == Target::Panel(action)
                            && e.label == format!("Ctrl+Shift+S – {}", folder_sync::HELP)),
                    enabled
                );
                unsafe {
                    let file = CreatePopupMenu();
                    append_file_menu_core(
                        file,
                        &app.settings.keyboard_shortcuts,
                        std::iter::empty(),
                        std::iter::empty(),
                        std::iter::empty(),
                        false,
                        false,
                    );
                    for menu in [file, app.create_panel_context_menu(n)] {
                        app.refresh_command_menu(menu);
                        let state = GetMenuState(menu, u32::from(cmd.menu_id), MF_BYCOMMAND);
                        assert_ne!(state, u32::MAX);
                        assert_eq!(state & MF_GRAYED == 0, enabled);
                        let mut label = [0u16; 128];
                        let len = GetMenuStringW(
                            menu,
                            u32::from(cmd.menu_id),
                            label.as_mut_ptr(),
                            128,
                            MF_BYCOMMAND,
                        );
                        assert_eq!(
                            String::from_utf16_lossy(&label[..len as usize]),
                            "Synchronizuj foldery\tCtrl+Shift+S"
                        );
                        let mut entries = Vec::new();
                        app.collect_menu_commands(menu, n, &mut HashSet::new(), &mut entries);
                        assert_eq!(
                            entries.iter().any(|e| e.target == target
                                && e.label == "Synchronizuj foldery – Ctrl+Shift+S"),
                            enabled
                        );
                        if enabled {
                            assert_eq!(app.palette_description(n, target), Some(folder_sync::HELP));
                        }
                        DestroyMenu(menu);
                    }
                }
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn menu_and_shortcuts_share_availability_in_each_panel() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(std::env::temp_dir());
        app.panels[1].location = PanelLocation::Drives;
        for panel_index in 0..2 {
            let local = panel_index == 0;
            for (id, action, enabled) in [
                (IDM_SEARCH, PanelAction::Search, true),
                (IDM_NEW_FOLDER, PanelAction::NewFolder, local),
                (IDM_REFRESH, PanelAction::Refresh, true),
                (IDM_COMMAND_PALETTE, PanelAction::CommandPalette, true),
                (IDM_RECENT_FILES, PanelAction::RecentFiles, true),
                (IDM_CHANGED_FILES, PanelAction::ChangedFiles, true),
            ] {
                assert_eq!(app.menu_command_available(panel_index, id), enabled);
                assert_eq!(
                    app.action_unavailable(panel_index, action).is_none(),
                    enabled
                );
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn new_folder_help_and_palette_cover_writable_archives() {
        let archive_path = unique_temp_file_path("AmigaFmTests", "planned-writable.zip").unwrap();
        fs::write(&archive_path, b"fixture for archive capability").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let action = PanelAction::NewFolder;
        let command = &panel_commands::NEW_FOLDER;
        assert_eq!(app.shortcut_action(VK_F7, Modifiers::NONE), Some(action));
        for (path, enabled) in [
            (archive_path.clone(), seven_zip_executable().is_ok()),
            (archive_path.with_extension("gz"), false),
        ] {
            app.panels[0].location = PanelLocation::Archive(ArchiveLocation::root(path));
            let description = app.description_for_panel(0, action);
            assert_eq!(description, "Utwórz pusty folder w bieżącym katalogu archiwum");
            let target = Target::Menu(command.menu_id);
            let mut palette = Vec::new();
            unsafe {
                let menu = app.create_panel_context_menu(0);
                app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
                DestroyMenu(menu);
            }
            assert_eq!(app.menu_command_available(0, command.menu_id), enabled);
            assert_eq!(app.palette_description(0, target), Some(description));
            assert_eq!(palette.iter().any(|entry| entry.target == target), enabled);
            assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(action)
                && entry.label == format!("F7 – {description}")), enabled);
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_file(archive_path).unwrap();
    }

    #[test]
    fn archive_entry_editing_shares_rename_and_delete_in_menu_help_and_palette() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_DELETE;

        let archive_path = unique_temp_file_path("AmigaFmTests", "entry-edit.zip").unwrap();
        fs::write(&archive_path, b"archive capability fixture").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let mut file = PanelEntry::loading();
        file.kind = EntryKind::File;
        file.name = "Próba.md".into();
        file.path = Some(PathBuf::from("Próba.md"));
        app.panels[0].entries = vec![file];
        app.panels[0].selected = 0;
        app.panels[0].loading = false;
        let rename = PanelAction::Rename;
        let remove = PanelAction::DeletePermanently;
        for (path, enabled) in [(archive_path.clone(), seven_zip_executable().is_ok()),
            (archive_path.with_extension("gz"), false)]
        {
            app.panels[0].location = PanelLocation::Archive(ArchiveLocation::root(path));
            let mut palette = Vec::new();
            unsafe {
                let menu = app.create_panel_context_menu(0);
                app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
                DestroyMenu(menu);
            }
            assert!(!app.menu_command_available(0, IDM_DELETE));
            for (id, action, name, key) in [
                (IDM_RENAME, rename, "Zmień nazwę", "F2"),
                (IDM_DELETE_PERMANENTLY, remove, "Usuń z archiwum…", "F8"),
            ] {
                let target = Target::Menu(id);
                let description = app.description_for_panel(0, action);
                assert_eq!(app.menu_command_available(0, id), enabled);
                assert_eq!(app.palette_description(0, target), Some(description));
                assert_eq!(palette.iter().any(|entry| entry.target == target && entry.label.starts_with(name)
                    && entry.label.contains(key)), enabled);
                assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(action)
                    && entry.label == format!("{key} – {description}")), enabled);
            }
            for key in [VK_DELETE, VK_F8] {
                let binding = app.shortcut_action(key, Modifiers::NONE);
                assert_eq!(app.contextual_binding(0, KeyChord::new(key, Modifiers::NONE), binding), Some(remove));
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_file(archive_path).unwrap();
    }

    #[test]
    fn unified_search_matches_keyboard_help_and_palette_in_both_panel_modes() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(std::env::temp_dir());
        app.panels[1].location = PanelLocation::Drives;
        let action = PanelAction::Search;
        let key = u16::from(b'F');
        let bindings = &app.settings.keyboard_shortcuts;
        assert_eq!(panel_commands::SEARCH.menu_caption(bindings), "Wyszukaj\tCtrl+F");
        assert_eq!(app.shortcut_action(key, Modifiers::CONTROL), Some(action));
        assert_eq!(app.shortcut_action(key, Modifiers::CONTROL_SHIFT), None);
        for panel in 0..2 {
            let description = app.description_for_panel(panel, action);
            assert!(app.menu_command_available(panel, IDM_SEARCH));
            assert!(app.action_unavailable(panel, action).is_none());
            assert_eq!(app.palette_description(panel, Target::Menu(IDM_SEARCH)), Some(description));
            assert!(app.shortcut_help_entries(panel).any(|entry| {
                entry.target == Target::Panel(action) && entry.label == format!("Ctrl+F – {description}")
            }));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn sort_bindings_menu_palette_and_help_agree_in_supported_views() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_F4, VK_F5, VK_F6, VK_F9};

        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(std::env::temp_dir());
        app.panels[1].location = PanelLocation::Drives;
        let bindings = [
            (SortBy::Name, VK_F3, "Ctrl+F3"),
            (SortBy::Extension, VK_F4, "Ctrl+F4"),
            (SortBy::Modified, VK_F5, "Ctrl+F5"),
            (SortBy::Size, VK_F6, "Ctrl+F6"),
        ];
        for (by, key, label) in bindings {
            let action = PanelAction::Sort(by);
            let command = panel_commands::sort_command(by);
            assert_eq!(PanelAction::from_wparam(action.as_wparam()), Some(action));
            assert_eq!(app.shortcut_action(key, Modifiers::CONTROL), Some(action));
            assert_eq!(panel_commands::action_for_menu_id(command.menu_id), Some(action));
            assert_eq!(command.menu_caption(&app.settings.keyboard_shortcuts), format!("{}\t{label}", by.command_name()));
            assert!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(action)
                && entry.label == format!("{label} – {}", by.command_name())));
            assert!(!app.shortcut_help_entries(1).any(|entry| entry.target == Target::Panel(action)));
            for descending in [false, true] {
                let id = by.direction_menu_id(descending);
                assert_eq!(SortBy::from_direction_menu_id(id), Some((by, descending)));
                assert!(app.menu_command_available(0, id));
                assert!(!app.menu_command_available(1, id));
            }
        }
        let by = SortBy::Extension;
        let action = PanelAction::Sort(by);
        app.settings.keyboard_shortcuts.replace(action, vec![KeyChord::new(VK_F9, Modifiers::CONTROL)]);
        assert_eq!(app.shortcut_action(VK_F4, Modifiers::CONTROL), None);
        unsafe {
            let menu = CreatePopupMenu();
            let command = panel_commands::sort_command(by);
            append_panel_command(menu, &command, &app.settings.keyboard_shortcuts);
            let mut rows = Vec::new();
            app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut rows);
            assert_eq!(rows.len(), 1);
            assert_eq!(rows[0].label, "Sortuj według rozszerzenia – Ctrl+F9");
            assert!(rows[0].target == Target::Menu(command.menu_id));
            assert_eq!(app.palette_description(0, rows[0].target), Some(by.command_name()));
            rows.clear();
            app.collect_menu_commands(menu, 1, &mut HashSet::new(), &mut rows);
            assert!(rows.is_empty());
            DestroyMenu(menu);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn panel_page_shortcuts_are_distinct_from_list_boundaries_in_help_and_palette() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_END, VK_HOME, VK_NEXT, VK_PRIOR};

        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].entries = vec![PanelEntry::loading()];
        app.panels[1].entries.clear();
        for (key, action, label) in [
            (VK_HOME, PanelAction::SelectFirst, "Home – Przejdź do pierwszej pozycji na liście"),
            (VK_END, PanelAction::SelectLast, "End – Przejdź do ostatniej pozycji na liście"),
            (VK_PRIOR, PanelAction::SelectPage(false), "Page Up – Przejdź o stronę w górę listy"),
            (VK_NEXT, PanelAction::SelectPage(true), "Page Down – Przejdź o stronę w dół listy"),
        ] {
            let target = Target::Panel(action);
            assert_eq!(PanelAction::from_wparam(action.as_wparam()), Some(action));
            assert_eq!(app.shortcut_action(key, Modifiers::NONE), Some(action));
            assert!(app.action_unavailable(0, action).is_none());
            assert!(app.shortcut_help_entries(0).any(|entry| entry.target == target && entry.label == label));
            assert_eq!(app.palette_description(0, target), label.split_once(" – ").map(|(_, description)| description));
            assert_eq!(app.action_unavailable(1, action), Some("Lista jest pusta"));
            assert!(!app.shortcut_help_entries(1).any(|entry| entry.target == target));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn rename_extension_is_independent_of_type_visibility() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let mut item = PanelEntry::loading();
        item.kind = EntryKind::File;
        item.name = "Próba.MP3".into();
        item.path = Some(PathBuf::from("Próba.MP3"));
        item.type_label = Some("Nagranie".into());
        app.panels[0].entries = vec![item];
        app.panels[0].selected = 0;
        app.panels[0].loading = false;
        for show in [false, true] {
            app.view_options.show_type = show;
            let file = &app.panels[0].entries[0];
            for label in [file.visual_label(false, app.view_options, None),
                file.accessible_label(false, app.view_options, None)] {
                assert!(label.contains("Próba.MP3"));
                assert_eq!(label.contains("Nagranie"), show);
            }
            assert_eq!(crate::complete_rename(Some(&file.name), "Nowa"), "Nowa.MP3");
            let action = PanelAction::Rename;
            assert_eq!(app.shortcut_action(0x71, Modifiers::NONE), Some(action));
            assert!(app.menu_command_available(0, IDM_RENAME));
            let description = app.description_for_panel(0, action);
            assert!(description.contains("pominiesz rozszerzenie"));
            assert_eq!(app.palette_description(0, Target::Menu(IDM_RENAME)), Some(description));
            assert!(app.shortcut_help_entries(0).any(|entry|
                entry.target == Target::Panel(action) && entry.label == format!("F2 – {description}")));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn extension_navigation_agrees_across_keyboard_help_palette_and_menu() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let mut item = PanelEntry::loading();
        item.kind = EntryKind::File;
        item.name = "Próba.md".to_owned();
        app.panels[0].entries = vec![item];
        app.panels[0].selected = 0;
        for (action, menu, key) in [
            (PanelAction::PreviousSameExtension, IDM_PREVIOUS_SAME_EXTENSION, VK_UP),
            (PanelAction::NextSameExtension, IDM_NEXT_SAME_EXTENSION, VK_DOWN),
        ] {
            let shortcut = KeyChord::new(key, Modifiers::CONTROL).label().unwrap();
            assert_eq!(app.shortcut_action(key, Modifiers::CONTROL), Some(action));
            let description = app.description_for_panel(0, action);
            assert_eq!(app.palette_description(0, Target::Menu(menu)), Some(description));
            assert!(app.menu_command_available(0, menu));
            assert!(app.shortcut_help_entries(0).any(|entry| {
                entry.target == Target::Panel(action)
                    && entry.label == format!("{shortcut} – {description}")
            }));
        }
        app.panels[0].entries[0].kind = EntryKind::Directory;
        assert!(!app.menu_command_available(0, IDM_NEXT_SAME_EXTENSION));
        assert!(!app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(PanelAction::NextSameExtension)));
        assert!(app.menu_command_available(0, IDM_SAVED_SEARCHES));
        assert!(app.local_file_command_help(0, IDM_SAVED_SEARCHES).is_some());
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn archive_application_commands_share_selection_availability_and_help() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Archive(ArchiveLocation::root(PathBuf::from(r"C:\Próba.zip")));
        let mut entry = PanelEntry::loading();
        entry.name = "Próba.md".to_owned();
        entry.path = Some(PathBuf::from("folder/Próba.md"));
        entry.kind = EntryKind::File;
        app.panels[0].entries = vec![entry];
        app.panels[0].selected = 0;
        let supported = seven_zip_executable().is_ok();
        let commands = [
            (&panel_commands::EDIT_FILE, file_apps::Purpose::Editor, VK_F4, Modifiers::NONE),
            (&panel_commands::FILE_APPS, file_apps::Purpose::Once, VK_RETURN, Modifiers::SHIFT),
            (&panel_commands::QUICK_FILE_APP, file_apps::Purpose::Quick, VK_RETURN, Modifiers::CONTROL),
        ];
        let menu = unsafe { app.create_panel_context_menu(0) };
        let mut palette = Vec::new();
        unsafe { app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette) };
        for (command, purpose, key, modifiers) in commands {
            let target = Target::Menu(command.menu_id);
            assert_eq!(app.shortcut_action(key, modifiers), Some(command.action));
            assert_eq!(app.application_file_path(0, purpose).is_some(), supported);
            assert_eq!(app.menu_command_available(0, command.menu_id), supported);
            assert_eq!(palette.iter().any(|entry| entry.target == target), supported);
            assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(command.action)
                && entry.label.contains("kopię pliku z archiwum")), supported);
            assert_eq!(app.palette_description(0, target), Some(app.description_for_panel(0, command.action)));
        }
        assert!(!app.menu_command_available(0, panel_commands::WINDOWS_OPEN_WITH.menu_id));
        app.panels[0].entries[0].kind = EntryKind::Directory;
        assert!(app.application_file_path(0, file_apps::Purpose::Once).is_none());
        unsafe {
            DestroyMenu(menu);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn remote_application_commands_share_selection_availability_and_help() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let mut resource = NetworkResource {
            host: "https://example.test/".to_owned(),
            protocol: NetworkProtocol::WebDav,
            ..NetworkResource::default()
        };
        let mut document = PanelEntry::loading();
        document.name = "Próba.md".to_owned();
        document.kind = EntryKind::File;
        document.path = Some(PathBuf::from("/Próba.md"));
        let mut folder = document.clone();
        folder.name = "Folder.md".to_owned();
        folder.kind = EntryKind::Directory;
        folder.path = Some(PathBuf::from("/Folder.md"));
        app.panels[0].entries = vec![document.clone(), folder.clone()];
        app.panels[0].selected = 0;
        let commands = [
            (&panel_commands::EDIT_FILE, file_apps::Purpose::Editor, VK_F4, Modifiers::NONE),
            (&panel_commands::FILE_APPS, file_apps::Purpose::Once, VK_RETURN, Modifiers::SHIFT),
            (&panel_commands::QUICK_FILE_APP, file_apps::Purpose::Quick, VK_RETURN, Modifiers::CONTROL),
        ];
        for protocol in NetworkProtocol::ALL.into_iter().filter(|protocol| *protocol != NetworkProtocol::Smb) {
            resource.protocol = protocol;
            app.panels[0].location = PanelLocation::Remote(resource.as_remote_location().unwrap());
            let menu = unsafe { app.create_panel_context_menu(0) };
            let mut palette = Vec::new();
            unsafe { app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette) };
            for (command, purpose, key, modifiers) in commands {
                let target = Target::Menu(command.menu_id);
                assert_eq!(app.shortcut_action(key, modifiers), Some(command.action));
                assert!(app.application_file_path(0, purpose).is_some());
                assert!(app.menu_command_available(0, command.menu_id));
                assert!(palette.iter().any(|entry| entry.target == target));
                let description = app.description_for_panel(0, command.action);
                assert_eq!(description.contains("kopię roboczą") || description.contains("kopii roboczej"),
                    protocol == NetworkProtocol::WebDav);
                assert!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(command.action)
                    && entry.label.ends_with(description)));
                assert_eq!(app.palette_description(0, target), Some(description));
            }
            assert!(!app.menu_command_available(0, panel_commands::WINDOWS_OPEN_WITH.menu_id));
            unsafe { DestroyMenu(menu) };
        }
        resource.protocol = NetworkProtocol::WebDav;
        app.panels[0].location = PanelLocation::Remote(resource.as_remote_location().unwrap());
        app.panels[0].marked.insert(folder.path.unwrap());
        assert!(app.application_file_path(0, file_apps::Purpose::Once).is_some());
        assert!(app.application_file_path(0, file_apps::Purpose::Editor).is_none());
        app.panels[0].marked.clear();
        app.panels[0].selected = 1;
        assert!(app.application_file_path(0, file_apps::Purpose::Once).is_none());
        resource.host = "http://example.test/".to_owned();
        app.panels[0].location = PanelLocation::Remote(resource.as_remote_location().unwrap());
        app.panels[0].selected = 0;
        assert!(app.application_file_path(0, file_apps::Purpose::Editor).is_some());
        assert!(app.description_for_panel(0, PanelAction::EditFile).contains("lokalnym pliku"));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn opening_webdav_documents_uses_the_same_command_and_contextual_help() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let action = PanelAction::Open;
        let mut resource = NetworkResource {
            host: "https://example.test/".to_owned(),
            protocol: NetworkProtocol::WebDav,
            ..NetworkResource::default()
        };
        let mut item = PanelEntry::loading();
        item.kind = EntryKind::File;
        item.name = "Próba.docx".to_owned();
        item.path = Some(PathBuf::from("/Próba.docx"));
        app.panels[0].entries = vec![item];
        app.panels[0].selected = 0;
        for protocol in [NetworkProtocol::WebDav, NetworkProtocol::Sftp] {
            resource.protocol = protocol;
            app.panels[0].location = PanelLocation::Remote(resource.as_remote_location().unwrap());
            assert_eq!(app.shortcut_action(VK_RETURN, Modifiers::NONE), Some(action));
            assert_eq!(panel_commands::action_for_menu_id(IDM_OPEN_SELECTED), Some(action));
            assert!(app.menu_command_available(0, IDM_OPEN_SELECTED));
            let description = app.description_for_panel(0, action);
            assert_eq!(description.contains("Zapis wraca na serwer"), protocol == NetworkProtocol::WebDav);
            assert_eq!(app.palette_description(0, Target::Menu(IDM_OPEN_SELECTED)), Some(description));
            assert!(app.shortcut_help_entries(0).any(|entry| {
                entry.target == Target::Panel(action) && entry.label == format!("Enter – {description}")
            }));
        }
        assert!(app.local_file_command_help(0, IDM_WEBDAV_COPIES).is_some());
        assert_eq!(app.palette_description(0, Target::Menu(IDM_WEBDAV_COPIES)), Some(remote_edit::COPIES_HELP));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn windows_locations_and_file_dates_share_help_menu_and_keyboard_bindings() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let mut file = PanelEntry::loading();
        file.kind = EntryKind::File;
        file.modified_label = Some(EntryDate::Archive("2026-12-08 10:30".into()));
        assert_eq!(file.dates_announcement(), "Modyfikacja 2026-12-08 10:30");
        app.panels[0].entries = vec![file];
        app.panels[0].selected = 0;
        for (action, menu, key, modifiers) in [
            (PanelAction::GoToProfile, IDM_GO_TO_PROFILE, u16::from(b'U'), Modifiers::CONTROL),
            (PanelAction::GoToDocuments, IDM_GO_TO_DOCUMENTS, u16::from(b'U'), Modifiers::CONTROL_SHIFT),
            (PanelAction::GoToDownloads, IDM_GO_TO_DOWNLOADS, u16::from(b'J'), Modifiers::CONTROL_SHIFT),
            (PanelAction::FileDates, IDM_FILE_DATES, VK_LEFT, Modifiers::CONTROL_SHIFT),
        ] {
            assert_eq!(PanelAction::from_wparam(action.as_wparam()), Some(action));
            let shortcut = KeyChord::new(key, modifiers).label().unwrap();
            assert_eq!(app.shortcut_action(key, modifiers), Some(action));
            assert_eq!(panel_commands::action_for_menu_id(menu), Some(action));
            let description = app.description_for_panel(0, action);
            assert_eq!(app.palette_description(0, Target::Menu(menu)), Some(description));
            assert!(app.menu_command_available(0, menu));
            assert!(app.shortcut_help_entries(0).any(|entry| {
                entry.target == Target::Panel(action) && entry.label == format!("{shortcut} – {description}")
            }));
        }
        app.panels[0].entries[0].kind = EntryKind::Parent;
        assert!(!app.menu_command_available(0, IDM_FILE_DATES));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn cloud_shortcuts_menu_and_help_follow_registered_folders_in_both_panels() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let menu = unsafe { CreatePopupMenu() };
        for command in &panel_commands::CLOUD_FOLDERS {
            unsafe { append_panel_command(menu, command, &app.settings.keyboard_shortcuts) };
        }
        let folder = std::env::temp_dir();
        for (command, (provider, key)) in panel_commands::CLOUD_FOLDERS.iter().zip([
            (cloud_folders::Provider::OneDrive, b'O'),
            (cloud_folders::Provider::GoogleDrive, b'G'),
            (cloud_folders::Provider::ICloudDrive, b'I'),
            (cloud_folders::Provider::Dropbox, b'P'),
        ]) {
            let action = PanelAction::GoToCloud(provider);
            assert_eq!(app.shortcut_action(u16::from(key), Modifiers::CONTROL), Some(action));
            assert_eq!(app.shortcut_action(u16::from(key), Modifiers::CONTROL_SHIFT), Some(PanelAction::CloudWindowsMenu(provider)));
            assert_eq!(PanelAction::from_wparam(action.as_wparam()), Some(action));
            assert_eq!(panel_commands::action_for_menu_id(command.menu_id), Some(action));
            let name = panel_commands::menu_name_for_action(action).unwrap();
            let shortcut = KeyChord::new(u16::from(key), Modifiers::CONTROL).label().unwrap();
            let target = Target::Menu(command.menu_id);
            for enabled in [false, true] {
                app.cloud_folders = cloud_folders::Snapshot::default();
                if enabled {
                    // Tests assign a real local folder independently of the installed cloud clients.
                    app.settings.assigned_cloud_folders.insert(provider, folder.clone());
                    app.refresh_cloud_folders();
                }
                for panel in 0..2 {
                    let description = app.description_for_panel(panel, action);
                    let mut palette = Vec::new();
                    unsafe { app.collect_menu_commands(menu, panel, &mut HashSet::new(), &mut palette) };
                    assert_eq!(app.menu_command_available(panel, command.menu_id), enabled);
                    assert_eq!(app.palette_description(panel, target), Some(description));
                    assert_eq!(palette.iter().any(|entry| entry.target == target
                        && entry.label == format!("{name} – {shortcut}")), enabled);
                    assert_eq!(app.shortcut_help_entries(panel).any(|entry| entry.target == Target::Panel(action)
                        && entry.label == format!("{shortcut} – {description}")), enabled);
                }
                app.settings.assigned_cloud_folders.remove(&provider);
            }
        }
        unsafe {
            DestroyMenu(menu);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn file_menu_and_context_keep_common_commands_in_the_same_order() {
        let app = AppState::with_settings(AppSettings::default()).unwrap();
        let shortcuts = &app.settings.keyboard_shortcuts;
        assert_eq!(shortcuts.action_for_key(u16::from(b'T'), Modifiers::CONTROL), Some(PanelAction::Favorites));
        assert_eq!(shortcuts.action_for_key(u16::from(b'D'), Modifiers::CONTROL), Some(PanelAction::Favorites));
        assert_eq!(panel_commands::FAVORITES.name, "Ulubione");
        unsafe {
            let file = CreatePopupMenu();
            append_file_menu_core(file, shortcuts, panel_commands::CLOUD_COPY_COMMANDS.iter(),
                panel_commands::CLOUD_MOVE_COMMANDS.iter(), panel_commands::CLOUD_WINDOWS_COMMANDS.iter(),
                true, false);
            let context = app.create_panel_context_menu(0);
            let ids = |menu| (0..GetMenuItemCount(menu))
                .map(|position| GetMenuItemID(menu, position))
                .filter(|&id| id != 0 && id != u32::MAX)
                .collect::<Vec<_>>();
            let file_ids = ids(file);
            let context_ids = ids(context);
            let shared = |first: &[u32], second: &[u32]| first.iter().copied()
                .filter(|id| second.contains(id)).collect::<Vec<_>>();
            assert_eq!(shared(&file_ids, &context_ids), shared(&context_ids, &file_ids));
            assert_ne!(shared(&file_ids, &context_ids).len(), 0);
            DestroyMenu(context);
            DestroyMenu(file);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn provider_and_explorer_actions_match_help_and_palette_for_each_selection() {
        use cloud_folders::Provider;
        let cloud = std::env::temp_dir().join("Chmura testowa");
        let local = std::env::temp_dir().join("Folder bez chmury");
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.cloud_folders = cloud_folders::Snapshot::registered_fixture(Provider::ICloudDrive, cloud.clone());
        let provider = PanelAction::CloudWindowsMenu(Provider::ICloudDrive);
        let provider_menu = panel_commands::CLOUD_WINDOWS_COMMANDS.iter().find(|command| command.action == provider).unwrap();
        let explorer = &panel_commands::REVEAL_IN_EXPLORER;
        let links = &panel_commands::CLOUD_LINKS;
        for (panel, folder) in app.panels.iter_mut().zip([cloud, local]) {
            let mut item = PanelEntry::loading();
            item.kind = EntryKind::File;
            item.path = Some(folder.join("Wybrany.txt"));
            panel.location = PanelLocation::Filesystem(folder);
            panel.entries = vec![item];
            panel.selected = 0;
        }
        for index in 0..2 {
            let menu = unsafe { app.create_panel_context_menu(index) };
            for (position, command) in [
                panel_commands::OPEN_SELECTED, panel_commands::RENAME, panel_commands::COPY,
                panel_commands::MOVE, panel_commands::COPY_TO_FOLDER, panel_commands::MOVE_TO_FOLDER,
            ].iter().enumerate() {
                assert_eq!(unsafe { GetMenuItemID(menu, position as i32) }, u32::from(command.menu_id));
            }
            assert!(!app.menu_command_available(index, IDM_ADD_TO_FAVORITES));
            let mut palette = Vec::new();
            unsafe { app.collect_menu_commands(menu, index, &mut HashSet::new(), &mut palette) };
            for (command, enabled) in [(provider_menu, index == 0), (links, index == 0), (explorer, windows_actions::system_dialog_desktop_available())] {
                let target = Target::Menu(command.menu_id);
                assert_eq!(app.menu_command_available(index, command.menu_id), enabled);
                assert_eq!(app.palette_description(index, target), Some(app.description_for_panel(index, command.action)));
                assert_eq!(palette.iter().any(|entry| entry.target == target && entry.label.starts_with(command.name)), enabled);
            }
            assert_eq!(app.shortcut_help_entries(index).any(|entry| entry.target == Target::Panel(provider)
                && entry.label.contains("Ctrl+Shift+I") && entry.label.contains("przechowywania offline")), index == 0);
            assert_eq!(app.action_unavailable(index, PanelAction::CloudWindowsMenu(Provider::GoogleDrive)),
                Some("Wskaż pozycje w Google Drive"));
            assert_eq!(app.shortcut_action(b'I' as u16, Modifiers::CONTROL_SHIFT), Some(provider));
            assert_eq!(app.shortcut_action(b'L' as u16, Modifiers::ALT_SHIFT), Some(links.action));
            assert_eq!(app.shortcut_help_entries(index).any(|entry| entry.target == Target::Panel(links.action)
                && entry.label.starts_with("Alt+Shift+L") && entry.label.contains(links.name)), index == 0);
            unsafe { DestroyMenu(menu) };
        }
        let panel = &mut app.panels[0];
        let mut second = panel.entries[0].clone();
        second.kind = EntryKind::Directory;
        second.path = panel.current_dir().map(|directory| directory.join("Drugi folder"));
        panel.entries.push(second);
        panel.marked = panel.entries.iter().filter_map(|entry| entry.path.clone()).collect();
        assert!(app.menu_command_available(0, provider_menu.menu_id));
        assert!(!app.menu_command_available(0, links.menu_id));
        assert!(app.menu_command_available(0, IDM_ADD_TO_FAVORITES));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn cloud_transfer_submenus_and_palette_follow_the_source_and_available_providers() {
        use cloud_folders::Provider;

        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let directory = std::env::temp_dir();
        let providers = [Provider::ICloudDrive, Provider::GoogleDrive, Provider::Dropbox, Provider::OneDrive];
        for provider in providers {
            app.settings.assigned_cloud_folders.insert(provider, directory.clone());
        }
        let mut file = PanelEntry::loading();
        file.kind = EntryKind::File;
        file.path = Some(directory.join("Raport.txt"));
        for panel in &mut app.panels {
            panel.location = PanelLocation::Filesystem(directory.clone());
            panel.entries = vec![file.clone()];
        }
        for (providers_available, valid_source) in [(false, true), (true, true), (true, false)] {
            if providers_available {
                app.refresh_cloud_folders();
            } else {
                app.cloud_folders = cloud_folders::Snapshot::default();
            }
            let enabled = providers_available && valid_source;
            for panel in 0..2 {
                app.panels[panel].entries[0].kind = if valid_source { EntryKind::File } else { EntryKind::Parent };
                app.panels[panel].selected = 0;
                let menu = unsafe { app.create_panel_context_menu(panel) };
                let mut palette = Vec::new();
                unsafe { app.collect_menu_commands(menu, panel, &mut HashSet::new(), &mut palette) };
                for (moving, commands) in [(false, &panel_commands::CLOUD_COPY_COMMANDS), (true, &panel_commands::CLOUD_MOVE_COMMANDS)] {
                    let submenu = unsafe {
                        (0..GetMenuItemCount(menu)).map(|position| GetSubMenu(menu, position))
                            .find(|&submenu| !submenu.is_null() && GetMenuItemID(submenu, 0) == u32::from(commands[0].menu_id))
                            .unwrap_or(null_mut())
                    };
                    assert_eq!(!submenu.is_null(), enabled);
                    for (offset, (&provider, command)) in providers.iter().zip(commands).enumerate() {
                        let (action, name) = if moving {
                            (PanelAction::MoveToCloud(provider), provider.move_name())
                        } else {
                            (PanelAction::CopyToCloud(provider), provider.copy_name())
                        };
                        let target = Target::Menu(command.menu_id);
                        assert_eq!(PanelAction::from_wparam(action.as_wparam()), Some(action));
                        assert_eq!(panel_commands::action_for_menu_id(command.menu_id), Some(action));
                        assert_eq!(panel_commands::menu_name_for_action(action), Some(name));
                        assert_eq!(app.menu_command_available(panel, command.menu_id), enabled);
                        assert!(app.palette_description(panel, target).is_some());
                        assert_eq!(palette.iter().any(|entry| entry.target == target && entry.label == name), enabled);
                        assert_eq!(unsafe { GetMenuItemID(submenu, offset as i32) } == u32::from(command.menu_id), enabled);
                        assert!(app.settings.keyboard_shortcuts.chords(action).is_empty());
                    }
                }
                unsafe { DestroyMenu(menu) };
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn file_lists_have_the_same_shortcut_and_description_in_both_panels() {
        let app = AppState::with_settings(AppSettings::default()).unwrap();
        for (command, key) in [
            (&panel_commands::RECENT_FILES, b'H'),
            (&panel_commands::FAVORITES, b'D'),
        ] {
            let action = command.action;
            let target = Target::Menu(command.menu_id);
            let shortcut = format!("Ctrl+{}", char::from(key));
            let description = app.action_description(action);
            assert_eq!(app.shortcut_action(u16::from(key), Modifiers::CONTROL), Some(action));
            for panel in 0..2 {
                assert!(app.menu_command_available(panel, command.menu_id));
                assert_eq!(app.palette_description(panel, target), Some(description));
                assert!(app.shortcut_help_entries(panel).any(|entry| {
                    entry.target == Target::Panel(action) && entry.label == format!("{shortcut} – {description}")
                }));
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn new_file_help_uses_the_after_create_setting() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_F4;

        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let action = PanelAction::NewTextFile;
        let target = Target::Menu(IDM_NEW_TEXT_FILE);
        assert_eq!(app.shortcut_action(VK_F4, Modifiers::SHIFT), Some(action));
        assert_eq!(panel_commands::menu_name_for_action(action), Some("Utwórz plik tekstowy…"));
        for enabled in [true, false] {
            app.view_options.open_new_text_file = enabled;
            let description = app.action_description(action);
            assert_eq!(description.contains("otwiera plik w edytorze"), enabled);
            assert_eq!(app.palette_description(0, target), Some(description));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn search_results_do_not_take_new_items_into_the_searched_folder() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let root = PathBuf::from(r"C:\Próba");
        app.panels[0].location = PanelLocation::Filesystem(root.clone());
        let mut entry = PanelEntry::loading();
        entry.path = Some(root.join(r"Znalezione\Dokument.md"));
        entry.kind = EntryKind::File;
        app.panels[0].entries = vec![entry];
        let actions = [PanelAction::NewFolder, PanelAction::NewTextFile, PanelAction::ClipboardPaste];
        for action in actions {
            assert_ne!(app.action_unavailable(0, action), Some(SEARCH_RESULTS_ARE_NO_FOLDER));
        }
        assert!(app.menu_command_available(0, IDM_ADD_CURRENT_FOLDER));
        app.panels[0].begin_search(wide_search::SearchDefinition {
            pattern: "Dokument".into(), roots: vec![root], recursive: true,
        }, search_pattern::Pattern::filename("Dokument").unwrap());
        for action in actions {
            assert_eq!(app.action_unavailable(0, action), Some(SEARCH_RESULTS_ARE_NO_FOLDER));
            assert!(app.unavailable_action_message(0, action).unwrap().contains(". Ctrl+Enter przechodzi"));
        }
        assert!(!app.menu_command_available(0, IDM_ADD_CURRENT_FOLDER));
        app.panels[0].entries.clear();
        assert_eq!(app.unavailable_action_message(0, actions[0]).unwrap(), SEARCH_RESULTS_ARE_NO_FOLDER);
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn archives_found_by_a_search_are_unpacked_next_to_themselves() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let root = PathBuf::from(r"C:\Próba");
        let paths = [root.join(r"Jeden\A.zip"), root.join(r"Dwa\B.zip")];
        app.panels[0].begin_search(wide_search::SearchDefinition {
            pattern: "*.zip".into(), roots: vec![root.clone()], recursive: true,
        }, search_pattern::Pattern::filename("*.zip").unwrap());
        app.panels[0].entries = paths.iter().map(|path| {
            let mut entry = PanelEntry::loading();
            entry.path = Some(path.clone());
            entry.kind = EntryKind::File;
            entry
        }).collect();
        app.panels[0].marked.extend(paths);
        let destinations = |app: &AppState, mode, base: &Path| app.archive_extract_jobs(0, mode, base).unwrap()
            .into_iter().map(|job| job.destination).collect::<Vec<_>>();
        assert_eq!(destinations(&app, ExtractMode::Here, &root), [root.join("Dwa"), root.join("Jeden")]);
        assert_eq!(destinations(&app, ExtractMode::NamedFolder, &root), [root.join(r"Dwa\B"), root.join(r"Jeden\A")]);
        let other = Path::new(r"D:\Cel");
        assert_eq!(destinations(&app, ExtractMode::OtherPanel, other), [other, other]);
        app.panels[0].search_state = None;
        assert_eq!(destinations(&app, ExtractMode::Here, &root), [root.as_path(), root.as_path()]);
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn clipboard_keys_in_an_archive_name_the_commands_that_work_there() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Archive(ArchiveLocation::root(PathBuf::from(r"C:\Próba\Paczka.rar")));
        assert_eq!(app.action_unavailable(0, PanelAction::ClipboardCopy), Some("Brak pozycji dostępnych do skopiowania do schowka"));
        let mut entry = PanelEntry::loading();
        entry.path = Some(PathBuf::from("Dokument.txt"));
        entry.kind = EntryKind::File;
        app.panels[0].entries = vec![entry];
        let named = |app: &AppState, action, command: &str| app.action_unavailable(0, action).unwrap().contains(&format!("„{command}”"));
        assert!(named(&app, PanelAction::ClipboardCopy, panel_commands::COPY.name));
        // A command that would refuse as well is not recommended.
        for action in [PanelAction::ClipboardCut, PanelAction::ClipboardPaste] {
            let reason = app.action_unavailable(0, action).unwrap();
            assert!([ARCHIVE_REQUIRES_7ZIP, "Archiwum jest tylko do odczytu"].contains(&reason), "{reason}");
        }
        let directory = tempfile::tempdir().unwrap();
        let writable = directory.path().join("Paczka.zip");
        fs::write(&writable, b"sample").unwrap();
        app.panels[0].location = PanelLocation::Archive(ArchiveLocation::root(writable));
        if seven_zip_executable().is_ok() {
            assert!(named(&app, PanelAction::ClipboardCut, panel_commands::MOVE.name));
            assert!(named(&app, PanelAction::ClipboardPaste, panel_commands::COPY.name));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn view_options_announce_their_new_state() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.nvda = NvdaController::silent();
        for panel in &mut app.panels { panel.location = PanelLocation::Drives; }
        for (shown, message) in [(true, "Pokaż typ elementu: włączone"), (false, "Pokaż typ elementu: wyłączone")] {
            unsafe { app.refresh_toggled_view("Pokaż typ elementu", shown) };
            assert_eq!(app.status_line, message);
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn delete_and_rename_on_a_saved_connection_name_its_commands() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::NetworkResources;
        app.panels[0].entries = read_network_resource_entries(&[NetworkResource {
            display_name: "Serwer".into(), host: "example.test".into(), ..Default::default()
        }]);
        app.panels[0].selected = app.panels[0].entries.iter().position(|entry| entry.network_resource.is_some()).unwrap();
        for (action, id, name) in [
            (PanelAction::Rename, IDM_EDIT_NETWORK_CONNECTION, EDIT_NETWORK_CONNECTION_LABEL),
            (PanelAction::Delete, IDM_REMOVE_NETWORK_CONNECTION, "Usuń połączenie sieciowe"),
            (PanelAction::DeletePermanently, IDM_REMOVE_NETWORK_CONNECTION, "Usuń połączenie sieciowe"),
        ] {
            assert!(app.action_unavailable(0, action).unwrap().contains(&format!("„{name}”")));
            assert!(app.menu_command_available(0, id));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn ctrl_enter_uses_the_result_folder_only_in_search_results() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let action = PanelAction::ShowResultFolder;
        let chord = KeyChord::new(VK_RETURN, Modifiers::CONTROL);
        let binding = app.shortcut_action(VK_RETURN, Modifiers::CONTROL);
        assert_eq!(binding, Some(PanelAction::QuickFileApplication));
        assert_eq!(app.contextual_binding(0, chord, binding), binding);
        let mut entry = PanelEntry::loading();
        entry.path = Some(PathBuf::from(r"C:\Próba\Znalezione\Dokument.md"));
        entry.kind = EntryKind::File;
        app.panels[0].entries = vec![entry];
        app.panels[0].begin_search(wide_search::SearchDefinition {
            pattern: "Dokument".into(), roots: vec![PathBuf::from(r"C:\Próba")], recursive: true,
        }, search_pattern::Pattern::filename("Dokument").unwrap());
        assert_eq!(app.contextual_binding(0, chord, binding), Some(action));
        assert_eq!(app.command_keys(0, action), "Ctrl+Enter");
        assert!(app.command_keys(0, PanelAction::QuickFileApplication).is_empty());
        assert!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(action)
            && entry.label.starts_with("Ctrl+Enter –")));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn background_audio_shortcuts_follow_actual_transport_capabilities() {
        use crate::media_window::{PlaybackStatus, Snapshot};
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_SPACE;
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let mut player = MediaPreviewController::start(null_mut());
        let mut snapshot = Snapshot::new(PlaybackStatus::Paused);
        snapshot.can_pause = true;
        let feedback = Arc::new(Mutex::new(snapshot));
        player.current_feedback = Some(feedback.clone());
        app.media_preview = Some(player);

        let pause = PanelAction::BackgroundAudio(0);
        let seek = PanelAction::BackgroundAudio(1);
        assert_eq!(app.shortcut_action(VK_SPACE, Modifiers::SHIFT), Some(pause));
        assert_eq!(app.shortcut_action(VK_LEFT, Modifiers::CONTROL), Some(seek));
        assert_eq!(app.shortcut_action(VK_UP, Modifiers::CONTROL), Some(PanelAction::PreviousSameExtension));
        for can_seek in [false, true] {
            feedback.lock().unwrap().can_seek = can_seek;
            let mut palette = Vec::new();
            unsafe {
                let menu = CreatePopupMenu();
                for command in &panel_commands::BACKGROUND_AUDIO {
                    append_panel_command(menu, command, &app.settings.keyboard_shortcuts);
                }
                app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
                DestroyMenu(menu);
            }
            for (action, enabled) in [(pause, true), (seek, can_seek)] {
                let id = panel_commands::menu_id_for_action(action).unwrap();
                let target = Target::Menu(id);
                assert_eq!(app.menu_command_available(0, id), enabled);
                assert_eq!(palette.iter().any(|entry| entry.target == target), enabled);
                assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(action)), enabled);
                assert_eq!(app.palette_description(0, target), Some(app.action_description(action)));
            }
        }
        app.media_preview.as_mut().unwrap().shutdown();
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn archive_move_uses_the_same_availability_in_menu_help_and_palette() {
        let path = unique_temp_file_path("AmigaFmTests", "move-capability.zip").unwrap();
        fs::write(&path, b"archive capability fixture").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let mut file = PanelEntry::loading();
        file.kind = EntryKind::File;
        file.name = "Próba.md".into();
        file.path = Some(PathBuf::from("Próba.md"));
        app.panels[0].entries = vec![file];
        app.panels[0].selected = 0;
        app.panels[0].loading = false;
        app.active_panel = 0;
        let action = PanelAction::Move;
        let menu_id = panel_commands::MOVE.menu_id;
        let target = Target::Menu(menu_id);
        let local = PanelLocation::Filesystem(std::env::temp_dir());
        let available = seven_zip_executable().is_ok();
        for (archive, destination, enabled) in [
            (path.clone(), local.clone(), available),
            (path.with_extension("gz"), local, false),
            (path.clone(), PanelLocation::Drives, false),
        ] {
            app.panels[0].location = PanelLocation::Archive(ArchiveLocation::root(archive));
            app.panels[1].location = destination;
            let mut palette = Vec::new();
            unsafe {
                let menu = app.create_panel_context_menu(0);
                app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
                DestroyMenu(menu);
            }
            assert_eq!(app.menu_command_available(0, menu_id), enabled);
            assert_eq!(palette.iter().any(|entry| entry.target == target), enabled);
            assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(action)
                && entry.label.starts_with("F6") && entry.label.contains("sprawdzeniu zapisanych kopii")
                && entry.label.contains("Fokus zostaje w panelu źródłowym")), enabled);
            assert_eq!(app.palette_description(0, target), Some(app.description_for_panel(0, action)));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_file(path).unwrap();
    }

    #[test]
    fn remote_and_archive_previews_share_commands_in_help_menu_and_palette() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let resource = NetworkResource {
            protocol: NetworkProtocol::Http,
            ..Default::default()
        };
        let panel = &mut app.panels[0];
        panel.location = PanelLocation::Remote(RemoteLocation {
            resource: resource.clone(),
            original_resource: resource,
            path: PathBuf::from("/"),
            sftp_privilege_mode: SftpPrivilegeMode::Normal,
        });
        let mut file = PanelEntry::loading();
        file.kind = EntryKind::File;
        file.name = "Próba.md".into();
        file.path = Some(PathBuf::from("/Próba.md"));
        panel.entries = vec![file];
        panel.selected = 0;
        panel.loading = false;

        let action = PanelAction::FilePreview;
        let target = Target::Menu(IDM_FILE_PREVIEW);
        assert_eq!(app.shortcut_action(VK_F3, Modifiers::NONE), Some(action));
        assert_eq!(app.shortcut_action(VK_F3, Modifiers::SHIFT), Some(PanelAction::MediaPreview));
        let remote = app.panels[0].location.clone();
        let archive = PanelLocation::Archive(ArchiveLocation::root(PathBuf::from("Próba.zip")));
        let seven_zip_available = seven_zip_executable().is_ok();
        for (location, available) in [(remote, true), (archive, seven_zip_available)] {
            app.panels[0].location = location;
            for has_player in [false, true] {
                app.media_preview = has_player.then(|| MediaPreviewController::start(null_mut()));
                let description = app.action_description(action);
                assert_eq!(app.palette_description(0, target), Some(description));
                assert_eq!(description.contains("z archiwum"), matches!(app.panels[0].location, PanelLocation::Archive(_)));
                for (path, supported, audio) in [
                    ("Próba.md", available, false),
                    ("Dokument.pdf", available, false),
                    ("Nagranie.flac", available && has_player, true),
                    ("Próba.bin", false, false),
                ] {
                    app.panels[0].entries[0].path = Some(PathBuf::from(path));
                    let mut palette = Vec::new();
                    unsafe {
                        let menu = app.create_panel_context_menu(0);
                        app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
                        DestroyMenu(menu);
                    }
                    assert_eq!(app.menu_command_available(0, IDM_FILE_PREVIEW), supported);
                    assert_eq!(palette.iter().any(|entry| entry.target == target
                        && entry.label == "Podgląd – F3"), supported);
                    assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(action)
                        && entry.label == format!("F3 – {description}")), supported);
                    let background = PanelAction::MediaPreview;
                    let background_id = panel_commands::menu_id_for_action(background).unwrap();
                    let background_target = Target::Menu(background_id);
                    assert_eq!(app.palette_description(0, background_target), Some(app.action_description(background)));
                    assert_eq!(app.menu_command_available(0, background_id), supported && audio);
                    assert_eq!(palette.iter().any(|entry| entry.target == background_target
                        && entry.label == "Podgląd multimediów w tle – Shift+F3"), supported && audio);
                    assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(background)
                        && entry.label == format!("Shift+F3 – {}", app.action_description(background))),
                        supported && audio);
                    if audio && matches!(app.panels[0].location, PanelLocation::Archive(_)) {
                        assert!(matches!(app.focused_media_preview_source(), Some(MediaPreviewSource::Archive { path, .. })
                            if path == Path::new("Nagranie.flac")));
                    }
                }
                if let Some(player) = &mut app.media_preview {
                    player.shutdown();
                }
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn applications_key_is_in_help_and_the_windows_menu_is_last() {
        let app = AppState::with_settings(AppSettings::default()).unwrap();
        let action = PanelAction::ContextMenu;
        assert_eq!(app.shortcut_action(VK_APPS, Modifiers::NONE), Some(action));
        assert!(app.shortcut_help_entries(0).any(|entry| {
            entry.target == Target::Panel(action)
                && entry.label.starts_with("Menu kontekstowe – Pokaż menu kontekstowe Amiga FM")
        }));
        unsafe {
            let menu = app.create_panel_context_menu(0);
            assert_eq!(GetMenuItemID(menu, GetMenuItemCount(menu) - 1), u32::from(IDM_SYSTEM_CONTEXT));
            DestroyMenu(menu);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn archive_commands_use_the_same_names_and_availability_in_menu_help_and_palette() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_F5, VK_F9};

        let directory = unique_temp_file_path("AmigaFmTests", "archive-commands").unwrap();
        let archive = directory.join("Archiwum.zip");
        fs::create_dir(&directory).unwrap();
        fs::write(&archive, b"fixture for checking the command context").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(directory.clone());
        app.panels[0].entries =
            read_filesystem_entries(&directory, false, &AtomicBool::new(false)).unwrap();
        app.panels[0].selected = app.panels[0].entries.iter()
            .position(|entry| entry.path.as_deref() == Some(archive.as_path())).unwrap();
        app.panels[1].location = PanelLocation::Filesystem(directory.clone());
        let available = seven_zip_executable().is_ok();
        let mut entries = Vec::new();
        unsafe {
            let menu = app.create_panel_context_menu(0);
            app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut entries);
            DestroyMenu(menu);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        for &(id, name, description) in ARCHIVE_MENU_COMMANDS {
            let target = Target::Menu(id);
            assert_eq!(app.menu_command_available(0, id), available);
            assert_eq!(entries.iter().find(|entry| entry.target == target).map(|entry| entry.label.as_str()),
                available.then_some(name));
            assert_eq!(app.palette_description(0, target), available.then_some(description));
            assert_eq!(app.local_file_command_help(0, id).map(|entry| entry.label),
                available.then(|| format!("{name} – {description}")));
            assert!(app.local_file_command_help(1, id).is_none());
        }
        for (command, key) in [(panel_commands::CREATE_ARCHIVE, VK_F5), (panel_commands::EXTRACT_ARCHIVE, VK_F9)] {
            let action = command.action;
            let target = Target::Menu(command.menu_id);
            let label = KeyChord::new(key, Modifiers::ALT).label().unwrap();
            let description = app.description_for_panel(0, action);
            assert_eq!(PanelAction::from_wparam(action.as_wparam()), Some(action));
            assert_eq!(app.shortcut_action(key, Modifiers::ALT), Some(action));
            assert_eq!(app.menu_command_available(0, command.menu_id), available);
            assert!(!app.menu_command_available(1, command.menu_id));
            assert_eq!(entries.iter().find(|entry| entry.target == target).map(|entry| entry.label.clone()),
                available.then(|| format!("{} – {label}", command.name)));
            assert!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(action)
                && entry.label == format!("{label} – {description}")) == available);
            assert_eq!(app.palette_description(0, target), Some(description));
        }
        fs::remove_file(archive).unwrap();
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn archive_join_help_and_palette_share_the_menu_availability() {
        let directory = unique_temp_file_path("AmigaFmTests", "join-command").unwrap();
        fs::create_dir(&directory).unwrap();
        let first = directory.join("Materiały.zip.001");
        let second = directory.join("Materiały.zip.002");
        fs::write(&first, b"1").unwrap();
        fs::write(&second, b"2").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(directory.clone());
        app.panels[0].entries =
            read_filesystem_entries(&directory, false, &AtomicBool::new(false)).unwrap();
        app.panels[0].selected = app.panels[0].entries.iter()
            .position(|entry| entry.path.as_deref() == Some(first.as_path())).unwrap();
        app.panels[0].marked.insert(first);
        let target = Target::Menu(IDM_JOIN_SPLIT_ARCHIVE);
        assert!(app.local_file_command_help(0, IDM_JOIN_SPLIT_ARCHIVE).is_none());
        assert!(app.palette_description(0, target).is_none());

        // Folders and files of other names cannot be joined.
        for (name, folder) in [("Materiały.zip.003", true), ("Inne.zip.002", false), ("Materiały.zip.txt", false)] {
            let mut other = PanelEntry::loading();
            other.path = Some(directory.join(name));
            other.kind = if folder { EntryKind::Directory } else { EntryKind::File };
            app.panels[0].marked.insert(directory.join(name));
            app.panels[0].entries.push(other);
            assert!(!app.menu_command_available(0, IDM_JOIN_SPLIT_ARCHIVE), "{name}");
            app.panels[0].entries.pop();
            app.panels[0].marked.remove(&directory.join(name));
        }
        assert!(split_part_number(Path::new("a.9")) < split_part_number(Path::new("a.10")));

        app.panels[0].marked.insert(second);
        let mut entries = Vec::new();
        unsafe {
            let menu = app.create_panel_context_menu(0);
            app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut entries);
            DestroyMenu(menu);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        let item = entries.iter().find(|entry| entry.target == target).unwrap();
        let description = app.palette_description(0, target).unwrap();
        assert_eq!(item.label, JOIN_SPLIT_ARCHIVE_LABEL);
        assert_eq!(description, JOIN_SPLIT_ARCHIVE_DESCRIPTION);
        assert_eq!(app.local_file_command_help(0, IDM_JOIN_SPLIT_ARCHIVE).unwrap().label, format!("{} – {description}", item.label));
        for id in [IDM_CHECKSUM_CREATE, IDM_CHECKSUM_VERIFY] {
            assert!(app.local_file_command_help(1, id).is_none());
            assert!(app.palette_description(1, Target::Menu(id)).is_none());
            if id == IDM_CHECKSUM_VERIFY {
                app.panels[0].marked.clear();
                assert!(!app.menu_command_available(0, id));
                let mut sums = PanelEntry::loading();
                sums.kind = EntryKind::File;
                sums.name = "materiały.zip.001.SHA256".into();
                sums.path = Some(directory.join(&sums.name));
                app.panels[0].entries.push(sums);
                app.panels[0].selected = app.panels[0].entries.len() - 1;
                assert!(app.menu_command_available(0, id));
                app.panels[0].selected = app.panels[0].entries.iter()
                    .position(|entry| entry.name == "Materiały.zip.001").unwrap();
            }
            let description = app.palette_description(0, Target::Menu(id)).unwrap();
            let label = LOCAL_FILE_COMMANDS.iter().find(|entry| entry.0 == id).unwrap().1;
            assert_eq!(app.local_file_command_help(0, id).unwrap().label, format!("{label} – {description}"));
        }
        fs::remove_dir_all(directory).unwrap();
    }

    #[test]
    fn deletion_menu_help_and_keyboard_distinguish_recycling_from_permanent_delete() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_DELETE;

        let directory = unique_temp_file_path("AmigaFmTests", "deletion-surface").unwrap();
        fs::create_dir(&directory).unwrap();
        let target = directory.join("Próba.txt");
        fs::write(&target, b"sample").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].entries =
            read_filesystem_entries(&directory, false, &AtomicBool::new(false)).unwrap();
        let local = app.panels[0]
            .entries
            .iter()
            .position(|row| row.path.as_deref() == Some(target.as_path()))
            .unwrap();
        app.panels[0].selected = local;
        app.panels[0].location = PanelLocation::Filesystem(directory.clone());
        let resource = NetworkResource {
            protocol: NetworkProtocol::Sftp,
            ..Default::default()
        };
        app.panels[1].location = PanelLocation::Remote(RemoteLocation {
            resource: resource.clone(),
            original_resource: resource,
            path: PathBuf::from("/"),
            sftp_privilege_mode: SftpPrivilegeMode::Normal,
        });
        let mut remote = app.panels[0].entries[local].clone();
        remote.path = Some(PathBuf::from("/Próba.txt"));
        app.panels[1].entries = vec![remote];
        app.panels[1].selected = 0;

        for (require_enter, hint) in [
            (true, "Cyfra wskazuje odpowiedź. Enter zatwierdza"),
            (false, "Cyfra od razu wykonuje wybór"),
        ] {
            app.view_options.confirm_numbered_choice_with_enter = require_enter;
            for (id, action) in [
                (IDM_DELETE, PanelAction::Delete),
                (IDM_DELETE_PERMANENTLY, PanelAction::DeletePermanently),
            ] {
                let description = app.description_for_panel(0, action);
                assert!(description.contains(hint), "{description}");
                assert_eq!(app.palette_description(0, Target::Menu(id)), Some(description));
                if app.menu_command_available(0, id) {
                    assert!(app.shortcut_help_entries(0).any(|entry| {
                        entry.target == Target::Panel(action) && entry.label.ends_with(description)
                    }));
                }
            }
        }

        for panel_index in 0..=1 {
            let help: Vec<_> = app.shortcut_help_entries(panel_index).collect();
            for (id, action, modifier, name, available) in [
                (
                    IDM_DELETE,
                    PanelAction::Delete,
                    Modifiers::NONE,
                    "Przenieś do Kosza…",
                    panel_index == 0 && recycle_bin::available(std::slice::from_ref(&target)),
                ),
                (
                    IDM_DELETE_PERMANENTLY,
                    PanelAction::DeletePermanently,
                    Modifiers::SHIFT,
                    "Usuń trwale…",
                    true,
                ),
            ] {
                assert_eq!(panel_commands::action_for_menu_id(id), Some(action));
                assert_eq!(panel_commands::menu_name_for_action(action), Some(name));
                assert_eq!(app.shortcut_action(VK_DELETE, modifier), Some(action));
                assert_eq!(app.menu_command_available(panel_index, id), available);
                assert_eq!(
                    help.iter()
                        .any(|entry| entry.target == Target::Panel(action)
                            && entry.label.ends_with(app.action_description(action))),
                    available
                );
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_file(target).unwrap();
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn both_panels_keep_their_own_marks_and_filtered_order() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let up = KeyChord::new(VK_UP, Modifiers::ALT);
        for p in 0..2 {
            let panel = &mut app.panels[p];
            panel.location = PanelLocation::Filesystem(PathBuf::from(r"C:\Test"));
            panel.loading = false;
            panel.entries = ["pierwszy.txt","drugi.mp3","trzeci.txt","czwarty.txt"].into_iter().map(|name| {
                let mut item = PanelEntry::loading();
                item.kind=EntryKind::File;
                item.name=name.to_owned();
                item.path=Some(PathBuf::from(r"C:\Test").join(name));
                item
            }).collect();
            panel.selected = 0;
            assert_eq!(app.contextual_binding(p, up, app.shortcut_action(VK_UP, Modifiers::ALT)), Some(PanelAction::Up));
            assert!(!app.menu_command_available(p, IDM_PREVIOUS_MARKED));
            assert!(!app.menu_command_available(p, IDM_NEXT_MARKED));
            for slot in 1..=4 {
                let action = PanelAction::QuickFilterSlot(slot);
                assert_eq!(app.shortcut_action((b'0' + slot) as u16, Modifiers::ALT_SHIFT), Some(action));
                assert_eq!(app.action_unavailable(p, action), None);
            }
            let panel = &mut app.panels[p];
            for index in [0,1,3] {
                panel.marked.insert(panel.entries[index].path.clone().unwrap());
            }
            let expected = panel.marked.clone();
            assert_eq!(panel.adjacent_marked(true), Some(1));
            panel.filter.set_query("*.txt".into());
            panel.filter.rebuild(&panel.entries);
            assert_eq!(panel.adjacent_marked(true), Some(3));
            panel.set_selection(3);
            assert_eq!(panel.adjacent_marked(false), Some(0));
            assert_eq!(panel.adjacent_marked(true), None);
            assert_eq!(panel.marked, expected);
            for (cmd, key) in [(&panel_commands::PREVIOUS_MARKED, VK_UP), (&panel_commands::NEXT_MARKED, VK_DOWN)] {
                let chord=KeyChord::new(key, Modifiers::ALT);
                let action=cmd.action;
                let id=cmd.menu_id;
                assert_eq!(PanelAction::from_wparam(action.as_wparam()),Some(action));
                assert_eq!(app.contextual_binding(p, chord, app.shortcut_action(key, Modifiers::ALT)),Some(action));
                assert!(app.menu_command_available(p, id));
                let shortcut=chord.label().unwrap();
                assert!(cmd.menu_caption(&app.settings.keyboard_shortcuts).contains(&shortcut));
                let desc = app.description_for_panel(p, action);
                assert_eq!(app.palette_description(p, Target::Menu(id)),Some(desc));
                assert!(app.shortcut_help_entries(p).any(|entry| entry.target == Target::Panel(action)
                    && entry.label == format!("{shortcut} – {desc}")));
            }
            assert_eq!(app.contextual_binding(p, RIGHT_ARROW, app.shortcut_action(VK_RIGHT, Modifiers::NONE)),
                       Some(PanelAction::FileApplications));
            assert_eq!(app.shortcut_action(windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_TAB, Modifiers::NONE),Some(PanelAction::SwitchPanel));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn file_commands_trust_the_list_and_report_a_missing_file_when_used() {
        let directory = unique_temp_file_path("AmigaFmTests", "missing-file-commands").unwrap();
        fs::create_dir(&directory).unwrap();
        let path = directory.join("Próba.md");
        fs::write(&path, "test").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.nvda = NvdaController::silent();
        let panel = &mut app.panels[0];
        panel.location = PanelLocation::Filesystem(directory.clone());
        panel.entries = vec![PanelEntry::with_metadata(path.clone(), fs::metadata(&path).unwrap())];
        panel.selected = 0;
        panel.loading = false;
        fs::remove_dir_all(&directory).unwrap();
        for (command, purpose, message) in [
            (&panel_commands::EDIT_FILE, file_apps::Purpose::Editor, file_apps::SINGLE_FILE_REQUIRED),
            (&panel_commands::FILE_APPS, file_apps::Purpose::Once, file_apps::FOCUSED_FILE_REQUIRED),
        ] {
            assert!(app.menu_command_available(0, command.menu_id));
            unsafe {
                let _ = register_class(PROGRESS_DIALOG_CLASS, Some(progress_dialog_proc));
                app.open_file_in_application(0, purpose);
            }
            assert_eq!(app.status_line, message);
        }
        app.panels[0].entries[0].kind = EntryKind::Directory;
        assert!(app.windows_file(0).is_none());
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn right_arrow_uses_the_file_application_command_only_on_supported_rows() {
        let directory = unique_temp_file_path("AmigaFmTests", "right-arrow-applications").unwrap();
        fs::create_dir(&directory).unwrap();
        let path = directory.join("Próba.md");
        let marked = directory.join("Nagranie.mp3");
        fs::write(&path, "test").unwrap();
        fs::write(&marked, "test").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let panel = &mut app.panels[0];
        panel.location = PanelLocation::Filesystem(directory.clone());
        panel.entries = vec![
            PanelEntry::with_metadata(path.clone(), fs::metadata(&path).unwrap()),
            PanelEntry::with_metadata(marked.clone(), fs::metadata(&marked).unwrap()),
        ];
        panel.marked.insert(marked.clone());
        panel.selected = 0;
        panel.loading = false;
        let binding = app.shortcut_action(VK_RIGHT, Modifiers::NONE);
        let action = PanelAction::FileApplications;
        assert_eq!(binding, Some(action));
        assert_eq!(app.windows_file(0).as_deref(), Some(marked.as_path()));
        assert_eq!(app.focused_windows_file(0), Some(path.as_path()));
        assert_eq!(app.contextual_binding(0, RIGHT_ARROW, binding), Some(action));
        assert!(app.shortcut_help_entries(0).any(|entry| {
            entry.target == Target::Panel(action) && entry.label.starts_with("Strzałka w prawo – ")
        }));
        let menu = &panel_commands::FILE_APPS;
        assert!(menu.menu_caption(&app.settings.keyboard_shortcuts).ends_with("Shift+Enter, Strzałka w prawo"));
        let mut palette = Vec::new();
        unsafe {
            let handle = CreatePopupMenu();
            append_panel_command(handle, menu, &app.settings.keyboard_shortcuts);
            app.collect_menu_commands(handle, 0, &mut HashSet::new(), &mut palette);
            DestroyMenu(handle);
        }
        assert_eq!(palette.len(), 1);
        assert!(palette[0].label.contains("Strzałka w prawo"));
        app.panels[0].entries[0].kind = EntryKind::Directory;
        assert!(!app.menu_command_available(0, IDM_FILE_APPS));
        assert_eq!(app.contextual_binding(0, RIGHT_ARROW, binding), Some(action));
        assert!(app.unavailable_action_message(0, action).is_some());
        app.panels[0].entries[0].kind = EntryKind::File;
        app.settings.keyboard_shortcuts.replace(action, vec![KeyChord::new(VK_F8, Modifiers::NONE)]);
        assert_eq!(app.shortcut_action(VK_RIGHT, Modifiers::NONE), None);
        assert!(!menu.menu_caption(&app.settings.keyboard_shortcuts).contains("Strzałka w prawo"));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_file(marked).unwrap();
        fs::remove_file(path).unwrap();
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn left_arrow_shares_context_between_keyboard_help_and_the_menu() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let action = PanelAction::FileDetails;
        let mut file = PanelEntry::loading();
        file.kind = EntryKind::File;
        file.name = "Próba.wav".to_owned();
        let mut folder = file.clone();
        folder.kind = EntryKind::Directory;
        app.panels[0].entries = vec![file];
        app.panels[1].entries = vec![folder];
        for panel in &mut app.panels {
            panel.selected = 0;
            panel.loading = false;
        }

        let binding = app.shortcut_action(VK_LEFT, Modifiers::NONE);
        assert_eq!(binding, Some(action));
        for (panel, expected_action) in [(0, action), (1, PanelAction::SwitchPanel)] {
            app.active_panel = panel;
            assert_eq!(
                app.contextual_binding(panel, LEFT_ARROW, binding),
                Some(expected_action)
            );
            assert_eq!(app.menu_command_available(panel, IDM_FILE_DETAILS), panel == 0);
            assert!(app.shortcut_help_entries(panel).any(|entry| {
                entry.target == Target::Panel(expected_action)
                    && entry.label.starts_with("Strzałka w lewo – ")
            }));

            let mut palette = Vec::new();
            unsafe {
                let menu = CreatePopupMenu();
                append_panel_command(
                    menu,
                    &panel_commands::FILE_DETAILS,
                    &app.settings.keyboard_shortcuts,
                );
                app.collect_menu_commands(menu, panel, &mut HashSet::new(), &mut palette);
                DestroyMenu(menu);
            }
            assert_eq!(palette.len(), usize::from(panel == 0));
            if panel == 0 {
                assert!(palette[0].target == Target::Menu(IDM_FILE_DETAILS));
                assert_eq!(palette[0].label, "Odczytaj szczegóły pliku lub folderu – Strzałka w lewo");
            }
            app.keyboard_help = true;
            assert!(app.handle_keyboard_help_key(VK_LEFT, Modifiers::NONE, false));
            assert!(app.status_line.ends_with(app.action_description(expected_action)));
        }

        app.panels[1].location = PanelLocation::Filesystem(PathBuf::from(r"C:\Próba"));
        app.panels[1].entries[0].path = Some(PathBuf::from(r"C:\Próba\Folder"));
        assert_eq!(app.contextual_binding(1, LEFT_ARROW, binding), Some(action));
        assert!(app.menu_command_available(1, IDM_FILE_DETAILS));
        assert_eq!(
            app.palette_description(1, Target::Menu(IDM_FILE_DETAILS)),
            Some(file_details::FOLDER_WITH_TEXT)
        );
        assert!(app.shortcut_help_entries(1).any(|entry| {
            entry.target == Target::Panel(action) && entry.label.contains("łączny czas lokalnych nagrań")
        }));
        app.view_options.count_folder_text = false;
        assert_eq!(
            app.palette_description(1, Target::Menu(IDM_FILE_DETAILS)),
            Some(file_details::FOLDER_DETAILS)
        );
        assert!(app.shortcut_help_entries(1).any(|entry| {
            entry.target == Target::Panel(action) && entry.label.contains(file_details::FOLDER_DETAILS)
                && !entry.label.contains("znaki ze spacjami")
        }));
        app.panels[1].entries[0].path = None;
        let custom = KeyChord::new(VK_F8, Modifiers::NONE);
        app.settings.keyboard_shortcuts.replace(action, vec![custom]);
        assert_eq!(app.shortcut_action(VK_LEFT, Modifiers::NONE), None);
        assert_eq!(
            app.contextual_binding(0, LEFT_ARROW, None),
            Some(PanelAction::SwitchPanel)
        );
        assert_eq!(
            app.contextual_binding(1, custom, Some(action)),
            Some(action)
        );
        assert!(app.action_unavailable(1, action).is_some());
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn preferences_and_windows_chords_match_menu_palette_and_help() {
        let fixture = unique_temp_file_path("AmigaFmTests", "windows-shortcut-context").unwrap();
        fs::create_dir(&fixture).unwrap();
        let file = fixture.join("Test ścieżki.txt");
        fs::write(&file, b"sample").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].entries =
            read_filesystem_entries(&fixture, false, &AtomicBool::new(false)).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(fixture.clone());
        app.panels[1].location = PanelLocation::Drives;
        let rows = [
            (
                &panel_commands::MEDIA_UPDATE,
                PanelAction::MediaUpdate,
                VK_F11,
                Modifiers::CONTROL,
                "Ctrl+F11",
                "Aktualizuj narzędzia multimedialne",
                media_update::DESCRIPTION,
            ),
            (
                &panel_commands::CHECK_UPDATE,
                PanelAction::CheckUpdate,
                VK_F11,
                Modifiers::NONE,
                "F11",
                "Sprawdź aktualizację Amiga FM",
                "Sprawdź aktualizację Amiga FM wraz z FFmpeg, FFprobe i Pandoc. Po zgodzie program pobierze i sprawdzi pakiet, zapisze kopię ustawień i zamknie się na czas instalacji w tle. Escape anuluje pobieranie. Podczas synchronizacji WebDAV możesz ponowić próbę po zakończeniu zapisu",
            ),
            (
                &panel_commands::PREFERENCES,
                PanelAction::Preferences,
                VK_OEM_COMMA,
                Modifiers::CONTROL,
                "Ctrl+przecinek",
                "Ustawienia",
                "Otwórz ustawienia Amiga FM. Ctrl+Tab zmienia kartę. Na karcie Odczyt wybierz miejsce odczytu. Spacja przełącza pole, Alt ze strzałką w górę lub w dół zmienia jego miejsce. Alt+Z zapisuje ustawienia",
            ),
            (
                &panel_commands::COPY_PATH,
                PanelAction::CopyPath,
                u16::from(b'C'),
                Modifiers::ALT_SHIFT,
                "Alt+Shift+C",
                "Kopiuj ścieżkę",
                "Skopiuj pełne ścieżki zaznaczonych pozycji jako tekst",
            ),
            (
                &panel_commands::COPY_TO_FOLDER,
                PanelAction::CopyToFolder,
                u16::from(b'C'),
                Modifiers::CONTROL_SHIFT,
                "Ctrl+Shift+C",
                "Kopiuj do wybranego folderu…",
                "Skopiuj zaznaczone pliki do wskazanego folderu lokalnego lub sieciowego. Wybór folderu rozpoczyna operację bez dodatkowego pytania. Escape zamyka listę celów bez zmiany schowka. W trakcie transferu Escape anuluje dalszą pracę. Alt+Tab pozwala do niej wrócić. Szukaj bez polskich znaków albo wybierz cel cyfrą lub strzałkami. Po udanych transferach dostępne są najczęściej używane cele",
            ),
            (
                &panel_commands::WINDOWS_SHARE,
                PanelAction::WindowsShare,
                u16::from(b'S'),
                Modifiers::CONTROL,
                "Ctrl+S",
                "Udostępnij w systemie Windows…",
                "Otwórz systemowy panel udostępniania dla wskazanego pliku",
            ),
            (
                &panel_commands::WINDOWS_OPEN_WITH,
                PanelAction::WindowsOpenWith,
                VK_RETURN,
                Modifiers::CONTROL_SHIFT,
                "Ctrl+Shift+Enter",
                "Wybierz aplikację w Windows…",
                "Otwórz systemowy dialog Otwórz za pomocą",
            ),
        ];
        for (command, action, key, modifiers, shortcut, name, description) in rows {
            assert_eq!(app.shortcut_action(key, modifiers), Some(action));
            assert_eq!(
                panel_commands::action_for_menu_id(command.menu_id),
                Some(action)
            );
            assert_eq!(app.action_description(action), description);
            assert_eq!(
                shortcut_bindings::KeyChord::new(key, modifiers)
                    .label()
                    .as_deref(),
                Some(shortcut)
            );
            assert_eq!(
                command.menu_caption(&app.settings.keyboard_shortcuts),
                format!("{name}\t{shortcut}")
            );
            for panel in 0..2 {
                let needs_desktop = matches!(action, PanelAction::WindowsOpenWith | PanelAction::WindowsShare);
                let expected = (panel == 0 || matches!(action, PanelAction::Preferences | PanelAction::CheckUpdate | PanelAction::MediaUpdate))
                    && (action != PanelAction::MediaUpdate || media_update::unavailable().is_none())
                    && (!needs_desktop || windows_actions::system_dialog_desktop_available());
                let mut palette = Vec::new();
                unsafe {
                    let menu = CreatePopupMenu();
                    append_panel_command(menu, command, &app.settings.keyboard_shortcuts);
                    app.collect_menu_commands(menu, panel, &mut HashSet::new(), &mut palette);
                    DestroyMenu(menu);
                }
                assert_eq!(app.menu_command_available(panel, command.menu_id), expected);
                assert_eq!(palette.len(), usize::from(expected));
                if expected {
                    assert!(palette[0].target == Target::Menu(command.menu_id));
                    assert_eq!(palette[0].label, format!("{name} – {shortcut}"));
                }
                let help = app
                    .shortcut_help_entries(panel)
                    .find(|entry| entry.target == Target::Panel(action));
                assert_eq!(
                    help.map(|entry| entry.label),
                    expected.then(|| format!("{shortcut} – {description}"))
                );
            }
        }
        let open_with = PanelAction::WindowsOpenWith;
        let (sender, receiver) = mpsc::channel();
        app.windows_open_with = Some(receiver);
        assert!(app.action_unavailable(0, open_with).unwrap().contains("Trwa systemowy wybór aplikacji"));
        assert!(!app.menu_command_available(0, panel_commands::WINDOWS_OPEN_WITH.menu_id));
        assert!(!app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(open_with)));
        assert!(app.action_unavailable(0, PanelAction::FileApplications).is_none());
        app.keyboard_help = true;
        app.active_panel = 0;
        for (binding, hint) in [
            (
                vec![KeyChord::new(VK_RETURN, Modifiers::SHIFT)],
                "Lista Amiga FM jest dostępna pod Shift+Enter",
            ),
            (
                vec![KeyChord::new(VK_F8, Modifiers::NONE)],
                "Lista Amiga FM jest dostępna pod F8",
            ),
            (
                Vec::new(),
                "W menu lub palecie wybierz „Otwórz w aplikacji z listy Amiga FM…”",
            ),
        ] {
            app.settings.keyboard_shortcuts.replace(PanelAction::FileApplications, binding);
            assert!(app.handle_keyboard_help_key(VK_RETURN, Modifiers::CONTROL_SHIFT, false));
            assert!(app.status_line.ends_with(hint), "Odczytano: {}", app.status_line);
        }
        assert_eq!(
            app.unavailable_action_message(1, open_with).as_deref(),
            Some(WINDOWS_OPEN_WITH_IN_PROGRESS),
        );
        app.finish_windows_open_with();
        assert!(app.windows_open_with.is_some());
        let retry = app.unavailable_action_message(0, open_with).unwrap();
        app.set_status(retry.into_owned());
        sender.send(Ok(())).unwrap();
        app.finish_windows_open_with();
        assert!(app.windows_open_with.is_none());
        assert_eq!(app.status_line, "Zakończono wybór aplikacji");
        assert_eq!(
            app.menu_command_available(0, panel_commands::WINDOWS_OPEN_WITH.menu_id),
            windows_actions::system_dialog_desktop_available()
        );
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_file(file).unwrap();
        fs::remove_dir(fixture).unwrap();
    }

    #[test]
    fn deferred_files_use_the_same_defaults_and_availability_in_menu_palette_and_help() {
        let directory = unique_temp_file_path("AmigaFmTests", "deferred-context").unwrap();
        fs::create_dir(&directory).unwrap();
        fs::write(directory.join("Notatka.txt"), b"sample").unwrap();
        fs::create_dir(directory.join("Katalog")).unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(directory.clone());
        app.panels[0].entries =
            read_filesystem_entries(&directory, false, &AtomicBool::new(false)).unwrap();
        let commands = [&panel_commands::DEFER_FILES, &panel_commands::DEFERRED_FILES];
        assert_eq!(app.shortcut_action(u16::from(b'B'), Modifiers::CONTROL), Some(PanelAction::DeferFiles));
        assert_eq!(app.shortcut_action(u16::from(b'B'), Modifiers::CONTROL_SHIFT), Some(PanelAction::DeferredFiles));
        for (name, can_defer) in [("Notatka.txt", true), ("Katalog", false)] {
            app.panels[0].selected = app.panels[0].entries.iter().position(|entry| entry.name == name).unwrap();
            let mut palette = Vec::new();
            unsafe {
                let menu = CreatePopupMenu();
                for command in commands {
                    append_panel_command(menu, command, &app.settings.keyboard_shortcuts);
                }
                app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
                DestroyMenu(menu);
            }
            for (command, key, enabled) in [
                (commands[0], "Ctrl+B", can_defer), (commands[1], "Ctrl+Shift+B", true),
            ] {
                let target = Target::Menu(command.menu_id);
                let description = app.action_description(command.action);
                assert_eq!(app.menu_command_available(0, command.menu_id), enabled);
                assert_eq!(palette.iter().any(|entry| entry.target == target
                    && entry.label == format!("{} – {key}", command.name)), enabled);
                assert_eq!(app.palette_description(0, target), Some(description));
                assert_eq!(app.shortcut_help_entries(0).any(|entry| entry.target == Target::Panel(command.action)
                    && entry.label == format!("{key} – {description}")), enabled);
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_dir(directory.join("Katalog")).unwrap();
        fs::remove_file(directory.join("Notatka.txt")).unwrap();
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn file_undo_exposes_the_same_capability_and_binding_in_both_panels() {
        let directory = unique_temp_file_path("AmigaFmTests", "undo-context").unwrap();
        fs::create_dir(&directory).unwrap();
        let before = directory.join("Oryginał.txt");
        let after = directory.join("Nowa nazwa.txt");
        fs::write(&before, b"sample").unwrap();
        let mut origin = file_undo::Origin::capture(&before, ItemCounts::default());
        fs::rename(&before, &after).unwrap();
        let command = &panel_commands::UNDO_FILE_OPERATION;
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(directory.clone());
        app.panels[1].location = PanelLocation::Drives;
        let target = Target::Menu(command.menu_id);
        assert_eq!(command.menu_caption(&app.settings.keyboard_shortcuts), "Cofnij\tCtrl+Z");
        assert_eq!(app.shortcut_action(b'Z' as u16, Modifiers::CONTROL), Some(command.action));
        for enabled in [false, true] {
            if enabled {
                app.file_undo.record(file_undo::Kind::Rename,
                    vec![file_undo::UndoStep::Relocate(origin.take().unwrap().renamed(&after).unwrap())], 1);
            }
            for panel in 0..2 {
                let description = app.description_for_panel(panel, command.action);
                assert!(description.contains("przeniesienie do Kosza"));
                assert!(description.contains("Zastąpione pozycje"));
                assert!(description.contains("przeniesienie z archiwum"));
                assert!(description.contains("kopiowanie lub przeniesienie do archiwum"));
                assert!(description.contains("utworzenie pliku lub folderu"));
                assert!(description.contains("na tym samym serwerze"));
                let mut palette = Vec::new();
                unsafe {
                    let menu = CreatePopupMenu();
                    append_panel_command(menu, command, &app.settings.keyboard_shortcuts);
                    app.collect_menu_commands(menu, panel, &mut HashSet::new(), &mut palette);
                    DestroyMenu(menu);
                }
                assert_eq!(app.menu_command_available(panel, command.menu_id), enabled);
                assert_eq!(app.action_unavailable(panel, command.action).is_none(), enabled);
                assert_eq!(palette.iter().any(|entry| entry.target == target
                    && entry.label == "Cofnij – Ctrl+Z"), enabled);
                assert_eq!(app.palette_description(panel, target), Some(description));
                assert_eq!(app.shortcut_help_entries(panel).any(|entry| entry.target == Target::Panel(command.action)
                    && entry.label == format!("Ctrl+Z – {description}")), enabled);
            }
        }
        app.file_undo.record_permanent_deletion(true, false);
        for panel in 0..2 {
            assert!(!app.menu_command_available(panel, command.menu_id));
            assert_eq!(app.action_unavailable(panel, command.action),
                Some("Ostatniego trwałego usunięcia nie można cofnąć"));
            assert!(!app.shortcut_help_entries(panel).any(|entry| entry.target == Target::Panel(command.action)));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_file(after).unwrap();
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn document_conversion_help_and_palette_match_the_shortcut_and_selection() {
        let directory = unique_temp_file_path("AmigaFmTests", "conversion-context").unwrap();
        fs::create_dir(&directory).unwrap();
        let audio_available = audio_conversion::Engine::discover().is_some();
        let fixtures = [
            ("Notatka.TXT", true),
            ("Strona.HTML", true),
            ("Rozdział.md", true),
            ("Dokument.docx", true),
            ("Stary.doc", crate::legacy_word_preview::Engine::discover().is_some() || crate::office_filter::program().is_some()),
            ("Tekst.rtf", crate::markdown_export::Engine::discover().is_some()),
            ("Tekst.odt", crate::markdown_export::Engine::discover().is_some()),
            ("Książka.epub", true),
            ("Dokument.pdf", true),
            ("Ilustracja.png", true),
            ("Nagranie.m4a", audio_available),
            ("Podcast.opus", audio_available),
            ("Nagranie.mp2", audio_available),
            ("Film.webm", audio_available),
            ("Nagranie.wv", audio_available),
            ("Nagranie.alac", audio_available),
            ("Nagranie.ac3", audio_available),
            ("Stacje.M3U8", false),
            ("Nieobsługiwany.bin", false),
            ("Nagranie bez rozszerzenia", false),
        ];
        for (name, _) in fixtures {
            fs::write(directory.join(name), b"sample").unwrap();
        }
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(directory.clone());
        app.panels[0].entries =
            read_filesystem_entries(&directory, false, &AtomicBool::new(false)).unwrap();
        let command = &panel_commands::CONVERT_DOCUMENT;
        let action = PanelAction::ConvertDocument;
        let target = Target::Menu(command.menu_id);
        assert_eq!(app.shortcut_action(u16::from(b'K'), Modifiers::ALT_SHIFT), Some(action));
        let http = NetworkResource { protocol: NetworkProtocol::Http, ..Default::default() };
        for (location, origin_available) in [
            (PanelLocation::Filesystem(directory.clone()), true),
            (PanelLocation::Archive(ArchiveLocation::root(directory.join("Próba.zip"))), seven_zip_executable().is_ok()),
            (PanelLocation::Remote(RemoteLocation {
                resource: http.clone(), original_resource: http.clone(), path: PathBuf::from("/"),
                sftp_privilege_mode: SftpPrivilegeMode::Normal,
            }), true),
        ] {
            let can_inspect = matches!(location, PanelLocation::Filesystem(_)) && audio_available;
            app.panels[0].location = location;
            for (name, supported) in fixtures {
                let enabled = origin_available && (supported || can_inspect
                    && matches!(name, "Nieobsługiwany.bin" | "Nagranie bez rozszerzenia"));
                app.panels[0].selected = app.panels[0]
                    .entries
                    .iter()
                    .position(|entry| entry.name == name)
                    .unwrap();
                let mut palette = Vec::new();
                unsafe {
                    let menu = app.create_panel_context_menu(0);
                    app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
                    DestroyMenu(menu);
                }
                assert_eq!(app.menu_command_available(0, command.menu_id), enabled);
                assert_eq!(
                    palette.iter().any(|entry| entry.target == target
                        && entry.label == "Konwertuj pliki… – Alt+Shift+K"),
                    enabled,
                );
                let description = app.action_description(action);
                assert_eq!(app.palette_description(0, target), Some(description));
                assert_eq!(app.shortcut_help_entries(0).any(|entry| {
                    entry.target == Target::Panel(action)
                        && entry.label == format!("Alt+Shift+K – {description}")
                }), enabled);
            }
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        for (name, _) in fixtures {
            fs::remove_file(directory.join(name)).unwrap();
        }
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn application_palette_and_help_share_the_description_and_file_availability() {
        let directory = unique_temp_file_path("AmigaFmTests", "command-palette").unwrap();
        fs::create_dir(&directory).unwrap();
        let path = directory.join("Notatka.MD");
        fs::write(&path, b"test").unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.panels[0].location = PanelLocation::Filesystem(directory.clone());
        app.panels[0].entries =
            read_filesystem_entries(&directory, false, &AtomicBool::new(false)).unwrap();
        app.panels[0].selected = app.panels[0]
            .entries
            .iter()
            .position(|row| row.path.as_deref() == Some(path.as_path()))
            .unwrap();
        let mut remote_row = app.panels[0].selected_entry().unwrap().clone();
        remote_row.path = Some(PathBuf::from("/Notatka.MD"));
        let resource = NetworkResource {
            protocol: NetworkProtocol::Http,
            ..Default::default()
        };
        app.panels[1].location = PanelLocation::Remote(RemoteLocation {
            resource: resource.clone(),
            original_resource: resource,
            path: PathBuf::from("/"),
            sftp_privilege_mode: SftpPrivilegeMode::Normal,
        });
        app.panels[1].entries = vec![remote_row];
        app.panels[1].selected = 0;
        let action = PanelAction::FileApplications;
        let mut local = Vec::new();
        let mut remote = Vec::new();
        unsafe {
            let menu = CreatePopupMenu();
            append_panel_command(menu, &panel_commands::FILE_APPS, &app.settings.keyboard_shortcuts);
            app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut local);
            app.collect_menu_commands(menu, 1, &mut HashSet::new(), &mut remote);
            DestroyMenu(menu);
        }
        assert_eq!(local.len(), 1);
        assert_eq!(local[0].label, "Otwórz w aplikacji z listy Amiga FM… – Shift+Enter, Strzałka w prawo");
        let help = app.shortcut_help_entries(0).find(|entry| entry.target == Target::Panel(action)).unwrap();
        let description = app.palette_description(0, local[0].target).unwrap();
        assert!(description.contains("Zarządzaj aplikacjami"));
        assert!(description.contains("Wybierz cyfrą lub strzałkami"));
        assert!(description.contains("początek nazwy lub inicjały"));
        assert_eq!(help.label, format!("Shift+Enter – {description}"));
        assert_eq!(remote.len(), 1);
        assert_eq!(remote[0].label, local[0].label);
        let remote_description = app.palette_description(1, remote[0].target).unwrap();
        assert!(remote_description.contains("tymczasową kopię pliku z serwera"));
        assert!(app.shortcut_help_entries(1).any(|entry| entry.target == Target::Panel(action)
            && entry.label == format!("Shift+Enter – {remote_description}")));
        app.panels[1].entries[0].kind = EntryKind::Directory;
        assert!(!app.menu_command_available(1, panel_commands::FILE_APPS.menu_id));
        assert!(!app.shortcut_help_entries(1).any(|entry| entry.target == Target::Panel(action)));
        assert_eq!(app.shortcut_action(VK_RETURN, Modifiers::SHIFT), Some(action));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_file(path).unwrap();
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn a_reassigned_command_uses_the_same_caption_palette_help_and_action() {
        let mut settings = AppSettings::default();
        let action = PanelAction::ToggleKeyboardHelp;
        settings.keyboard_shortcuts.replace(
            action,
            vec![shortcut_bindings::KeyChord::new(VK_F8, Modifiers::NONE)],
        );
        let mut app = AppState::with_settings(settings).unwrap();
        let mut palette = Vec::new();
        unsafe {
            let menu = CreatePopupMenu();
            append_panel_command(
                menu,
                &panel_commands::KEYBOARD_HELP,
                &app.settings.keyboard_shortcuts,
            );
            app.collect_menu_commands(menu, 0, &mut HashSet::new(), &mut palette);
            DestroyMenu(menu);
        }
        assert_eq!(palette.len(), 1);
        assert!(palette[0].label.ends_with(" – F8"));
        assert!(app.menu_command_available(0, IDM_KEYBOARD_HELP));
        assert_eq!(app.shortcut_action(VK_F1, Modifiers::CONTROL), None);
        assert_eq!(app.shortcut_action(VK_F8, Modifiers::NONE), Some(action));
        assert!(app.handle_keyboard_help_key(VK_F8, Modifiers::NONE, false));
        assert!(app.keyboard_help);
        assert!(app.handle_keyboard_help_key(VK_ESCAPE, Modifiers::NONE, false));
        assert!(!app.keyboard_help);
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }
}
