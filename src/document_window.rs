use super::document_preview::{self, Document};
use super::shortcut_bindings::Bindings;
use super::transfer_io::WorkingFile;
use super::*;
use std::cell::{Cell, RefCell};
use std::rc::Rc;
use webview2_com::Microsoft::Web::WebView2::Win32::*;
use webview2_com::{
    AcceleratorKeyPressedEventHandler, CreateCoreWebView2ControllerCompletedHandler,
    CreateCoreWebView2EnvironmentCompletedHandler, FindStartCompletedHandler, MoveFocusRequestedEventHandler,
    NavigationCompletedEventHandler, NavigationStartingEventHandler,
    NewWindowRequestedEventHandler, take_pwstr,
};
use windows::Win32::Foundation::{HWND as WebHwnd, RECT as WebRect};
use windows::core::{HRESULT, Interface, PCWSTR, PWSTR, Result as WebResult};
use windows_sys::Win32::Graphics::Gdi::DEFAULT_GUI_FONT;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
    IsWindowEnabled, VK_ESCAPE, VK_F1, VK_RETURN, VK_TAB,
};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    ES_AUTOVSCROLL, ES_MULTILINE, ES_READONLY, GetForegroundWindow, IsChild, IsWindow, MoveWindow, SW_HIDE, SW_SHOW,
    ShowWindow, WM_SETFONT, WM_SYSKEYDOWN, WS_THICKFRAME,
};

const CLASS: &str = "AmigaFmDocumentPreview";
const CLOSE: u16 = 3711;
const TOGGLE: u16 = 3712;
const HELP: u16 = 3713;
const CONVERT: u16 = 3714;
const READ_PDF: u16 = 3715;
const PDF_ACTIONS: u16 = 3716;
const FIND: u16 = 3717;
const FIND_SHORTCUT: &str = "Ctrl+Shift+F";
const READ_PDF_LABEL: &str = "Pokaż tekst PDF";
const READ_PDF_SHORTCUT: &str = "Ctrl+T";
const READ_PDF_DESCRIPTION: &str = "Pokaż tekst, spis treści i dostępne odsyłacze PDF. Rozpoznane dwie kolumny są czytane od lewej do prawej. Zeskanowane strony odczytuje OCR.";
const SOURCE_LABEL: &str = "Źródło";
const PREVIEW_LABEL: &str = "Podgląd";
const BROWSER_READY: u32 = WM_APP + 70;
const BROWSER_NAVIGATED: u32 = WM_APP + 71;
const TOOLBAR_FOCUS: u32 = WM_APP + 72;

pub(super) struct Browser(pub(super) ICoreWebView2Controller);

impl Drop for Browser {
    fn drop(&mut self) {
        unsafe {
            let _ = self.0.Close();
        }
    }
}

pub(super) type BrowserResult = Rc<RefCell<Option<WebResult<Browser>>>>;

struct DocumentFind {
    control: ICoreWebView2Find,
    options: ICoreWebView2FindOptions,
    last_query: String,
}

impl DocumentFind {
    unsafe fn for_browser(browser: &Browser) -> WebResult<Self> {
        let web = browser.0.CoreWebView2()?;
        let control = web.cast::<ICoreWebView2_28>()?.Find()?;
        let options = web.cast::<ICoreWebView2_2>()?.Environment()?
            .cast::<ICoreWebView2Environment15>()?.CreateFindOptions()?;
        options.SetSuppressDefaultFindDialog(true)?;
        Ok(Self { control, options, last_query: String::new() })
    }

    unsafe fn search(&mut self, text: &str, window: HWND, nvda: &NvdaController) -> WebResult<()> {
        self.options.SetFindTerm(PCWSTR(wide(text).as_ptr()))?;
        let control = self.control.clone();
        let nvda = nvda.clone();
        let completed = FindStartCompletedHandler::create(Box::new(move |result| {
            if IsWindow(window) != 0 {
                let mut count = 0;
                if result.is_err() || control.MatchCount(&mut count).is_err() {
                    nvda.speak_non_interrupting("Nie można wyszukać tekstu w dokumencie.");
                } else if count == 0 {
                    nvda.speak_non_interrupting("Nie znaleziono tekstu.");
                } else {
                    nvda.speak_non_interrupting("Znaleziono tekst.");
                }
            }
            Ok(())
        }));
        self.control.Start(&self.options, &completed)?;
        self.last_query = text.to_owned();
        Ok(())
    }
}

struct View<'a> {
    scroll: u64,
    document: Document,
    nvda: &'a NvdaController,
    bindings: &'a Bindings,
    can_convert: bool,
    result: BrowserResult,
    browser: Option<Browser>,
    find: Option<DocumentFind>,
    find_requested: bool,
    showing_source: bool,
    ready: bool,
    ended: bool,
    convert: bool,
    read_pdf: bool,
    pdf_actions: bool,
    from_pdf_preview: bool,
    close: HWND,
    toggle: HWND,
    help: HWND,
    convert_button: HWND,
    source_caption: HWND,
    source: HWND,
}

pub(super) unsafe fn register() -> Result<(), String> {
    register_class(CLASS, Some(window_proc))
}

pub(super) unsafe fn show(
    owner: HWND,
    title: &str,
    document: Document,
    nvda: &NvdaController,
    bindings: &Bindings,
    mut convert: Option<&mut dyn FnMut(HWND)>,
    from_pdf_preview: bool,
    open_pdf_text: bool,
    offset: Option<&mut u64>,
) -> Result<(), String> {
    let _apartment = ComApartment::new().map_err(|error| error.to_string())?;
    let old_focus = GetFocus();
    let open = Rc::new(Cell::new(true));
    let read_pdf = open_pdf_text && document.pdf.is_some();
    let can_convert = convert.is_some();
    let mut view = View {
        scroll: offset.as_deref().copied().unwrap_or_default(),
        document,
        nvda,
        bindings,
        can_convert,
        result: Rc::new(RefCell::new(None)),
        browser: None,
        find: None,
        find_requested: false,
        showing_source: false,
        ready: false,
        ended: false,
        convert: false,
        read_pdf,
        pdf_actions: false,
        from_pdf_preview,
        close: null_mut(),
        toggle: null_mut(),
        help: null_mut(),
        convert_button: null_mut(),
        source_caption: null_mut(),
        source: null_mut(),
    };
    EnableWindow(owner, 0);
    let window = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(CLASS).as_ptr(),
        wide(&format!("Podgląd dokumentu — {title}")).as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_THICKFRAME | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        820,
        640,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        (&mut view as *mut View<'_>).cast(),
    );
    if window.is_null() {
        EnableWindow(owner, 1);
        SetFocus(old_focus);
        return Err(last_error_message(
            "Nie udało się otworzyć podglądu dokumentu",
        ));
    }
    ShowWindow(window, SW_SHOW);
    SetFocus(if view.document.pdf.is_some() { view.toggle } else { view.close });
    if let Err(error) = start_browser(window, "PodgladWebView2", Rc::clone(&open), Rc::clone(&view.result)) {
        *view.result.borrow_mut() = Some(Err(error));
        PostMessageW(window, BROWSER_READY, 0, 0);
    }
    let mut message: MSG = std::mem::zeroed();
    while !view.ended {
        if std::mem::take(&mut view.find_requested) {
            view.find_text(window);
        }
        if std::mem::take(&mut view.convert) && let Some(convert) = convert.as_mut() {
            let focus = GetFocus();
            convert(window);
            if IsChild(window, focus) != 0 && IsWindowEnabled(focus) != 0 {
                SetFocus(focus);
            }
        }
        if std::mem::take(&mut view.pdf_actions) {
            show_pdf_actions(window, can_convert.then_some(bindings), nvda);
        }
        if std::mem::take(&mut view.read_pdf)
            && let Some(pdf) = view.document.pdf.as_ref()
        {
            read_pdf_view(window, title, Arc::clone(&pdf.file), nvda, bindings,
                convert.as_mut().map(|callback| &mut **callback as &mut dyn FnMut(HWND)));
        }
        match GetMessageW(&mut message, null_mut(), 0, 0) {
            -1 => break,
            0 => {
                PostQuitMessage(message.wParam as i32);
                break;
            }
            _ => {}
        }
        if matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN)
            && (message.hwnd == window || IsChild(window, message.hwnd) != 0)
        {
            let key = message.wParam as u16;
            let modifiers = panel_key_modifiers();
            if let Some(command) = document_find_command(key, modifiers, view.find_available())
                .or_else(|| command_for_key(key, modifiers, view.document.source.is_some(), view.document.pdf.is_some()))
                .or_else(|| bound_command(bindings, key, modifiers, view.document.pdf.is_some(), can_convert))
            {
                if message.lParam & (1 << 30) == 0 {
                    PostMessageW(window, WM_COMMAND, usize::from(command), 0);
                }
                continue;
            }
            let controls = [
                view.source,
                view.toggle,
                view.help,
                view.convert_button,
                view.close,
            ];
            if controls.contains(&GetFocus())
                && key == VK_TAB
                && !modifiers.control
                && !modifiers.alt
            {
                view.focus_near(GetFocus(), shift_pressed());
                continue;
            }
            if key == VK_RETURN
                && modifiers == Modifiers::NONE
                && [view.toggle, view.help, view.convert_button, view.close].contains(&GetFocus())
            {
                let id = GetDlgCtrlID(GetFocus()) as usize;
                PostMessageW(window, WM_COMMAND, id, 0);
                continue;
            }
        }
        TranslateMessage(&message);
        DispatchMessageW(&message);
    }
    if view.ready && let Some(offset) = offset && let Some(browser) = &view.browser
        && let Ok(web) = browser.0.CoreWebView2() {
        let saved = Rc::new(Cell::new(*offset));
        let result = saved.clone();
        let _ = webview2_com::ExecuteScriptCompletedHandler::wait_for_async_operation(
            Box::new(move |handler| {
                web.ExecuteScript(PCWSTR(wide("Math.max(0,Math.round(window.scrollY))").as_ptr()), &handler)?;
                Ok(())
            }),
            Box::new(move |status, value| {
                status?;
                if let Ok(y) = value.parse::<u64>() { result.set(y); }
                Ok(())
            }),
        );
        *offset = saved.get();
    }
    open.set(false);
    drop(view.browser.take());
    EnableWindow(owner, 1);
    DestroyWindow(window);
    SetFocus(if !old_focus.is_null() && IsWindow(old_focus) != 0 {
        old_focus
    } else {
        owner
    });
    Ok(())
}

fn bound_command(bindings: &Bindings, key: u16, modifiers: Modifiers, pdf: bool, can_convert: bool) -> Option<u16> {
    if modifiers.control && modifiers.alt && !left_alt_only() {
        return None;
    }
    match bindings.action_for_key(key, modifiers) {
        Some(PanelAction::ConvertDocument) if can_convert => Some(CONVERT),
        Some(PanelAction::CommandPalette) if pdf => Some(PDF_ACTIONS),
        _ => None,
    }
}

fn command_for_key(key: u16, modifiers: Modifiers, has_source: bool, pdf: bool) -> Option<u16> {
    match (key, modifiers) {
        (VK_ESCAPE, Modifiers::NONE) => Some(CLOSE),
        (VK_F1, Modifiers::NONE) => Some(HELP),
        (0x55, Modifiers::CONTROL) if has_source => Some(TOGGLE),
        (0x54, Modifiers::CONTROL) if pdf => Some(READ_PDF),
        _ => None,
    }
}

fn document_find_command(key: u16, modifiers: Modifiers, can_find: bool) -> Option<u16> {
    (key == u16::from(b'F') && modifiers == Modifiers::CONTROL_SHIFT && can_find).then_some(FIND)
}

unsafe fn show_pdf_actions(window: HWND, conversion: Option<&Bindings>, nvda: &NvdaController) {
    use super::command_picker::{self, Entry, Mode, Target};
    let read = Target::Choice(usize::from(READ_PDF));
    let convert = Target::Choice(usize::from(CONVERT));
    let mut entries = vec![Entry { label: format!("{READ_PDF_LABEL} – {READ_PDF_SHORTCUT}"), search_name: None, target: read }];
    if let Some(bindings) = conversion {
        let keys = bindings.labels(PanelAction::ConvertDocument);
        let name = panel_commands::CONVERT_DOCUMENT.name;
        let label = if keys.is_empty() { name.into() } else { format!("{name} – {keys}") };
        entries.push(Entry { label, search_name: None, target: convert });
    }
    match command_picker::show_palette_in_mode(window, Mode::PdfActions, &entries, nvda, |target| {
        match target {
            target if target == read => Some(READ_PDF_DESCRIPTION),
            target if target == convert => Some(pdf_output_help()),
            _ => None,
        }
    }) {
        Ok(Some(Target::Choice(command))) => { PostMessageW(window, WM_COMMAND, command, 0); }
        Ok(_) => {}
        Err(error) => nvda.speak(&error),
    }
}

fn pdf_output_help() -> &'static str {
    if super::markdown_export::Engine::discover().is_some() {
        if super::office_filter::program().is_some() {
            "Zapisz PDF jako tekst, HTML, Markdown, dokument Word DOCX lub DOC albo książkę EPUB."
        } else {
            "Zapisz PDF jako tekst, HTML, Markdown, dokument Word DOCX albo książkę EPUB."
        }
    } else {
        "Zapisz PDF jako tekst, HTML lub Markdown. Word i EPUB wymagają lokalnego programu Pandoc."
    }
}

// Escape during recognition shows the pages that are ready.
unsafe fn read_pdf_text(
    window: HWND, title: String, file: Arc<WorkingFile>, nvda: &NvdaController,
) -> io::Result<Option<io::Result<Document>>> {
    let result = Arc::new(Mutex::new(None));
    let finished = result.clone();
    run_progress_dialog(window, "Odczyt tekstu PDF", vec![title.clone()], Some(nvda), ProgressDialogOptions::preparation(),
        move |hwnd, sender, canceled, _| {
            let reading = pdf_import::Reading { canceled: &canceled, keep_pages: true, limit: None };
            let mut shown = 0;
            let document = pdf_import::extract(&file.path, &reading, |done, total| {
                if done > shown {
                    shown = done;
                    let _ = sender.send(ProgressEvent::Measured(
                        vec![format!("Odczytane strony: {done} z {total}"), title.clone(),
                            "Anuluj przerywa odczyt i pokazuje gotowe strony.".into()],
                        Some((done * 100 / total) as u8),
                    ));
                    PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
                }
            }).and_then(|text| {
                let html = pdf_import::into_html(&title, &text);
                let mut document = document_preview::from_pdf_text(&title, html, text.total)?;
                document.has_pdf_outline = text.has_outline();
                document.has_pdf_page_links = text.has_page_links;
                Ok(document)
            });
            let (outcome, speech) = match &document {
                Err(error) if error.kind() == io::ErrorKind::Interrupted => (WorkerOutcome::Canceled, "Anulowano odczyt."),
                _ => (WorkerOutcome::Success, ""),
            };
            if outcome == WorkerOutcome::Success {
                *finished.lock().unwrap_or_else(std::sync::PoisonError::into_inner) = Some(document);
            }
            let _ = sender.send(ProgressEvent::Finished { lines: vec![speech.into()], speech: speech.into(), outcome });
            PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
        })?;
    Ok(result.lock().unwrap_or_else(std::sync::PoisonError::into_inner).take())
}

unsafe fn read_pdf_view(
    window: HWND, title: &str, file: Arc<WorkingFile>, nvda: &NvdaController,
    bindings: &Bindings, convert: Option<&mut dyn FnMut(HWND)>,
) {
    let previous_focus = GetFocus();
    let preview_title = format!("Tekst PDF — {title}");
    let html_title = title.to_owned();
    let result = read_pdf_text(window, html_title, file, nvda);
    if !previous_focus.is_null() && IsWindow(previous_focus) != 0 {
        SetFocus(previous_focus);
    }
    let error = match result {
        Ok(Some(Ok(document))) => match show(window, &preview_title, document, nvda, bindings, convert, true, false, None) {
            Ok(()) => return,
            Err(error) => error,
        },
        Ok(Some(Err(error))) | Err(error) => error.to_string(),
        Ok(None) => return,
    };
    show_info_prompt(window, "Odczyt tekstu PDF", vec![error], Some(nvda));
}

fn allowed_external(uri: &str) -> bool {
    url::Url::parse(uri).is_ok_and(|url| matches!(url.scheme(), "http" | "https"))
}

pub(super) unsafe fn start_browser(
    window: HWND,
    profile_name: &str,
    open: Rc<Cell<bool>>,
    result: BrowserResult,
) -> WebResult<()> {
    let profile = settings_file_path().with_file_name(profile_name);
    let profile = path_wide(&profile);
    let parent = WebHwnd(window);
    let handler = CreateCoreWebView2EnvironmentCompletedHandler::create(Box::new(
        move |status, environment| {
            if !open.get() {
                return Ok(());
            }
            let started = status
                .and_then(|_| {
                    environment.ok_or_else(|| {
                        windows::core::Error::from_hresult(HRESULT(0x80004005u32 as i32))
                    })
                })
                .and_then(|environment| {
                    let open = Rc::clone(&open);
                    let result = Rc::clone(&result);
                    let created = CreateCoreWebView2ControllerCompletedHandler::create(Box::new(
                        move |status, controller| {
                            let browser = status.and_then(|_| {
                                controller.map(Browser).ok_or_else(|| {
                                    windows::core::Error::from_hresult(HRESULT(
                                        0x80004005u32 as i32,
                                    ))
                                })
                            });
                            if open.get() {
                                *result.borrow_mut() = Some(browser);
                                unsafe { PostMessageW(window, BROWSER_READY, 0, 0) };
                            }
                            Ok(())
                        },
                    ));
                    unsafe { environment.CreateCoreWebView2Controller(parent, &created) }
                });
            if let Err(error) = started {
                *result.borrow_mut() = Some(Err(error));
                unsafe { PostMessageW(window, BROWSER_READY, 0, 0) };
            }
            Ok(())
        },
    ));
    CreateCoreWebView2EnvironmentWithOptions(
        PCWSTR::null(),
        PCWSTR(profile.as_ptr()),
        None,
        &handler,
    )
}

unsafe fn configure(
    browser: &Browser,
    window: HWND,
    document: &Document,
    bindings: Bindings,
    can_convert: bool,
    can_find: bool,
) -> WebResult<()> {
    let web = browser.0.CoreWebView2()?;
    let settings = web.Settings()?;
    settings.SetIsScriptEnabled(false)?;
    settings.SetIsWebMessageEnabled(false)?;
    settings.SetAreHostObjectsAllowed(false)?;
    settings.SetAreDefaultScriptDialogsEnabled(false)?;
    settings.SetAreDefaultContextMenusEnabled(false)?;
    settings.SetAreDevToolsEnabled(false)?;

    let mut token = 0;
    let initial_navigation = Rc::new(Cell::new(None));
    let starting = Rc::clone(&initial_navigation);
    let file = document.file_url().cloned();
    web.add_NavigationStarting(
        &NavigationStartingEventHandler::create(Box::new(move |_, args| {
            let Some(args) = args else { return Ok(()) };
            let mut uri = PWSTR::null();
            let mut user = false.into();
            let mut redirect = false.into();
            unsafe { args.Uri(&mut uri)? };
            let uri = take_pwstr(uri);
            unsafe {
                args.IsUserInitiated(&mut user)?;
                args.IsRedirected(&mut redirect)?;
                // NavigateToString uses an internal data URL before exposing about:blank.
                let expected = if let Some(file) = &file {
                    uri.split('#').next() == Some(file.as_str())
                } else {
                    uri == "about:blank" || uri.starts_with("data:text/html;")
                };
                if starting.get().is_none() && !user.as_bool() && !redirect.as_bool() && expected {
                    let mut id = 0;
                    args.NavigationId(&mut id)?;
                    starting.set(Some(id));
                    return Ok(());
                }
                if uri.starts_with("about:blank#") || (file.is_some() && user.as_bool() && expected)
                {
                    return Ok(());
                }
                args.SetCancel(true)?;
                if user.as_bool() && !redirect.as_bool() && allowed_external(&uri) {
                    try_open_with_system_target(&uri);
                }
            }
            Ok(())
        })),
        &mut token,
    )?;
    web.add_NewWindowRequested(
        &NewWindowRequestedEventHandler::create(Box::new(|_, args| {
            if let Some(args) = args {
                unsafe {
                    args.SetHandled(true)?;
                }
            }
            Ok(())
        })),
        &mut token,
    )?;
    web.add_NavigationCompleted(
        &NavigationCompletedEventHandler::create(Box::new(move |_, args| {
            if let Some(args) = args {
                let mut id = 0;
                let mut success = false.into();
                unsafe {
                    args.NavigationId(&mut id)?;
                    if initial_navigation.get() == Some(id) {
                        args.IsSuccess(&mut success)?;
                        PostMessageW(window, BROWSER_NAVIGATED, usize::from(success.as_bool()), 0);
                    }
                }
            }
            Ok(())
        })),
        &mut token,
    )?;
    let has_source = document.source.is_some();
    let pdf = document.pdf.is_some();
    browser.0.add_AcceleratorKeyPressed(
        &AcceleratorKeyPressedEventHandler::create(Box::new(move |_, args| {
            let Some(args) = args else { return Ok(()) };
            let mut kind = COREWEBVIEW2_KEY_EVENT_KIND(0);
            let mut key = 0;
            unsafe {
                args.KeyEventKind(&mut kind)?;
                args.VirtualKey(&mut key)?;
                let modifiers = panel_key_modifiers();
                if let Some(command) = document_find_command(key as u16, modifiers, can_find)
                    .or_else(|| command_for_key(key as u16, modifiers, has_source, pdf))
                    .or_else(|| bound_command(&bindings, key as u16, modifiers, pdf, can_convert))
                {
                    args.SetHandled(true)?;
                    if matches!(
                        kind,
                        COREWEBVIEW2_KEY_EVENT_KIND_KEY_DOWN
                            | COREWEBVIEW2_KEY_EVENT_KIND_SYSTEM_KEY_DOWN
                    ) {
                        let mut status = COREWEBVIEW2_PHYSICAL_KEY_STATUS::default();
                        args.PhysicalKeyStatus(&mut status)?;
                        if !status.WasKeyDown.as_bool() {
                            PostMessageW(window, WM_COMMAND, usize::from(command), 0);
                        }
                    }
                }
            }
            Ok(())
        })),
        &mut token,
    )?;
    browser.0.add_MoveFocusRequested(
        &MoveFocusRequestedEventHandler::create(Box::new(move |_, args| {
            if let Some(args) = args {
                let mut reason = COREWEBVIEW2_MOVE_FOCUS_REASON(0);
                unsafe {
                    args.Reason(&mut reason)?;
                    args.SetHandled(true)?;
                    PostMessageW(
                        window,
                        TOOLBAR_FOCUS,
                        usize::from(reason == COREWEBVIEW2_MOVE_FOCUS_REASON_PREVIOUS),
                        0,
                    );
                }
            }
            Ok(())
        })),
        &mut token,
    )?;
    if let Some(url) = document.file_url() {
        web.Navigate(PCWSTR(wide(url.as_str()).as_ptr()))
    } else {
        web.NavigateToString(PCWSTR(wide(&document.html).as_ptr()))
    }
}

impl View<'_> {
    fn find_available(&self) -> bool {
        self.ready && !self.showing_source && self.find.is_some()
    }

    unsafe fn find_text(&mut self, window: HWND) {
        if !self.find_available() { return; }
        let Some(find) = self.find.as_ref() else { return; };
        let query = show_input_dialog(window, "Znajdź w dokumencie", "Tekst do wyszukania", &find.last_query, Some(self.nvda));
        self.focus_document();
        if let Some(query) = query && let Some(find) = self.find.as_mut() {
            let query = query.trim();
            if query.is_empty() {
                let _ = find.control.Stop();
                find.last_query.clear();
            } else if find.search(query, window, self.nvda).is_err() {
                self.nvda.speak_non_interrupting("Nie można wyszukać tekstu w dokumencie.");
            }
        }
    }

    unsafe fn create(&mut self, window: HWND) -> bool {
        let control = |class: &str, label: &str, id: u16, style: u32| {
            let hwnd = CreateWindowExW(
                0,
                wide(class).as_ptr(),
                wide(label).as_ptr(),
                WS_CHILD | style,
                0,
                0,
                1,
                1,
                window,
                usize::from(id) as HMENU,
                GetModuleHandleW(null()),
                null_mut(),
            );
            if !hwnd.is_null() {
                SendMessageW(
                    hwnd,
                    WM_SETFONT,
                    GetStockObject(DEFAULT_GUI_FONT) as WPARAM,
                    1,
                );
            }
            hwnd
        };
        self.close = control("BUTTON", "Zamknij", CLOSE, WS_VISIBLE | WS_TABSTOP);
        self.help = control("BUTTON", "Pomoc (F1)", HELP, WS_VISIBLE | WS_TABSTOP);
        if self.can_convert {
            self.convert_button = control("BUTTON", "Konwertuj…", CONVERT, WS_VISIBLE | WS_TABSTOP);
        }
        if self.document.pdf.is_some() {
            self.toggle = control("BUTTON", READ_PDF_LABEL, READ_PDF, WS_VISIBLE | WS_TABSTOP);
        }
        if self.document.source.is_some() {
            self.toggle = control(
                "BUTTON",
                SOURCE_LABEL,
                TOGGLE,
                WS_VISIBLE | WS_TABSTOP,
            );
            EnableWindow(self.toggle, 0);
            self.source_caption = control("STATIC", SOURCE_LABEL, 0, 0);
            self.source = control(
                "EDIT",
                "",
                0,
                WS_TABSTOP
                    | WS_BORDER
                    | WS_VSCROLL
                    | (ES_MULTILINE | ES_READONLY | ES_AUTOVSCROLL) as u32,
            );
        }
        self.resize(window);
        !self.close.is_null()
            && !self.help.is_null()
            && (!self.can_convert || !self.convert_button.is_null())
            && (self.document.pdf.is_none() || !self.toggle.is_null())
            && (self.document.source.is_none()
                || (!self.toggle.is_null()
                    && !self.source_caption.is_null()
                    && !self.source.is_null()))
    }

    fn toolbar(&self) -> impl DoubleEndedIterator<Item = HWND> {
        [self.toggle, self.help, self.convert_button, self.close]
            .into_iter()
            .filter(|&button| !button.is_null() && unsafe { IsWindowEnabled(button) != 0 })
    }

    unsafe fn focus_document(&self) {
        if self.showing_source {
            SetFocus(self.source);
        } else if let Some(browser) = &self.browser {
            let _ = browser
                .0
                .MoveFocus(COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC);
        }
    }

    unsafe fn focus_near(&self, current: HWND, previous: bool) {
        let toolbar: Vec<_> = self.toolbar().collect();
        let next = match (
            toolbar.iter().position(|&button| current == button),
            previous,
        ) {
            (Some(index), true) if index > 0 => toolbar.get(index - 1).copied(),
            (Some(index), false) => toolbar.get(index + 1).copied(),
            (None, false) => toolbar.first().copied(),
            (None, true) => toolbar.last().copied(),
            _ => None,
        };
        if let Some(next) = next {
            SetFocus(next);
        } else if self.showing_source || self.ready {
            self.focus_document();
        } else if let Some(&next) = if previous {
            toolbar.last()
        } else {
            toolbar.first()
        } {
            SetFocus(next);
        }
    }

    unsafe fn resize(&self, window: HWND) {
        let mut bounds: windows_sys::Win32::Foundation::RECT = std::mem::zeroed();
        GetClientRect(window, &mut bounds);
        let width = bounds.right.max(1);
        let height = bounds.bottom.max(1);
        let bottom = (height - 50).max(15);
        if !self.source.is_null() {
            MoveWindow(self.source_caption, 12, 12, (width - 24).max(1), 22, 1);
            MoveWindow(
                self.source,
                12,
                36,
                (width - 24).max(1),
                (bottom - 36).max(1),
                1,
            );
        }
        if !self.close.is_null() {
            MoveWindow(self.close, (width - 120).max(12), bottom + 8, 108, 30, 1);
        }
        if !self.help.is_null() {
            MoveWindow(self.help, 12, bottom + 8, 104, 30, 1);
        }
        if !self.toggle.is_null() {
            MoveWindow(self.toggle, 128, bottom + 8, 180, 30, 1);
        }
        if !self.convert_button.is_null() {
            let left = if self.toggle.is_null() { 128 } else { 320 };
            MoveWindow(self.convert_button, left, bottom + 8, 125, 30, 1);
        }
        if let Some(browser) = &self.browser {
            let _ = browser.0.SetBounds(WebRect {
                left: 12,
                top: 12,
                right: (width - 12).max(13),
                bottom,
            });
        }
    }

    unsafe fn show_source(&mut self, source: bool) {
        if let Some(text) = &self.document.source {
            if source {
                if let Some(find) = &self.find {
                    let _ = find.control.Stop();
                }
                let text = text.replace("\r\n", "\n").replace('\n', "\r\n");
                SetWindowTextW(self.source, wide(&text).as_ptr());
            }
            self.showing_source = source;
            if let Some(browser) = &self.browser {
                let _ = browser.0.SetIsVisible(!source);
            }
            ShowWindow(self.source, if source { SW_SHOW } else { SW_HIDE });
            ShowWindow(self.source_caption, if source { SW_SHOW } else { SW_HIDE });
            SetWindowTextW(
                self.toggle,
                wide(if source { PREVIEW_LABEL } else { SOURCE_LABEL }).as_ptr(),
            );
            self.focus_document();
        }
    }

    unsafe fn finish_browser(&mut self, window: HWND) {
        let result = self.result.borrow_mut().take();
        if let Some(Ok(browser)) = result {
            let find = self.document.pdf.is_none().then(|| DocumentFind::for_browser(&browser).ok()).flatten();
            if configure(&browser, window, &self.document, self.bindings.clone(), self.can_convert, find.is_some()).is_ok() {
                self.find = find;
                self.browser = Some(browser);
                self.resize(window);
                return;
            }
        }
        self.show_unavailable();
    }

    unsafe fn show_unavailable(&mut self) {
        self.find = None;
        drop(self.browser.take());
        if self.document.source.is_some() {
            self.show_source(true);
            self.nvda.speak_non_interrupting(
                "Podgląd przeglądarkowy jest niedostępny. Pokazuję źródło.",
            );
        } else if self.document.pdf.is_some() {
            self.nvda.speak(&format!("Podgląd obrazu PDF jest niedostępny. {READ_PDF_SHORTCUT} odczytuje tekst PDF."));
            SetFocus(self.toggle);
        } else {
            self.nvda.speak("Podgląd przeglądarkowy jest niedostępny. W panelu można otworzyć plik przez Enter.");
            self.ended = true;
        }
    }
}

unsafe extern "system" fn window_proc(
    window: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    if msg == WM_NCCREATE {
        let data = &*(lparam as *const windows_sys::Win32::UI::WindowsAndMessaging::CREATESTRUCTW);
        SetWindowLongPtrW(window, GWLP_USERDATA, data.lpCreateParams as isize);
        return DefWindowProcW(window, msg, wparam, lparam);
    }
    if msg == WM_NCDESTROY {
        SetWindowLongPtrW(window, GWLP_USERDATA, 0);
    }
    let ptr = GetWindowLongPtrW(window, GWLP_USERDATA) as *mut View<'_>;
    if let Some(view) = ptr.as_mut() {
        match msg {
            WM_CREATE => return if view.create(window) { 0 } else { -1 },
            WM_SIZE => view.resize(window),
            WM_CLOSE => view.ended = true,
            BROWSER_READY => view.finish_browser(window),
            BROWSER_NAVIGATED => {
                if wparam == 0 {
                    view.show_unavailable();
                } else {
                    view.ready = true;
                    if view.scroll > 0 && let Some(browser) = &view.browser
                        && let Ok(web) = browser.0.CoreWebView2() {
                        let script = format!("window.scrollTo(0,{})", view.scroll);
                        let _ = web.ExecuteScript(PCWSTR(wide(&script).as_ptr()), None);
                    }
                    if !view.toggle.is_null() {
                        EnableWindow(view.toggle, 1);
                    }
                    let focus = GetFocus();
                    if focus == view.close
                        || ((focus == window || focus.is_null()) && GetForegroundWindow() == window)
                    {
                        view.focus_document();
                    }
                }
            }
            TOOLBAR_FOCUS => {
                let next = if wparam == 0 {
                    view.toolbar().next()
                } else {
                    view.toolbar().next_back()
                };
                if let Some(next) = next {
                    SetFocus(next);
                }
            }
            WM_COMMAND => match loword(wparam as u32) {
                CLOSE => view.ended = true,
                CONVERT if view.can_convert => {
                    view.convert = true;
                }
                TOGGLE if view.ready => {
                    view.show_source(!view.showing_source);
                    if !view.showing_source {
                        view.nvda.speak_non_interrupting(PREVIEW_LABEL);
                    }
                }
                READ_PDF if view.document.pdf.is_some() => view.read_pdf = true,
                PDF_ACTIONS if view.document.pdf.is_some() => view.pdf_actions = true,
                FIND if view.find_available() => view.find_requested = true,
                HELP => {
                    let mut lines = Vec::new();
                    if view.document.pdf.is_some() {
                        if view.ready {
                            lines.push("Shift+Tab z przycisku „Pokaż tekst PDF” przechodzi do oryginału. Odczyt w tym widoku zależy od dokumentu i czytnika PDF.".to_owned());
                        }
                    } else if view.showing_source {
                        lines.push("Strzałki – czytaj źródło. Ctrl z lewą lub prawą strzałką przechodzi po słowach. Ctrl+C kopiuje zaznaczony tekst.".to_owned());
                    } else if view.ready {
                        lines.extend([
                            "NVDA+Spacja – przełącz tryb przeglądania i tryb formularza w podglądzie.".to_owned(),
                            "NVDA+Ctrl+F – znajdź tekst i przenieś kursor NVDA do dopasowania w trybie przeglądania. NVDA+F3 i NVDA+Shift+F3 przechodzą między dopasowaniami.".to_owned(),
                            "W trybie przeglądania lewa i prawa strzałka przechodzą po znakach, a z Ctrl po słowach. Góra i dół przechodzą po wierszach, a z Ctrl po akapitach.".to_owned(),
                            "P – akapit. H – nagłówek. K – link. L – lista. I – element listy. T – tabela. G – grafika. Shift z literą przechodzi wstecz.".to_owned(),
                        ]);
                        if view.find_available() {
                            lines.push(format!("{FIND_SHORTCUT} – otwórz wyszukiwanie tekstu w podglądzie."));
                        }
                        lines.push("F7 – włącz lub wyłącz kursor tekstowy przeglądarki do czytania i zaznaczania tekstu w trybie formularza.".to_owned());
                        if view.document.has_pdf_outline {
                            lines.push("Spis treści PDF – przejdź do odsyłacza klawiszem K w trybie przeglądania lub klawiszem Tab. Enter przenosi na wskazaną stronę.".to_owned());
                        }
                        if view.document.has_pdf_page_links {
                            lines.push("Odsyłacze w tekście PDF – wybierz link klawiszem K w trybie przeglądania lub klawiszem Tab. Enter przenosi na początek wskazanej strony w widoku tekstowym.".to_owned());
                        }
                    }
                    lines.push(if view.from_pdf_preview {
                        "Escape – wróć do podglądu PDF.".to_owned()
                    } else {
                        "Escape – zamknij podgląd i wróć do pliku.".to_owned()
                    });
                    if view.can_convert {
                        let label = view.bindings.labels(PanelAction::ConvertDocument);
                        if !label.is_empty() {
                            let formats = if view.document.pdf.is_some() || view.from_pdf_preview {
                                pdf_output_help()
                            } else {
                                "Okno konwersji podaje dostępne formaty tego pliku."
                            };
                            lines.push(format!("{label} – konwertuj dokument. {formats} Dla TXT i Markdown wybierz kodowanie i końce wierszy. Przy konwersji z PDF do TXT możesz pominąć stałe nagłówki i stopki. Po konwersji lub anulowaniu wrócisz do podglądu."));
                        }
                        lines.push("Tab – przejdź do przycisku Konwertuj.".to_owned());
                    }
                    if view.document.pdf.is_some() {
                        let keys = view.bindings.labels(PanelAction::CommandPalette);
                        if !keys.is_empty() {
                            lines.push(format!("{keys} – otwórz polecenia podglądu PDF."));
                        }
                        lines.push(format!("{READ_PDF_SHORTCUT} lub przycisk „{READ_PDF_LABEL}” – otwórz widok tekstu z nawigacją NVDA. W tym widoku NVDA+Spacja przełącza tryb przeglądania i formularza. {READ_PDF_DESCRIPTION}"));
                    }
                    if view.document.source.is_some() && view.ready {
                        lines.push("Ctrl+U – przełącz „Źródło” i „Podgląd” w HTML lub Markdown.".to_owned());
                    }
                    show_info_prompt(window, "Skróty podglądu dokumentu", lines, Some(view.nvda));
                }
                _ => {}
            },
            _ => return DefWindowProcW(window, msg, wparam, lparam),
        }
        return 0;
    }
    DefWindowProcW(window, msg, wparam, lparam)
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_LEFT, VK_RIGHT};

    #[test]
    fn document_find_is_scoped_to_the_rendered_view_with_a_supported_runtime() {
        let key = u16::from(b'F');
        assert_eq!(document_find_command(key, Modifiers::CONTROL_SHIFT, true), Some(FIND));
        assert_eq!(document_find_command(key, Modifiers::CONTROL_SHIFT, false), None);
        assert_eq!(document_find_command(key, Modifiers::CONTROL, true), None);
    }

    #[test]
    fn document_window_leaves_text_navigation_and_nvda_shortcuts_to_the_reader() {
        for has_source in [false, true] {
            assert_eq!(
                command_for_key(VK_LEFT, Modifiers::CONTROL, has_source, false),
                None
            );
            assert_eq!(
                command_for_key(VK_RIGHT, Modifiers::CONTROL, has_source, false),
                None
            );
            assert_eq!(command_for_key(0x20, Modifiers::NONE, has_source, false), None);
            assert_eq!(command_for_key(0x20, Modifiers::SHIFT, has_source, false), None);
            assert_eq!(command_for_key(0x48, Modifiers::NONE, has_source, false), None);
            assert_eq!(command_for_key(0x4B, Modifiers::NONE, has_source, false), None);
            assert_eq!(
                command_for_key(VK_ESCAPE, Modifiers::NONE, has_source, false),
                Some(CLOSE)
            );
        }
        assert_eq!(
            command_for_key(0x55, Modifiers::CONTROL, true, false),
            Some(TOGGLE)
        );
        assert_eq!(command_for_key(0x55, Modifiers::CONTROL, false, false), None);
    }

    #[test]
    fn pdf_preview_actions_are_scoped_to_the_original_pdf_view() {
        let pandoc = crate::markdown_export::Engine::discover().is_some();
        let office = crate::office_filter::program().is_some();
        assert_eq!(pdf_output_help().contains("DOCX"), pandoc);
        assert_eq!(pdf_output_help().contains(" lub DOC "), pandoc && office);
        let bindings = Bindings::default();
        assert_eq!(command_for_key(0x54, Modifiers::CONTROL, false, true), Some(READ_PDF));
        assert_eq!(command_for_key(0x54, Modifiers::CONTROL, true, false), None);
        assert_eq!(command_for_key(0x54, Modifiers::ALT, false, true), None);
        for can_convert in [false, true] {
            assert_eq!(bound_command(&bindings, 0x4B, Modifiers::CONTROL_SHIFT, true, can_convert), Some(PDF_ACTIONS));
            assert_eq!(bound_command(&bindings, 0x4B, Modifiers::CONTROL_SHIFT, false, can_convert), None);
            assert_eq!(bound_command(&bindings, 0x4B, Modifiers::ALT_SHIFT, true, can_convert),
                can_convert.then_some(CONVERT));
        }
        assert_eq!(command_for_key(0x54, Modifiers::NONE, false, true), None);
        assert_eq!(command_for_key(0x20, Modifiers::NONE, false, true), None);
        assert_eq!(command_for_key(0x20, Modifiers::SHIFT, false, true), None);
    }
}
