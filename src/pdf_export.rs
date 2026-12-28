use std::cell::{Cell, RefCell};
use std::rc::Rc;
use std::sync::OnceLock;
use webview2_com::Microsoft::Web::WebView2::Win32::{
    GetAvailableCoreWebView2BrowserVersionString, ICoreWebView2,
};
use webview2_com::{
    CallDevToolsProtocolMethodCompletedHandler, NavigationCompletedEventHandler,
    NavigationStartingEventHandler, take_pwstr,
};
use windows::Win32::Foundation::RECT as WebRect;
use windows::core::{PCWSTR, PWSTR};
use windows_sys::Win32::Security::Cryptography::{CRYPT_STRING_BASE64, CRYPT_STRING_STRICT, CryptStringToBinaryA};
use windows_sys::Win32::UI::WindowsAndMessaging::{PM_REMOVE, PeekMessageW, WM_QUIT, WS_POPUP};

use super::document_window::{Browser, BrowserResult, start_browser};
use super::*;

// Keep the rendered PDF compatible with common A4 page settings while building
// both the tagged reading order and the heading outline in the same print job.
const PRINT_SETTINGS: &str = r#"{
    "paperWidth": 8.2677, "paperHeight": 11.6929,
    "marginTop": 0.65, "marginBottom": 0.65, "marginLeft": 0.65, "marginRight": 0.65,
    "displayHeaderFooter": false, "generateTaggedPDF": true, "generateDocumentOutline": true
}"#;
const PRINT_STYLE: &str = "<style>@media print { +    :root { color-scheme: light; } body { margin: 0; padding: 0; max-width: none; } +    h1,h2,h3,h4,h5,h6 { break-after: avoid-page; } th,td { overflow-wrap: anywhere; } +    a { color: #173c88; text-decoration: underline; } +    img { max-width: 100%; height: auto; } +    }</style></head>";

pub(super) fn available() -> bool {
    static AVAILABLE: OnceLock<bool> = OnceLock::new();
    *AVAILABLE.get_or_init(|| unsafe {
        let mut version = PWSTR::null();
        if GetAvailableCoreWebView2BrowserVersionString(PCWSTR::null(), &mut version).is_err() {
            return false;
        }
        let version = take_pwstr(version);
        !version.is_empty()
    })
}

struct HostWindow(HWND);

impl Drop for HostWindow {
    fn drop(&mut self) {
        unsafe { DestroyWindow(self.0) };
    }
}

pub(super) struct Renderer {
    web: ICoreWebView2,
    _browser: Browser,
    _host: HostWindow,
    _apartment: ComApartment,
}

impl Renderer {
    pub(super) fn new(canceled: &AtomicBool) -> io::Result<Self> {
        unsafe {
            let apartment = ComApartment::new()?;
            let hwnd = CreateWindowExW(
                0, wide("STATIC").as_ptr(), null(), WS_POPUP, 0, 0, 850, 1100,
                null_mut(), null_mut(), GetModuleHandleW(null()), null_mut(),
            );
            if hwnd.is_null() {
                return Err(io::Error::last_os_error());
            }
            let host = HostWindow(hwnd);
            let open = Rc::new(Cell::new(true));
            let result: BrowserResult = Rc::new(RefCell::new(None));
            start_browser(hwnd, "KonwersjaPDFWebView2", open.clone(), result.clone())
                .map_err(web_error)?;
            let browser = wait_for_callback(&result, canceled);
            open.set(false);
            let browser = browser?.map_err(web_error)?;
            browser.0.SetBounds(WebRect { left: 0, top: 0, right: 850, bottom: 1100 })
                .map_err(web_error)?;
            browser.0.SetIsVisible(false).map_err(web_error)?;
            let web = browser.0.CoreWebView2().map_err(web_error)?;
            let settings = web.Settings().map_err(web_error)?;
            settings.SetIsScriptEnabled(false).map_err(web_error)?;
            settings.SetAreHostObjectsAllowed(false).map_err(web_error)?;
            settings.SetIsWebMessageEnabled(false).map_err(web_error)?;
            Ok(Self { web, _browser: browser, _host: host, _apartment: apartment })
        }
    }

    pub(super) fn render(&self, html: &str, canceled: &AtomicBool) -> io::Result<Vec<u8>> {
        unsafe {
            let html = html.replacen("</head>", PRINT_STYLE, 1);
            // The file has to outlive the printing.
            let page = document_preview::page_file(&html)?;
            self.load_document(&html, page.as_ref().map(|page| page.url.as_str()), canceled)?;
            let result = Rc::new(RefCell::new(None));
            let completed = result.clone();
            let handler = CallDevToolsProtocolMethodCompletedHandler::create(Box::new(move |status, json| {
                *completed.borrow_mut() = Some(status.map(|()| json));
                Ok(())
            }));
            let method = wide("Page.printToPDF");
            let parameters = wide(PRINT_SETTINGS);
            self.web.CallDevToolsProtocolMethod(PCWSTR(method.as_ptr()), PCWSTR(parameters.as_ptr()), &handler)
                .map_err(web_error)?;
            // Tagging 30 000 paragraphs takes 45 seconds, and the time grows with their square.
            let response = wait_up_to(Duration::from_secs(600), &result, canceled)?.map_err(web_error)?;
            read_pdf_response(&response)
        }
    }

    unsafe fn load_document(&self, html: &str, file: Option<&str>, canceled: &AtomicBool) -> io::Result<()> {
        let mut starting_token = 0;
        let nav_id = Rc::new(Cell::new(None));
        let starting_id = nav_id.clone();
        let address = file.map(str::to_owned);
        self.web.add_NavigationStarting(
            &NavigationStartingEventHandler::create(Box::new(move |_, args| {
                if let Some(args) = args {
                    let mut uri = PWSTR::null();
                    args.Uri(&mut uri)?;
                    let uri = take_pwstr(uri);
                    if starting_id.get().is_none() && (uri == "about:blank" || uri.starts_with("data:text/html;") || address.as_ref() == Some(&uri)) {
                        let mut id = 0;
                        args.NavigationId(&mut id)?;
                        starting_id.set(Some(id));
                    } else {
                        args.SetCancel(true)?;
                    }
                }
                Ok(())
            })),
            &mut starting_token,
        ).map_err(web_error)?;
        let mut completed_token = 0;
        let result = Rc::new(RefCell::new(None));
        let completed = result.clone();
        let event = NavigationCompletedEventHandler::create(Box::new(move |_, args| {
            if let Some(args) = args {
                let mut id = 0;
                let mut success = false.into();
                args.NavigationId(&mut id)?;
                if nav_id.get() == Some(id) {
                    args.IsSuccess(&mut success)?;
                    *completed.borrow_mut() = Some(success.as_bool());
                }
            }
            Ok(())
        }));
        let loaded = self.web.add_NavigationCompleted(&event, &mut completed_token)
            .map_err(web_error).and_then(|()| {
                match file {
                    Some(address) => self.web.Navigate(PCWSTR(wide(address).as_ptr())),
                    None => self.web.NavigateToString(PCWSTR(wide(html).as_ptr())),
                }.map_err(web_error)
                    .and_then(|()| wait_for_callback(&result, canceled))
                    .and_then(|success| if success { Ok(()) } else {
                        Err(io::Error::other("WebView2 nie wczytał dokumentu do eksportu PDF."))
                    })
            });
        if completed_token != 0 {
            let _ = self.web.remove_NavigationCompleted(completed_token);
        }
        let _ = self.web.remove_NavigationStarting(starting_token);
        loaded
    }
}

fn web_error(error: windows::core::Error) -> io::Error {
    io::Error::other(format!("Eksport PDF w WebView2: {error}"))
}

unsafe fn wait_for_callback<T>(result: &RefCell<Option<T>>, canceled: &AtomicBool) -> io::Result<T> {
    wait_up_to(Duration::from_secs(30), result, canceled)
}

unsafe fn wait_up_to<T>(limit: Duration, result: &RefCell<Option<T>>, canceled: &AtomicBool) -> io::Result<T> {
    let deadline = Instant::now() + limit;
    loop {
        if canceled.load(Ordering::Acquire) {
            return Err(io::Error::from(io::ErrorKind::Interrupted));
        }
        if let Some(result) = result.borrow_mut().take() {
            return Ok(result);
        }
        if Instant::now() >= deadline {
            return Err(io::Error::new(io::ErrorKind::TimedOut, "WebView2 nie odpowiedział podczas eksportu PDF."));
        }
        let mut message: MSG = std::mem::zeroed();
        if PeekMessageW(&mut message, null_mut(), 0, 0, PM_REMOVE) != 0 {
            if message.message == WM_QUIT {
                return Err(io::Error::from(io::ErrorKind::Interrupted));
            }
            TranslateMessage(&message);
            DispatchMessageW(&message);
        } else {
            thread::sleep(Duration::from_millis(10));
        }
    }
}

fn read_pdf_response(response: &str) -> io::Result<Vec<u8>> {
    if response.len() > 64 * 1024 * 1024 {
        return Err(io::Error::other("Wynik PDF przekracza rozmiar obsługiwany przez eksport."));
    }
    let json: serde_json::Value = serde_json::from_str(response).map_err(io::Error::other)?;
    let data = json.get("data").and_then(serde_json::Value::as_str)
        .ok_or_else(|| io::Error::other("WebView2 nie zwrócił pliku PDF."))?;
    let pdf = decode_base64(data)?;
    if !pdf.starts_with(b"%PDF-") || !pdf.windows(b"/StructTreeRoot".len()).any(|part| part == b"/StructTreeRoot") {
        return Err(io::Error::other("WebView2 nie zwrócił PDF z drzewem znaczników."));
    }
    Ok(pdf)
}

fn decode_base64(data: &str) -> io::Result<Vec<u8>> {
    if data.is_empty() {
        return Err(io::Error::other("WebView2 zwrócił pusty plik PDF."));
    }
    let flags = CRYPT_STRING_BASE64 | CRYPT_STRING_STRICT;
    let mut length = 0;
    let decode = |buffer, length| unsafe {
        CryptStringToBinaryA(data.as_ptr(), data.len() as u32, flags, buffer, length, null_mut(), null_mut()) != 0
    };
    if !decode(null_mut(), &mut length) {
        return Err(io::Error::last_os_error());
    }
    let mut bytes = vec![0; length as usize];
    if !decode(bytes.as_mut_ptr(), &mut length) {
        return Err(io::Error::last_os_error());
    }
    bytes.truncate(length as usize);
    Ok(bytes)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    #[ignore = "Wymaga WebView2"]
    fn long_page_is_loaded_from_a_file_and_printed_whole() {
        let markup = format!("<p>{}</p>", "Zażółć gęślą jaźń. ".repeat(10)).repeat(10_000);
        let html = document_preview::text_document(document_preview::Format::Html, "Książka", &markup).unwrap();
        let canceled = AtomicBool::new(false);
        let pdf = Renderer::new(&canceled).unwrap().render(&html, &canceled).unwrap();
        assert!(pdf_extract::Document::load_mem(&pdf).unwrap().get_pages().len() > 500);
    }

    #[test]
    fn export_requests_tags_and_outline_and_rejects_an_untagged_response() {
        let settings: serde_json::Value = serde_json::from_str(PRINT_SETTINGS).unwrap();
        assert_eq!(settings["generateTaggedPDF"], true);
        assert_eq!(settings["generateDocumentOutline"], true);
        let response = |data: &str| serde_json::json!({ "data": data }).to_string();
        assert!(read_pdf_response(&response("JVBERi0xLjQgdW50YWdnZWQ=")).is_err());
        assert!(read_pdf_response(&response("JVBERi0xLjQgL1N0cnVjdFRyZWVSb290IDUgMCBS")).is_ok());
        assert!(read_pdf_response(&response("bm8gUERGIC9TdHJ1Y3RUcmVlUm9vdA==")).is_err());
    }
}
