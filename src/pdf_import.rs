use std::io::{BufRead, BufReader, Read, Write};
use std::os::windows::io::AsRawHandle;
use std::os::windows::process::CommandExt;
use std::process::{Command, Stdio};
use std::sync::{Arc, Mutex, MutexGuard, PoisonError, mpsc};
use std::thread;
use std::time::{Duration, Instant};
use serde::{Deserialize, Serialize};

use windows_sys::Win32::System::JobObjects::AssignProcessToJobObject;

use super::{AtomicBool, CREATE_NO_WINDOW_FLAG, Ordering, Path, PathBuf, document_preview, document_preview::escape, fs, io,
    pdf_links, pdf_ocr, pdf_outline::{self, LinkTarget}, pdf_structure, pdf_text_layout, transfer_io::LocalPathState, worker_process};

const WORKER: &str = "--amigafm-read-pdf";
const INPUT_LIMIT: u64 = 64 * 1024 * 1024;
const OUTPUT_LIMIT: usize = 48 * 1024 * 1024;
// Every page comes once or twice before the whole result.
const STREAM_LIMIT: u64 = 3 * OUTPUT_LIMIT as u64;
const WORKER_MEMORY: usize = 512 * 1024 * 1024;
// Counted from the last finished page.
const TIMEOUT: Duration = Duration::from_secs(90);
const SLOW_READ: Duration = Duration::from_secs(1);
const KEEP_TEXT: Duration = Duration::from_secs(3 * 60);
const NO_TEXT: &str = "OCR nie rozpoznał tekstu w tym pliku PDF.";
const NO_PAGE_TEXT: &str = "Brak tekstu na tej stronie.";
const UNREAD: &str = "Tej strony nie udało się odczytać.";
const RECOGNIZED: &str = "Tekst rozpoznany automatycznie.";

#[derive(Serialize, Deserialize)]
pub(super) struct PageText {
    pub(super) text: String,
    pub(super) recognized: bool,
    pub(super) unread: bool,
    pub(super) links: Vec<pdf_links::Link>,
}

#[derive(Serialize, Deserialize)]
pub(super) struct PdfText {
    pages: Vec<PageText>,
    // Of the document, also when only some of them were read.
    pub(super) total: usize,
    notice: Option<String>,
    markup: Option<String>,
    bookmarks: Vec<pdf_outline::Bookmark>,
    tagged_anchors: HashSet<u32>,
    pub(super) has_page_links: bool,
}

// The worker writes one message in a line.
#[derive(Deserialize)]
enum Message {
    Page { index: usize, total: usize, page: PageText },
    Done(Result<PdfText, String>),
}

pub(super) struct Reading<'a> {
    pub(super) canceled: &'a AtomicBool,
    // Cancellation gives the pages read so far instead of an error.
    pub(super) keep_pages: bool,
    pub(super) limit: Option<Duration>,
}

impl PdfText {
    // Set when some of the text is missing.
    pub(super) fn notice(&self) -> Option<&str> {
        self.notice.as_deref()
    }

    pub(super) fn text_pages(&self) -> impl Iterator<Item = &str> {
        self.pages.iter().map(|page| page.text.as_str())
    }

    pub(super) fn has_unreadable_pages(&self) -> bool {
        self.notice.is_some() || self.pages.iter().any(|page| page.text.trim().is_empty())
    }

    pub(super) fn uses_ocr(&self) -> bool {
        self.pages.iter().any(|page| page.recognized)
    }

    pub(super) fn has_outline(&self) -> bool {
        pdf_outline::target_pages(&self.bookmarks).into_iter().any(|page| self.has_anchor(page))
    }

    fn has_anchor(&self, page: u32) -> bool {
        self.markup.as_ref().map_or_else(
            || page as usize <= self.pages.len(),
            |_| self.tagged_anchors.contains(&page),
        )
    }
}

pub(super) fn worker_entry() -> Option<i32> {
    let mut args = std::env::args_os().skip(1);
    if args.next()? != WORKER {
        return None;
    }
    let mut start = [0];
    if io::stdin().read_exact(&mut start).is_err() || start != [1] {
        return Some(1);
    }
    let result = match args.next() {
        Some(path) if args.next().is_none() => read_pages(Path::new(&path)),
        _ => Err("Brak pliku PDF do odczytu.".into()),
    };
    let mut reply = serde_json::json!({ "Done": result }).to_string();
    if reply.len() > OUTPUT_LIMIT {
        let error = "Tekst z PDF przekracza rozmiar obsługiwany przez program.";
        reply = serde_json::json!({ "Done": { "Err": error } }).to_string();
    }
    Some(i32::from(send(&reply).is_err()))
}

fn send(message: &str) -> io::Result<()> {
    let mut output = io::stdout().lock();
    output.write_all(message.as_bytes())?;
    output.write_all(b"\n")?;
    output.flush()
}

fn send_page(index: usize, total: usize, page: &PageText) {
    // Without a reader the job ends this process, so the result does not matter.
    let _ = send(&serde_json::json!({ "Page": { "index": index, "total": total, "page": page } }).to_string());
}

fn read_pages(path: &Path) -> Result<PdfText, String> {
    let file = fs::File::open(path).map_err(|error| error.to_string())?;
    let metadata = file.metadata().map_err(|error| error.to_string())?;
    if !metadata.is_file() || metadata.len() > INPUT_LIMIT {
        return Err("Konwersja obsługuje pliki PDF o wielkości do 64 MB.".into());
    }
    let mut bytes = Vec::new();
    file.take(INPUT_LIMIT + 1).read_to_end(&mut bytes).map_err(|error| error.to_string())?;
    if bytes.len() as u64 > INPUT_LIMIT {
        return Err("Konwersja obsługuje pliki PDF o wielkości do 64 MB.".into());
    }
    let pdf_error = |error| format!("Nie można odczytać tekstu z PDF. {error}");
    let mut document = pdf_extract::Document::load_mem(&bytes).map_err(pdf_error)?;
    if document.is_encrypted() {
        document.decrypt("").map_err(pdf_error)?;
    }
    let mut pages = pdf_text_layout::read_pages(&document, send_page);
    // A scan may still contain selectable pagination. Require a substantial
    // image, and keep the original text if OCR fails or finds no new content.
    let originals=pages.iter().map(|p|p.text.clone()).collect::<Vec<_>>();
    let running=crate::reading::repeated(&originals);
    for (page,id) in pages.iter_mut().zip(document.get_pages().into_values()){
        if !page.text.trim().is_empty() && page.links.is_empty()
            && crate::reading::marginal_text(&page.text,&running)
            && document.get_page_images(id).is_ok_and(|images|images.iter().any(|img|img.width>=600 && img.height>=600 && img.width.saturating_mul(img.height)>=900_000)){
            page.text.clear();
        }
    }
    let mut notice = if pages.iter().any(|page| page.text.trim().is_empty()) {
        pdf_ocr::fill_unreadable_pages(&bytes, &mut pages, send_page).err()
    } else {
        None
    };
    for (page,original) in pages.iter_mut().zip(originals){
        if !original.trim().is_empty() && page.text!=original &&
            (page.text.trim().is_empty() || crate::reading::marginal_text(&page.text,&running)){
            page.text=original;
            page.recognized=false;
        }
    }
    if pages.len() < document.get_pages().len() && notice.is_none() {
        notice = Some("Nie udało się odczytać wszystkich stron PDF.".into());
    }
    if pages.iter().all(|page| page.text.trim().is_empty()) {
        return Err(notice.unwrap_or_else(|| NO_TEXT.into()));
    }
    let has_complete_text = !pages.iter().any(|page| page.recognized || page.text.trim().is_empty());
    let order = pdf_structure::analyze(&document, pages.len(), has_complete_text);
    let (markup, tagged_anchors, has_page_links) = if let Some(tagged) = order.tagged {
        for page in &mut pages {
            page.links.clear();
        }
        (Some(tagged.markup), tagged.anchors, tagged.has_page_links)
    } else {
        let internal = keep_reachable_links(&mut pages);
        (None, HashSet::new(), internal)
    };
    Ok(PdfText { total: pages.len(), pages, notice, markup, bookmarks: order.bookmarks, tagged_anchors, has_page_links })
}

// Tells whether any link to another page is left.
fn keep_reachable_links(pages: &mut [PageText]) -> bool {
    let page_count = pages.len();
    for page in &mut *pages {
        page.links.retain(|link| !matches!(link.target, LinkTarget::Page(number) if number as usize > page_count));
    }
    pages.iter().flat_map(|page| &page.links).any(|link| matches!(link.target, LinkTarget::Page(_)))
}

struct Recent {
    path: PathBuf,
    state: LocalPathState,
    text: Arc<PdfText>,
}

// Reading a scan and then converting it would otherwise recognize the same pages twice.
static RECENT: Mutex<Option<Recent>> = Mutex::new(None);

fn recent() -> MutexGuard<'static, Option<Recent>> {
    RECENT.lock().unwrap_or_else(PoisonError::into_inner)
}

fn recall(path: &Path, state: &LocalPathState) -> Option<Arc<PdfText>> {
    recent().as_ref().filter(|recent| recent.path == path && &recent.state == state).map(|recent| recent.text.clone())
}

fn remember(path: &Path, state: LocalPathState, text: &Arc<PdfText>, time: Duration) {
    let mut recent = recent();
    let kept = Arc::downgrade(text);
    // The lock is held until the text is stored, so even a short time cannot end too early.
    let expiry = thread::Builder::new().spawn(move || {
        thread::sleep(time);
        self::recent().take_if(|recent| std::ptr::eq(Arc::as_ptr(&recent.text), kept.as_ptr()));
    });
    if expiry.is_ok() {
        *recent = Some(Recent { path: path.to_path_buf(), state, text: text.clone() });
    }
}

// `progress` gets the number of pages read so far and the number of all pages.
pub(super) fn extract(
    path: &Path, reading: &Reading<'_>, progress: impl FnMut(usize, usize),
) -> io::Result<Arc<PdfText>> {
    if reading.canceled.load(Ordering::Acquire) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    let before = LocalPathState::read(path).ok().filter(LocalPathState::supports_undo);
    if let Some(text) = before.as_ref().and_then(|state| recall(path, state)) {
        return Ok(text);
    }
    let start = Instant::now();
    let text = Arc::new(extract_in_worker(path, reading, progress)?);
    if let Some(state) = before
        && text.notice.is_none()
        && start.elapsed() >= SLOW_READ
        && LocalPathState::read(path).is_ok_and(|after| after == state)
    {
        remember(path, state, &text, KEEP_TEXT);
    }
    Ok(text)
}

fn extract_in_worker(
    path: &Path, reading: &Reading<'_>, progress: impl FnMut(usize, usize),
) -> io::Result<PdfText> {
    let job = worker_process::limit_job(WORKER_MEMORY)?;
    let mut child = Command::new(std::env::current_exe()?)
        .arg(WORKER).arg(path)
        .stdin(Stdio::piped()).stdout(Stdio::piped()).stderr(Stdio::null())
        .creation_flags(CREATE_NO_WINDOW_FLAG)
        .spawn()?;
    if unsafe { AssignProcessToJobObject(job.as_raw_handle(), child.as_raw_handle()) } == 0 {
        let error = io::Error::last_os_error();
        let _ = child.kill();
        let _ = child.wait();
        return Err(error);
    }
    if let Err(error) = child.stdin.take().unwrap().write_all(&[1]) {
        drop(job);
        let _ = child.wait();
        return Err(error);
    }
    let output = child.stdout.take().unwrap();
    let (sender, messages) = mpsc::channel();
    let reader = thread::spawn(move || {
        for line in BufReader::new(output.take(STREAM_LIMIT)).lines() {
            let Some(message) = line.ok().and_then(|line| serde_json::from_str(&line).ok()) else { break; };
            if sender.send(message).is_err() { break; }
        }
    });
    let result = follow(&messages, reading, TIMEOUT, progress);
    drop(job);
    let _ = child.wait();
    let _ = reader.join();
    result
}

#[derive(Default)]
struct Received {
    pages: Vec<Option<PageText>>,
    done: usize,
}

impl Received {
    // A page without text comes again after OCR, only then it is finished.
    fn add(&mut self, index: usize, total: usize, page: PageText) {
        if self.pages.len() < total {
            self.pages.resize_with(total, || None);
        }
        let Some(slot) = self.pages.get_mut(index) else { return; };
        let finished = |page: &PageText| !page.unread;
        let again = slot.is_some();
        let before = slot.as_ref().is_some_and(finished);
        let page = PageText { unread: page.unread || !again && page.text.trim().is_empty(), ..page };
        self.done = self.done + usize::from(finished(&page)) - usize::from(before);
        *slot = Some(page);
    }

    fn into_partial(self, reason: &str) -> Option<PdfText> {
        let Self { pages, done } = self;
        let total = pages.len();
        let last = pages.iter().rposition(|page| page.as_ref().is_some_and(|page| !page.text.trim().is_empty()))?;
        let mut notice = format!("{reason} Odczytane strony: {done} z {total}.");
        if done == total {
            notice = format!("{reason} Tekst stron jest kompletny, ale bez nagłówków i spisu treści z dokumentu.");
        }
        let mut pages = pages.into_iter().take(last + 1).map(|page| page.unwrap_or_else(|| PageText {
            text: String::new(), recognized: false, unread: true, links: Vec::new(),
        })).collect::<Vec<_>>();
        let has_page_links = keep_reachable_links(&mut pages);
        Some(PdfText {
            pages, total, notice: Some(notice), markup: None, bookmarks: Vec::new(), tagged_anchors: HashSet::new(), has_page_links,
        })
    }
}

fn follow(
    messages: &mpsc::Receiver<Message>, reading: &Reading<'_>, patience: Duration, mut progress: impl FnMut(usize, usize),
) -> io::Result<PdfText> {
    let start = Instant::now();
    let mut last = start;
    let mut received = Received::default();
    let (reason, error) = loop {
        if reading.canceled.load(Ordering::Acquire) {
            if !reading.keep_pages {
                return Err(io::ErrorKind::Interrupted.into());
            }
            break ("Odczyt przerwano przed końcem.", io::ErrorKind::Interrupted.into());
        }
        if last.elapsed() >= patience || reading.limit.is_some_and(|limit| start.elapsed() >= limit) {
            break ("Odczyt trwał zbyt długo i został przerwany.",
                io::Error::new(io::ErrorKind::TimedOut, "Odczyt tekstu PDF trwał zbyt długo."));
        }
        match messages.recv_timeout(Duration::from_millis(30)) {
            Ok(Message::Page { index, total, page }) => {
                last = Instant::now();
                received.add(index, total, page);
                progress(received.done, total);
            }
            Ok(Message::Done(result)) => return result.map_err(io::Error::other),
            Err(mpsc::RecvTimeoutError::Timeout) => {}
            Err(mpsc::RecvTimeoutError::Disconnected) => break ("Odczyt zakończył się błędem.",
                io::Error::other("Nie udało się odczytać PDF. Plik może być uszkodzony lub zbyt duży.")),
        }
    };
    received.into_partial(reason).ok_or(error)
}

pub(super) fn clean_text(document: &PdfText) -> String {
    let rows = document.pages.iter().map(|page| page.text.clone()).collect::<Vec<_>>();
    render_text(document, &crate::reading::clean(&rows))
}

pub(super) fn into_text(document: &PdfText) -> String {
    render_text(document, &[])
}

fn render_text(document: &PdfText, cleaned: &[String]) -> String {
    let mut output = String::new();
    if let Some(notice) = &document.notice {
        output.push_str("Uwaga: ");
        output.push_str(notice);
        output.push_str("\r\n\r\n");
    }
    for (index, page) in document.pages.iter().enumerate() {
        if index != 0 {
            output.push_str("\r\n\r\n");
        }
        if document.pages.len() > 1 {
            output.push_str(&format!("Strona {}\r\n\r\n", index + 1));
        }
        if page.recognized {
            output.push_str(RECOGNIZED);
            output.push_str("\r\n\r\n");
        }
        let text = cleaned.get(index).unwrap_or(&page.text);
        if text.trim().is_empty() {
            output.push_str(if page.unread { UNREAD } else { NO_PAGE_TEXT });
        } else {
            output.push_str(&text.trim().lines().collect::<Vec<_>>().join("\r\n"));
        }
    }
    output
}

pub(super) fn into_html(title: &str, document: &PdfText) -> String {
    render_html(title, document, true)
}

pub(super) fn into_markdown(title: &str, document: &PdfText) -> io::Result<String> {
    let html = render_html(title, document, false);
    if document.has_page_links {
        document_preview::pdf_html_to_markdown(&html)
    } else {
        document_preview::html_to_markdown(&html)
    }
}

fn render_html(title: &str, document: &PdfText, navigation: bool) -> String {
    let bookmarks = if navigation {
        pdf_outline::html(&document.bookmarks, |page| document.has_anchor(page))
    } else {
        String::new()
    };
    if let Some(markup) = &document.markup {
        return format!(
            "<!doctype html>\n<html lang=\"pl\"><head><meta charset=\"utf-8\"><title>{}</title></head>\n\
             <body><main>{bookmarks}{markup}</main></body></html>\n",
            escape(title),
        );
    }
    let title = escape(title);
    let mut output = format!(
        "<!doctype html>\n<html lang=\"pl\"><head><meta charset=\"utf-8\"><title>{title}</title></head>\n\
         <body><main><h1>{title}</h1>\n"
    );
    if let Some(notice) = &document.notice {
        output.push_str(&format!("<p>Uwaga: {}</p>\n", escape(notice)));
    }
    output.push_str(&bookmarks);
    let mut targets = if navigation { pdf_outline::target_pages(&document.bookmarks) } else { HashSet::new() };
    targets.extend(document.pages.iter().flat_map(|page| &page.links).filter_map(|link| match link.target {
        LinkTarget::Page(number) => Some(number),
        LinkTarget::Uri(_) => None,
    }));
    for (index, page) in document.pages.iter().enumerate() {
        let number = (index + 1) as u32;
        if targets.contains(&number) {
            let anchor = pdf_outline::page_anchor(number);
            if navigation {
                let _ = writeln!(output, "<section><h2 id=\"{anchor}\" tabindex=\"-1\">Strona {number}</h2>");
            } else {
                let _ = writeln!(output, "<section><h2><span id=\"{anchor}\" tabindex=\"-1\"></span>Strona {number}</h2>");
            }
        } else {
            let _ = writeln!(output, "<section><h2>Strona {number}</h2>");
        }
        if page.recognized {
            output.push_str(&format!("<p>{RECOGNIZED}</p>\n"));
        }
        if page.text.trim().is_empty() {
            let _ = writeln!(output, "<p>{}</p>", if page.unread { UNREAD } else { NO_PAGE_TEXT });
        }
        pdf_links::write_text(&mut output, &page.text, &page.links);
        output.push_str("</section>\n");
    }
    output.push_str("</main></body></html>\n");
    output
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn slow_result_is_reused_only_for_the_same_file_and_released() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join("Skan.pdf");
        fs::write(&path, "first").unwrap();
        let state = LocalPathState::read(&path).unwrap();
        let text = Arc::new(PdfText {
            total: 0, pages: Vec::new(), notice: None, markup: None, bookmarks: Vec::new(),
            tagged_anchors: HashSet::new(), has_page_links: false,
        });
        remember(&path, state, &text, Duration::from_secs(600));
        let extract = |canceled| {
            let canceled = AtomicBool::new(canceled);
            extract(&path, &Reading { canceled: &canceled, keep_pages: true, limit: None }, |_, _| {})
        };
        assert!(Arc::ptr_eq(&extract(false).unwrap(), &text));
        assert!(extract(true).is_err());
        assert!(recall(&folder.path().join("Inny.pdf"), &LocalPathState::read(&path).unwrap()).is_none());
        fs::write(&path, "second version").unwrap();
        assert!(recall(&path, &LocalPathState::read(&path).unwrap()).is_none());

        remember(&path, LocalPathState::read(&path).unwrap(), &text, Duration::ZERO);
        let start = Instant::now();
        while recent().is_some() {
            assert!(start.elapsed() < Duration::from_secs(30));
            thread::sleep(Duration::from_millis(10));
        }
        assert_eq!(Arc::strong_count(&text), 1);
    }

    fn page(index: usize, total: usize, text: &str) -> Message {
        // The same shape as the worker writes.
        let page = PageText { text: text.into(), recognized: false, unread: false, links: Vec::new() };
        serde_json::from_value(serde_json::json!({ "Page": { "index": index, "total": total, "page": page } })).unwrap()
    }

    #[test]
    fn interrupted_reading_keeps_and_describes_the_finished_pages() {
        let canceled = AtomicBool::new(false);
        let reading = |keep_pages| Reading { canceled: &canceled, keep_pages, limit: None };
        // A scan of four pages: first all without text, then two of them recognized.
        let scan = || {
            let (sender, messages) = mpsc::channel();
            for index in 0..4 { sender.send(page(index, 4, "")).unwrap(); }
            for (index, text) in [(0, "Pierwsza"), (1, ""), (2, "Trzecia")] { sender.send(page(index, 4, text)).unwrap(); }
            (sender, messages)
        };
        let (_sender, messages) = scan();
        let mut seen = Vec::new();
        let stalled = follow(&messages, &reading(false), Duration::from_millis(200), |done, total| seen.push((done, total))).unwrap();
        assert_eq!(seen[3..], [(0, 4), (1, 4), (2, 4), (3, 4)]);
        assert_eq!(stalled.notice(), Some("Odczyt trwał zbyt długo i został przerwany. Odczytane strony: 3 z 4."));
        assert_eq!(stalled.text_pages().collect::<Vec<_>>(), ["Pierwsza", "", "Trzecia"]);
        let html = into_html("Skan", &stalled);
        assert!(html.contains("<h1>Skan</h1>\n<p>Uwaga: Odczyt trwał") && html.contains(NO_PAGE_TEXT) && !html.contains(UNREAD));
        assert!(into_text(&stalled).starts_with("Uwaga: Odczyt trwał"));

        let (sender, messages) = scan();
        drop(sender);
        assert!(follow(&messages, &reading(false), TIMEOUT, |_, _| {}).unwrap().notice().unwrap().starts_with("Odczyt zakończył się błędem."));

        // Cancellation after three pages, once with and once without the pages.
        for keep in [true, false] {
            canceled.store(false, Ordering::Release);
            let (_sender, messages) = scan();
            let result = follow(&messages, &reading(keep), TIMEOUT, |done, _| canceled.store(done == 3, Ordering::Release));
            assert_eq!(result.is_ok(), keep);
        }
        canceled.store(false, Ordering::Release);

        let (sender, messages) = mpsc::channel();
        sender.send(page(0, 2, "")).unwrap();
        let error = follow(&messages, &reading(true), Duration::from_millis(100), |_, _| {}).err().unwrap();
        assert_eq!(error.kind(), io::ErrorKind::TimedOut);
        sender.send(Message::Done(Err(NO_TEXT.into()))).unwrap();
        assert_eq!(follow(&messages, &reading(true), TIMEOUT, |_, _| {}).err().unwrap().to_string(), NO_TEXT);
    }

    #[test]
    fn time_is_counted_from_the_last_page_and_unread_pages_are_marked() {
        let canceled = AtomicBool::new(false);
        let (sender, messages) = mpsc::channel();
        let worker = thread::spawn(move || {
            for index in 0..6 {
                thread::sleep(Duration::from_millis(250));
                sender.send(page(index, 9, if index == 2 { "" } else { "Tekst" })).unwrap();
            }
            sender
        });
        let reading = Reading { canceled: &canceled, keep_pages: false, limit: None };
        // The whole takes longer than the patience for a single page.
        let text = follow(&messages, &reading, Duration::from_secs(1), |_, _| {}).unwrap();
        drop(worker.join());
        assert_eq!(text.pages.len(), 6);
        assert!(text.notice().unwrap().ends_with("Odczytane strony: 5 z 9."));
        assert!(into_html("T", &text).contains("<h2>Strona 3</h2>\n<p>Tej strony nie udało się odczytać.</p>"));

        let (sender, messages) = mpsc::channel();
        for index in 0..2 { sender.send(page(index, 2, "Tekst")).unwrap(); }
        let reading = Reading { limit: Some(Duration::from_millis(100)), ..reading };
        assert!(follow(&messages, &reading, TIMEOUT, |_, _| {}).unwrap().notice().unwrap().contains("Tekst stron jest kompletny"));
    }

    #[test]
    fn markdown_keeps_pdf_page_links_and_their_anchors_when_reopened() {
        let document = PdfText {
            total: 0,
            pages: Vec::new(),
            notice: None,
            markup: Some(r##"<p><a href="#pdf-strona-2">Zobacz rozdział</a></p><h2><span id="pdf-strona-2" tabindex="-1"></span>Rozdział</h2>"##.into()),
            bookmarks: Vec::new(),
            tagged_anchors: HashSet::from([2]),
            has_page_links: true,
        };
        let markdown = into_markdown("Przewodnik", &document).unwrap();
        assert!(markdown.contains("[Zobacz rozdział](#pdf-strona-2)"), "{markdown}");
        let reopened = document_preview::from_text(document_preview::Format::Markdown, "Przewodnik",
            super::super::text_decoding::decode(markdown.as_bytes(), false, false), false).unwrap();
        assert!(reopened.html.contains("href=\"#pdf-strona-2\""));
        assert!(reopened.html.contains("id=\"pdf-strona-2\""));
    }

    #[test]
    fn pdf_text_keeps_page_order_and_html_escapes_extracted_content() {
        let document = PdfText { total: 2, pages: vec![
            PageText { text: "Łódź <tekst>\nDrugi wiersz.".into(), recognized: false, unread: false, links: Vec::new() },
            PageText { text: String::new(), recognized: false, unread: false, links: Vec::new() },
            PageText { text: "Ostatnia".into(), recognized: true, unread: false, links: Vec::new() },
        ], notice: None, markup: None, bookmarks: Vec::new(), tagged_anchors: HashSet::new(), has_page_links: false };
        let text = into_text(&document);
        assert_eq!(text, "Strona 1\r\n\r\nŁódź <tekst>\r\nDrugi wiersz.\r\n\r\nStrona 2\r\n\r\nBrak tekstu na tej stronie.\r\n\r\nStrona 3\r\n\r\nTekst rozpoznany automatycznie.\r\n\r\nOstatnia");
        let html = into_html("Próba & opis.pdf", &document);
        assert!(html.contains("<h1>Próba &amp; opis.pdf</h1>"));
        assert!(html.contains("<h2>Strona 1</h2>\n<p>Łódź &lt;tekst&gt;<br>\nDrugi wiersz.</p>"));
        assert!(html.contains("<h2>Strona 2</h2>\n<p>Brak tekstu na tej stronie.</p>"));
        assert!(html.contains("<h2>Strona 3</h2>\n<p>Tekst rozpoznany automatycznie.</p>"));
    }
}
use std::collections::HashSet;
use std::fmt::Write as _;
