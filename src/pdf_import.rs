use std::io::{Read, Write};
use std::os::windows::io::AsRawHandle;
use std::os::windows::process::CommandExt;
use std::process::{Command, Stdio};
use std::thread;
use std::time::{Duration, Instant};
use serde::{Deserialize, Serialize};

use windows_sys::Win32::System::JobObjects::AssignProcessToJobObject;

use super::{AtomicBool, CREATE_NO_WINDOW_FLAG, Ordering, Path, document_preview, document_preview::escape, fs, io,
    pdf_links, pdf_ocr, pdf_outline::{self, LinkTarget}, pdf_structure, pdf_text_layout, worker_process};

const WORKER: &str = "--amigafm-read-pdf";
const INPUT_LIMIT: u64 = 64 * 1024 * 1024;
const OUTPUT_LIMIT: usize = 8 * 1024 * 1024;
const WORKER_MEMORY: usize = 512 * 1024 * 1024;
const TIMEOUT: Duration = Duration::from_secs(90);
const NO_TEXT: &str = "OCR nie rozpoznał tekstu w tym pliku PDF.";
const RECOGNIZED: &str = "Tekst rozpoznany automatycznie.";

#[derive(Serialize, Deserialize)]
pub(super) struct PageText {
    pub(super) text: String,
    pub(super) recognized: bool,
    pub(super) links: Vec<pdf_links::Link>,
}

#[derive(Serialize, Deserialize)]
pub(super) struct PdfText {
    pages: Vec<PageText>,
    notice: Option<String>,
    markup: Option<String>,
    bookmarks: Vec<pdf_outline::Bookmark>,
    tagged_anchors: HashSet<u32>,
    pub(super) has_page_links: bool,
}

impl PdfText {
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
    let reply = serde_json::to_vec(&result).unwrap_or_default();
    let reply = if reply.len() > OUTPUT_LIMIT {
        serde_json::to_vec(&Err::<PdfText, _>("Tekst z PDF przekracza rozmiar obsługiwany przez konwersję."))
            .unwrap_or_default()
    } else {
        reply
    };
    Some(i32::from(io::stdout().write_all(&reply).is_err()))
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
    let mut pages = pdf_text_layout::read_pages(&document);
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
        pdf_ocr::fill_unreadable_pages(&bytes, &mut pages).err()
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
        let page_count = pages.len();
        for page in &mut pages {
            page.links.retain(|link| !matches!(link.target, LinkTarget::Page(number) if number as usize > page_count));
        }
        let internal = pages.iter().flat_map(|page| &page.links).any(|link| matches!(link.target, LinkTarget::Page(_)));
        (None, HashSet::new(), internal)
    };
    Ok(PdfText { pages, notice, markup, bookmarks: order.bookmarks, tagged_anchors, has_page_links })
}

pub(super) fn extract(path: &Path, canceled: &AtomicBool) -> io::Result<PdfText> {
    if canceled.load(Ordering::Acquire) {
        return Err(io::ErrorKind::Interrupted.into());
    }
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
    let reader = thread::spawn(move || {
        let mut bytes = Vec::new();
        output.take((OUTPUT_LIMIT + 1) as u64).read_to_end(&mut bytes)?;
        Ok::<_, io::Error>(bytes)
    });
    let start = Instant::now();
    let status = loop {
        if canceled.load(Ordering::Acquire) {
            break Err(io::ErrorKind::Interrupted.into());
        }
        if start.elapsed() >= TIMEOUT {
            break Err(io::Error::new(io::ErrorKind::TimedOut, "Odczyt tekstu PDF trwał zbyt długo."));
        }
        match child.try_wait() {
            Ok(Some(status)) => break Ok(status),
            Ok(None) => thread::sleep(Duration::from_millis(30)),
            Err(error) => break Err(error),
        }
    };
    drop(job);
    let _ = child.wait();
    let bytes = reader.join().map_err(|_| io::Error::other("Nie udało się odebrać tekstu z PDF."))??;
    if !status?.success() || bytes.len() > OUTPUT_LIMIT {
        return Err(io::Error::other("Nie udało się odczytać PDF. Plik może być uszkodzony lub przekraczać rozmiar obsługiwany przez konwersję."));
    }
    serde_json::from_slice::<Result<PdfText, String>>(&bytes)
        .map_err(io::Error::other)?.map_err(io::Error::other)
}

pub(super) fn clean_text(mut document: PdfText) -> String {
    let rows = document.pages.iter().map(|page| page.text.clone()).collect::<Vec<_>>();
    for (page, text) in document.pages.iter_mut().zip(crate::reading::clean(&rows)) {
        page.text = text;
    }
    into_text(&document)
}

pub(super) fn into_text(document: &PdfText) -> String {
    let mut output = String::new();
    if let Some(notice) = &document.notice {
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
        if page.text.trim().is_empty() {
            output.push_str("Brak tekstu na tej stronie.");
        } else {
            output.push_str(&page.text.trim().lines().collect::<Vec<_>>().join("\r\n"));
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
    output.push_str(&bookmarks);
    if let Some(notice) = &document.notice {
        output.push_str(&format!("<p>{}</p>\n", escape(notice)));
    }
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
            output.push_str("<p>Brak tekstu na tej stronie.</p>\n");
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
    fn markdown_keeps_pdf_page_links_and_their_anchors_when_reopened() {
        let document = PdfText {
            pages: Vec::new(),
            notice: None,
            markup: Some(r##"<p><a href="#pdf-strona-2">Zobacz rozdział</a></p><h2><span id="pdf-strona-2" tabindex="-1"></span>Rozdział</h2>"##.into()),
            bookmarks: Vec::new(),
            tagged_anchors: HashSet::from([2]),
            has_page_links: true,
        };
        let markdown = into_markdown("Przewodnik", &document).unwrap();
        assert!(markdown.contains("[Zobacz rozdział](#pdf-strona-2)"), "{markdown}");
        let reopened = document_preview::from_text(document_preview::Format::Markdown, "Przewodnik", markdown, false).unwrap();
        assert!(reopened.html.contains("href=\"#pdf-strona-2\""));
        assert!(reopened.html.contains("id=\"pdf-strona-2\""));
    }

    #[test]
    fn pdf_text_keeps_page_order_and_html_escapes_extracted_content() {
        let document = PdfText { pages: vec![
            PageText { text: "Łódź <tekst>\nDrugi wiersz.".into(), recognized: false, links: Vec::new() },
            PageText { text: String::new(), recognized: false, links: Vec::new() },
            PageText { text: "Ostatnia".into(), recognized: true, links: Vec::new() },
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
