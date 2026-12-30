use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::cell::RefCell;
use std::fmt::Write as _;
use std::io::{self, Read, Seek};
use std::path::{Path, PathBuf};
use std::sync::Arc;

use pulldown_cmark::{Options, Parser, html};
use html5ever::tokenizer::{BufferQueue, TagKind, Token, TokenSink, TokenSinkResult, Tokenizer};
use roxmltree::{Document as Xml, Node, ParsingOptions};
use zip::ZipArchive;
use super::transfer_io::WorkingFile;

const XML_LIMIT: u64 = 4 * 1024 * 1024;
pub(super) const HTML_LIMIT: usize = 900 * 1024;
pub(super) const REMOTE_DOCX_LIMIT: usize = 16 * 1024 * 1024;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Format {
    PlainText,
    Html,
    Markdown,
    Word,
    LegacyWord,
    Pdf,
    Epub,
    OpenDocument,
    RichText,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum ConversionTarget {
    Html,
    Markdown,
    PlainText,
    Pdf,
    Audio(super::audio_conversion::AudioFormat),
    Image(super::image_conversion::ImageFormat),
    Word,
    LegacyWord,
    Epub,
}

impl ConversionTarget {
    pub(super) fn extension(self) -> &'static str {
        match self {
            Self::Html => "html",
            Self::Markdown => "md",
            Self::PlainText => "txt",
            Self::Pdf => "pdf",
            Self::Word => "docx",
            Self::LegacyWord => "doc",
            Self::Epub => "epub",
            Self::Audio(format) => format.extension(),
            Self::Image(format) => format.extension(),
        }
    }

    pub(super) fn label(self) -> &'static str {
        match self {
            Self::Html => "HTML",
            Self::Markdown => "Markdown (MD)",
            Self::PlainText => "Tekst (TXT)",
            Self::Pdf => "PDF z nawigacją",
            Self::Word => "Dokument programu Word (DOCX)",
            Self::LegacyWord => "Word 97–2003 (DOC)",
            Self::Epub => "Książka elektroniczna (EPUB)",
            Self::Audio(format) => format.label(),
            Self::Image(format) => format.label(),
        }
    }
}

impl Format {
    pub(super) fn for_path(path: &Path) -> Option<Self> {
        match path.extension()?.to_str()?.to_ascii_lowercase().as_str() {
            "txt" => Some(Self::PlainText),
            "html" | "htm" | "xhtml" => Some(Self::Html),
            "md" | "markdown" => Some(Self::Markdown),
            "docx" => Some(Self::Word),
            "doc" => Some(Self::LegacyWord),
            "pdf" => Some(Self::Pdf),
            "epub" => Some(Self::Epub),
            "odt" => Some(Self::OpenDocument),
            "rtf" => Some(Self::RichText),
            _ => None,
        }
    }

    pub(super) fn convertible(path: &Path) -> Option<Self> {
        Self::for_path(path).filter(|format| !format.conversion_targets().is_empty())
    }

    pub(super) fn conversion_targets(self) -> &'static [ConversionTarget] {
        use ConversionTarget::{Html, Markdown, PlainText};
        match self {
            Self::PlainText => &[Html, Markdown],
            Self::Word | Self::Epub => &[Html, Markdown, PlainText],
            Self::Html => &[PlainText, Markdown],
            Self::Markdown => &[Html, PlainText],
            Self::Pdf => &[PlainText, Html, Markdown],
            Self::LegacyWord | Self::OpenDocument | Self::RichText => &[Html, Markdown, PlainText],
        }
    }

    pub(super) fn pandoc_reader(self) -> Option<&'static str> {
        match self {
            Self::OpenDocument => Some("odt"),
            Self::RichText => Some("rtf"),
            _ => None,
        }
    }
}

pub(super) struct Document {
    pub html: String,
    pub source: Option<String>,
    pub pdf: Option<PdfSource>,
    pub complete: bool,
    pub has_pdf_outline: bool,
    pub has_pdf_page_links: bool,
}

pub(super) struct PdfSource {
    pub file: Arc<WorkingFile>,
    pub url: url::Url,
}

pub(super) fn from_pdf(path: PathBuf, temporary: bool) -> io::Result<Document> {
    let file = WorkingFile { path, temporary };
    let url = url::Url::from_file_path(&file.path)
        .map_err(|_| io::Error::other("Podgląd PDF potrzebuje pełnej ścieżki pliku."))?;
    Ok(Document {
        html: String::new(),
        source: None,
        pdf: Some(PdfSource { file: Arc::new(file), url }),
        complete: true,
        has_pdf_outline: false,
        has_pdf_page_links: false,
    })
}

#[path = "html_encoding.rs"]
mod html_encoding;

pub(super) fn html_source(bytes: &[u8], shortened: bool) -> io::Result<String> {
    // A shortened preview may stop in the middle of a character.
    for cut in 0..=if shortened { 3.min(bytes.len()) } else { 0 } {
        if let Some(text) = html_encoding::decode_html(&bytes[..bytes.len() - cut]) {
            return Ok(text.into_owned());
        }
    }
    Err(io::Error::other("Nie można odczytać tekstu HTML. Sprawdź deklarację kodowania lub zapisz kopię w UTF-8."))
}

pub(super) fn from_text(
    format: Format,
    title: &str,
    source: String,
    shortened: bool,
) -> io::Result<Document> {
    let markup = match format {
        Format::Html => source.clone(),
        // The span keeps the leading text newline on subsequent HTML parses.
        Format::PlainText => format!("<pre><span>{}</span></pre>", escape(&source)),
        Format::Markdown => markdown_to_html(&source),
        Format::Word | Format::LegacyWord | Format::Pdf | Format::Epub | Format::OpenDocument | Format::RichText => {
            return Err(io::Error::other(
                "Ten format wymaga podglądu bezpośrednio z pliku.",
            ));
        }
    };
    build_document(title, &markup, Some(source), shortened)
}

pub(super) fn preview_working_file(
    name: &str,
    write: impl FnOnce(&mut std::fs::File) -> io::Result<()>,
) -> io::Result<WorkingFile> {
    let path = super::unique_temp_file_path("AmigaFmPreview", name)?;
    let mut file = std::fs::File::create_new(&path)?;
    let working = WorkingFile { path, temporary: true };
    let result = write(&mut file);
    drop(file);
    result.map(|()| working)
}

pub(super) fn from_rendered_html(title: &str, html: &str) -> io::Result<Document> {
    build_document(title, html, None, false)
}

#[path = "markdown_metadata.rs"]
mod markdown_metadata;

fn markdown_to_html(source: &str) -> String {
    render_markdown(source, true)
}

fn render_markdown(source: &str, mathml: bool) -> String {
    let header = markdown_metadata::read(source);
    let options = Options::ENABLE_TABLES
        | Options::ENABLE_STRIKETHROUGH
        | Options::ENABLE_TASKLISTS
        | Options::ENABLE_FOOTNOTES
        | Options::ENABLE_HEADING_ATTRIBUTES;
    let mut markup = String::new();
    let body = if let Some(header) = header {
        let label = escape(&header.label()).replace('\n', "<br>");
        markup.push_str(&format!("<p>{label}</p>\n"));
        &source[header.end..]
    } else {
        source
    };
    // pulldown-cmark treats lone CR as inline text. Normalize the renderer's
    // input only, leaving the original document and its encoding untouched.
    let normalized;
    let body = if body.contains('\r') {
        normalized = body.replace("\r\n", "\n").replace('\r', "\n");
        &normalized
    } else {
        body
    };
    use pulldown_cmark::{Event, Tag, TagEnd};
    let mut images = 0usize;
    let events = Parser::new_ext(body, options | Options::ENABLE_MATH)
        .into_offset_iter()
        .map(|(event, range)| {
            match &event {
                Event::Start(Tag::Image { .. }) => images += 1,
                Event::End(TagEnd::Image) => images = images.saturating_sub(1),
                Event::InlineMath(tex) | Event::DisplayMath(tex) => {
                    let block = matches!(event, Event::DisplayMath(_));
                    if mathml
                        && images == 0
                        && let Some(math) = crate::formula::convert(tex, block, body[range.end..].chars().next())
                    {
                        return Event::InlineHtml(math.into());
                    }
                    return Event::Text(body[range].into());
                }
                _ => {}
            }
            event
        });
    html::push_html(&mut markup, events);
    markup
}

pub(super) fn convert_text(
    format: Format,
    target: ConversionTarget,
    title: &str,
    source: String,
) -> io::Result<String> {
    match (format, target) {
        (Format::Html, ConversionTarget::PlainText) => Ok(html_to_text(&source)),
        (Format::Html, ConversionTarget::Markdown) => html_to_markdown(&source),
        (Format::PlainText, ConversionTarget::Markdown) => {
            let normalized = source.replace("\r\n", "\n").replace('\r', "\n");
            let mut markup = String::new();
            for paragraph in normalized.split("\n\n") {
                markup.push_str("<p>");
                markup.push_str(&escape(paragraph).replace('\n', "<br>"));
                markup.push_str("</p>");
            }
            html_to_markdown(&markup)
        }
        (Format::Markdown, ConversionTarget::PlainText) => {
            Ok(html_to_text(&render_markdown(&source,false)))
        }
        (Format::PlainText | Format::Markdown, ConversionTarget::Html) => {
            Ok(from_text(format, title, source, false)?.html)
        }
        _ => Err(io::Error::other("Wybrany format docelowy jest niedostępny.")),
    }
}

pub(super) fn html_to_markdown(markup: &str) -> io::Result<String> {
    markdown_converter().build().convert(clean_html(markup).to_string())
}

pub(super) fn pdf_html_to_markdown(markup: &str) -> io::Result<String> {
    use htmd::element_handler::{Element, Handlers};

    markdown_converter()
        .add_handler(vec!["span"], |handlers: &dyn Handlers, element: &Element| {
            let page = element.node.attr("id")
                .and_then(|id| id.strip_prefix("pdf-strona-")?.parse::<u32>().ok());
            if let Some(page) = page {
                let anchor = super::pdf_outline::page_anchor(page);
                Some(format!("<span id=\"{anchor}\" tabindex=\"-1\"></span>").into())
            } else {
                handlers.fallback(element)
            }
        })
        .build()
        .convert(clean_html(markup).to_string())
}

fn markdown_converter() -> htmd::HtmlToMarkdownBuilder {
    htmd::HtmlToMarkdown::builder()
        .options(htmd::options::Options { pad_table_cells: false, ..Default::default() })
}

fn build_document(
    title: &str,
    markup: &str,
    source: Option<String>,
    shortened: bool,
) -> io::Result<Document> {
    if markup.len() > HTML_LIMIT {
        return Err(io::Error::other(
            "Dokument przekracza rozmiar obsługiwany przez podgląd.",
        ));
    }
    let body = clean_html(markup);
    let status = if shortened {
        "<p>Pokazano początek pliku.</p>"
    } else {
        ""
    };
    let title = escape(title);
    let html = format!(
        "<!doctype html><html lang=\"pl\"><head><meta charset=\"utf-8\">\
         <meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\">\
         <meta name=\"referrer\" content=\"no-referrer\"><title>{title}</title>\
         <style>:root{{color-scheme:light dark}}body{{font:1rem/1.6 system-ui;margin:1.75rem auto;padding:0 1.25rem;max-width:76ch}}\
         a{{color:LinkText}}th,td{{border:1px solid GrayText;padding:.2rem .6rem}}table{{border-collapse:collapse}}pre{{white-space:pre-wrap}}</style>\
         </head><body><main>{body}{status}</main></body></html>"
    );
    if html.encode_utf16().count() > HTML_LIMIT {
        return Err(io::Error::other(
            "Dokument przekracza rozmiar obsługiwany przez podgląd.",
        ));
    }
    Ok(Document {
        html,
        source,
        pdf: None,
        complete: !shortened,
        has_pdf_outline: false,
        has_pdf_page_links: false,
    })
}

pub(super) fn html_for_offline_conversion(markup: &str) -> String {
    let mut sanitizer = html_sanitizer();
    for tag in ["img", "source", "video", "audio"] {
        sanitizer.rm_tag_attributes(tag, ["src", "srcset", "poster"]);
    }
    sanitizer.clean(markup).to_string()
}

fn clean_html(markup: &str) -> ammonia::Document {
    html_sanitizer().clean(markup)
}

fn html_sanitizer() -> ammonia::Builder<'static> {
    let mut sanitizer = ammonia::Builder::default();
    sanitizer
        .add_tags([
            "math","mrow","mi","mn","mo","mtext","mspace","ms","mfrac","msqrt","mroot","msub","msup",
            "msubsup","mover","munder","munderover","mtable","mtr","mtd","semantics","annotation","mstyle",
            "article",
            "main",
            "nav",
            "section",
            "figure",
            "figcaption",
            "details",
            "summary",
        ])
        .add_generic_attributes(["id", "lang", "dir"])
        .add_tag_attributes("math",["display","xmlns"])
        .add_tag_attribute_values("annotation","encoding",["application/x-tex"])
        .add_tag_attributes("nav", ["aria-label"])
        .add_tag_attribute_values("h2", "tabindex", ["-1"])
        .add_tag_attribute_values("span", "tabindex", ["-1"])
        .url_schemes(HashSet::from(["http", "https"]));
    sanitizer
}

#[derive(Default)]
struct PlainHtml {
    text: String,
    space: bool,
    blank_lines: usize,
    preformatted: bool,
}

impl PlainHtml {
    fn write(&mut self, text: &str) {
        for ch in text.chars() {
            if !self.preformatted && ch.is_whitespace() {
                self.space = true;
                continue;
            }
            if !self.text.is_empty() && self.blank_lines > 0 {
                self.text.push_str(if self.blank_lines > 1 { "\n\n" } else { "\n" });
            } else if !self.text.is_empty() && self.space && !self.preformatted {
                self.text.push(' ');
            }
            self.blank_lines = 0;
            self.space = false;
            self.text.push(ch);
        }
    }
}

#[derive(Default)]
struct PlainHtmlSink(RefCell<PlainHtml>);

impl TokenSink for PlainHtmlSink {
    type Handle = ();

    fn process_token(&self, token: Token, _line: u64) -> TokenSinkResult<()> {
        let mut output = self.0.borrow_mut();
        match token {
            Token::CharacterTokens(text) => output.write(&text),
            Token::TagToken(tag) => match (tag.name.as_ref(), tag.kind) {
                ("pre", kind) => {
                    output.blank_lines = 2;
                    output.preformatted = kind == TagKind::StartTag;
                }
                ("p" | "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "div" | "section"
                | "article" | "blockquote" | "ul" | "ol" | "table", _) => output.blank_lines = 2,
                ("br", TagKind::StartTag) | ("li" | "tr", _) => {
                    output.blank_lines = output.blank_lines.max(1);
                }
                ("td" | "th", TagKind::EndTag) => output.space = true,
                ("img", TagKind::StartTag) => {
                    if let Some(alt) = tag.attrs.iter().find(|attr| {
                        attr.name.local == html5ever::local_name!("alt") && !attr.value.trim().is_empty()
                    }) {
                        output.space = true;
                        output.write(&alt.value);
                        output.space = true;
                    }
                }
                _ => {}
            },
            _ => {}
        }
        TokenSinkResult::Continue
    }
}

pub(super) fn html_to_text(markup: &str) -> String {
    let input = BufferQueue::default();
    input.push_back(clean_html(markup).to_string().into());
    let tokenizer = Tokenizer::new(PlainHtmlSink::default(), Default::default());
    let _ = tokenizer.feed(&input);
    tokenizer.end();
    tokenizer.sink.0.into_inner().text.trim().replace('\n', "\r\n")
}

pub(super) fn from_epub(reader: impl Read + Seek, title: &str) -> io::Result<Document> {
    let mut archive = ZipArchive::new(reader).map_err(io::Error::other)?;
    let mut chapters = Vec::new();
    let mut loaded_bytes = 0;
    let mut shortened = false;
    for (url, path) in epub_spine(&mut archive)? {
        let Some(chapter) = part(&mut archive, &path)? else {
            continue;
        };
        loaded_bytes += chapter.len();
        if loaded_bytes > HTML_LIMIT / 2 {
            shortened = true;
            break;
        }
        chapters.push((url, path, chapter));
    }
    let mut routes = HashMap::new();
    for (index, (_, path, _)) in chapters.iter().enumerate() {
        routes.entry(path.clone()).or_insert(index);
    }
    let routes = Arc::new(routes);
    let mut markup = String::new();
    for (index, (url, _, chapter)) in chapters.into_iter().enumerate() {
        let cleaned = clean_epub_chapter(&chapter, index, url, Arc::clone(&routes));
        if !cleaned.trim().is_empty() {
            append_epub_article(&mut markup, index, &cleaned);
        }
    }
    if markup.is_empty() {
        return Err(io::Error::other(
            "EPUB nie zawiera rozdziałów dostępnych do podglądu.",
        ));
    }
    build_document(title, &markup, None, shortened)
}

fn append_epub_article(markup: &mut String, index: usize, cleaned: &str) {
    let _ = write!(markup, "<article><span id=\"{}\" tabindex=\"-1\"></span>", epub_anchor(index, ""));
    // The sanitizer normalizes HTML tag names. Preserve authored heading levels.
    if !(1..=6).any(|level| cleaned.contains(&format!("<h{level}>"))
        || cleaned.contains(&format!("<h{level} "))) {
        let _ = write!(markup, "<h2>Rozdział {}</h2>", index + 1);
    }
    markup.push_str(cleaned);
    markup.push_str("</article>");
}

#[test]
fn epub_articles_survive_final_sanitizing() {
    let mut body = String::new();
    append_epub_article(&mut body, 0, "<p>Tekst</p>");
    append_epub_article(&mut body, 1, "<h3 id=\"abc\">Dalej</h3>");
    let doc = build_document("Test", &body, None, false).unwrap();
    assert_eq!(doc.html.matches("<article>").count(), 2);
    assert!(doc.html.contains("<h2>Rozdział 1</h2>"));
    assert!(!doc.html.contains("Rozdział 2"));
    assert!(doc.html.contains("<h3 id=\"abc\">"));
}

fn epub_spine<R: Read + Seek>(archive: &mut ZipArchive<R>) -> io::Result<Vec<(url::Url, String)>> {
    let container = part(archive, "META-INF/container.xml")?
        .ok_or_else(|| io::Error::other("Brak spisu treści pliku EPUB."))?;
    let container = parse_xml(&container)?;
    let package_name = container
        .descendants()
        .find(|node| node.has_tag_name("rootfile"))
        .and_then(|node| attr(node, "full-path"))
        .ok_or_else(|| io::Error::other("EPUB nie wskazuje opisu książki."))?;
    let package = part(archive, package_name)?
        .ok_or_else(|| io::Error::other("Brak opisu książki EPUB."))?;
    let package = parse_xml(&package)?;
    let root = package.root_element();
    let manifest: HashMap<_, _> = child(root, "manifest")
        .into_iter()
        .flat_map(|node| node.children())
        .filter(|node| node.has_tag_name("item"))
        .filter_map(|node| Some((attr(node, "id")?, attr(node, "href")?)))
        .collect();
    let base = url::Url::parse("https://epub.invalid/")
        .unwrap()
        .join(package_name)
        .map_err(io::Error::other)?;
    if base.host_str() != Some("epub.invalid") {
        return Err(io::Error::other("EPUB wskazuje zewnętrzny opis książki."));
    }
    let mut paths = Vec::new();
    for node in child(root, "spine")
        .into_iter()
        .flat_map(|node| node.children())
        .filter(|node| node.has_tag_name("itemref"))
    {
        let Some(href) = attr(node, "idref").and_then(|id| manifest.get(id)) else {
            continue;
        };
        let Ok(url) = base.join(href) else { continue };
        let Some(path) = epub_book_path(&url)? else { continue; };
        paths.push((url, path));
    }
    Ok(paths)
}

pub(super) fn visit_epub_text(
    reader: impl Read + Seek,
    mut visit: impl FnMut(&str) -> io::Result<()>,
) -> io::Result<()> {
    let mut archive = ZipArchive::new(reader).map_err(io::Error::other)?;
    let paths = epub_spine(&mut archive)?;
    if paths.is_empty() {
        return Err(io::Error::other("EPUB nie zawiera rozdziałów do odczytu."));
    }
    let mut loaded = 0;
    for (_, path) in paths {
        let chapter = part(&mut archive, &path)?
            .ok_or_else(|| io::Error::other("W EPUB brakuje rozdziału ze spisu treści."))?;
        loaded += chapter.len();
        if loaded > 64 * 1024 * 1024 {
            return Err(io::Error::other("EPUB przekracza rozmiar obsługiwany przez odczyt statystyk."));
        }
        visit(&html_to_text(&chapter))?;
    }
    Ok(())
}

pub(super) fn docx_body_text(reader: impl Read + Seek) -> io::Result<String> {
    let mut archive = ZipArchive::new(reader).map_err(io::Error::other)?;
    let xml = part(&mut archive, "word/document.xml")?
        .ok_or_else(|| io::Error::other("Brak głównej części dokumentu Word."))?;
    let document = parse_xml(&xml)?;
    let body = child(document.root_element(), "body")
        .ok_or_else(|| io::Error::other("Brak treści dokumentu Word."))?;
    let mut output = String::new();
    for paragraph in body.descendants().filter(|node| node.has_tag_name("p")) {
        if !output.is_empty() {
            output.push('\n');
        }
        for item in paragraph.descendants().filter(|node| node.is_element()) {
            if item.ancestors().skip(1).take_while(|node| *node != paragraph)
                .any(|node| node.has_tag_name("p") || node.has_tag_name("del"))
            {
                continue;
            }
            match item.tag_name().name() {
                "t" => output.push_str(item.text().unwrap_or_default()),
                "tab" => output.push('\t'),
                "br" | "cr" => output.push('\n'),
                _ => {}
            }
        }
    }
    Ok(output)
}


fn epub_book_path(url: &url::Url) -> io::Result<Option<String>> {
    if url.scheme() != "https" || url.host_str() != Some("epub.invalid") || url.port().is_some() {
        return Ok(None);
    }
    String::from_utf8(super::percent_decode_bytes(url.path().trim_start_matches('/')))
        .map(Some).map_err(io::Error::other)
}

fn epub_anchor(chapter: usize, fragment: &str) -> String {
    let mut anchor = format!("epub-rozdzial-{}", chapter + 1);
    if !fragment.is_empty() {
        anchor.push('-');
        for byte in fragment.as_bytes() {
            let _ = write!(anchor, "{byte:02x}");
        }
    }
    anchor
}

fn clean_epub_chapter(
    markup: &str, index: usize, chapter: url::Url, routes: Arc<HashMap<String, usize>>,
) -> String {
    html_sanitizer()
        .attribute_filter(move |element, attribute, value| match (element, attribute) {
            (_, "id") => (!value.is_empty()).then(|| Cow::Owned(epub_anchor(index, value))),
            ("a", "href") => {
                let url = chapter.join(value).ok()?;
                if let Some(path) = epub_book_path(&url).ok()? {
                    let chapter = *routes.get(&path)?;
                    let fragment = String::from_utf8(super::percent_decode_bytes(url.fragment().unwrap_or_default())).ok()?;
                    Some(Cow::Owned(format!("#{}", epub_anchor(chapter, &fragment))))
                } else {
                    matches!(url.scheme(), "http" | "https").then(|| Cow::Owned(url.into()))
                }
            }
            _ => Some(Cow::Borrowed(value)),
        })
        .clean(markup)
        .to_string()
}

pub(super) fn escape(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\0', "�")
}

fn part<R: Read + Seek>(archive: &mut ZipArchive<R>, path: &str) -> io::Result<Option<String>> {
    use zip::result::ZipError;
    let entry = match archive.by_name(path) {
        Ok(entry) => entry,
        Err(ZipError::FileNotFound) => return Ok(None),
        Err(error) => return Err(io::Error::other(error)),
    };
    let mut buffer = String::new();
    entry.take(XML_LIMIT + 1).read_to_string(&mut buffer)?;
    if buffer.len() as u64 > XML_LIMIT {
        return Err(io::Error::other(
            "Część dokumentu Word przekracza limit podglądu.",
        ));
    }
    Ok(Some(buffer))
}

pub(super) fn from_docx(reader: impl Read + Seek, title: &str) -> io::Result<Document> {
    let mut archive = ZipArchive::new(reader).map_err(io::Error::other)?;
    let body = part(&mut archive, "word/document.xml")?
        .ok_or_else(|| io::Error::other("Brak głównej części dokumentu Word."))?;
    let styles = part(&mut archive, "word/styles.xml")?;
    let links = part(&mut archive, "word/_rels/document.xml.rels")?;
    let numbering = part(&mut archive, "word/numbering.xml")?;
    let body = parse_xml(&body)?;
    let styles = styles.as_deref().map(parse_xml).transpose()?;
    let links = links.as_deref().map(parse_xml).transpose()?;
    let numbering = numbering.as_deref().map(parse_xml).transpose()?;
    let render = Word::new(styles.as_ref(), links.as_ref(), numbering.as_ref());
    let body = child(body.root_element(), "body")
        .ok_or_else(|| io::Error::other("Brak treści dokumentu Word."))?;
    let mut markup = String::new();
    render.blocks(body, &mut markup, 0)?;
    build_document(title, &markup, None, false)
}

fn parse_xml(input: &str) -> io::Result<Xml<'_>> {
    let options = ParsingOptions {
        nodes_limit: 200_000,
        allow_dtd: false,
        ..ParsingOptions::default()
    };
    Xml::parse_with_options(input, options).map_err(io::Error::other)
}

fn child<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    node.children().find(|node| node.has_tag_name(name))
}

fn attr<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<&'a str> {
    node.attributes()
        .find(|attr| attr.name() == name)
        .map(|attr| attr.value())
}

fn value<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<&'a str> {
    child(node, name).and_then(|node| attr(node, "val"))
}

struct Word<'a, 'input> {
    styles: HashMap<&'a str, Node<'a, 'input>>,
    links: HashMap<&'a str, &'a str>,
    numbering: HashMap<&'a str, &'a str>,
    abstract_numbering: HashMap<&'a str, Node<'a, 'input>>,
}

impl<'a, 'input: 'a> Word<'a, 'input> {
    fn new(
        styles: Option<&'a Xml<'input>>,
        links: Option<&'a Xml<'input>>,
        numbering: Option<&'a Xml<'input>>,
    ) -> Self {
        let nodes = |source: Option<&'a Xml<'input>>| {
            source
                .into_iter()
                .flat_map(|xml| xml.root_element().children())
        };
        Self {
            styles: nodes(styles)
                .filter(|node| node.has_tag_name("style"))
                .filter_map(|node| Some((attr(node, "styleId")?, node)))
                .collect(),
            links: nodes(links)
                .filter(|node| {
                    node.has_tag_name("Relationship")
                        && attr(*node, "TargetMode") == Some("External")
                        && attr(*node, "Type").is_some_and(|kind| kind.ends_with("/hyperlink"))
                })
                .filter_map(|node| Some((attr(node, "Id")?, attr(node, "Target")?)))
                .collect(),
            numbering: nodes(numbering)
                .filter(|node| node.has_tag_name("num"))
                .filter_map(|node| Some((attr(node, "numId")?, value(node, "abstractNumId")?)))
                .collect(),
            abstract_numbering: nodes(numbering)
                .filter(|node| node.has_tag_name("abstractNum"))
                .filter_map(|node| Some((attr(node, "abstractNumId")?, node)))
                .collect(),
        }
    }

    fn heading(&self, properties: Node<'a, 'input>) -> Option<usize> {
        fn outline(level: &str) -> Option<usize> {
            let level = level.parse::<usize>().ok()?;
            (level < 9).then_some((level + 1).min(6))
        }
        if let Some(level) = value(properties, "outlineLvl") {
            return outline(level);
        }
        let mut id = value(properties, "pStyle")?;
        for _ in 0..16 {
            let name = id.to_ascii_lowercase();
            if let Some(level) = name
                .strip_prefix("heading")
                .and_then(|n| n.trim().parse::<usize>().ok())
            {
                if (1..=9).contains(&level) {
                    return Some(level.min(6));
                }
            }
            let style = *self.styles.get(id)?;
            if let Some(level) = child(style, "pPr").and_then(|p| value(p, "outlineLvl")) {
                return outline(level);
            }
            id = value(style, "basedOn")?;
        }
        None
    }

    fn list(&self, properties: Node<'a, 'input>) -> Option<(&'a str, &'a str, &'static str)> {
        let numbering = child(properties, "numPr")?;
        let id = value(numbering, "numId").filter(|id| *id != "0")?;
        let level = value(numbering, "ilvl").unwrap_or("0");
        let ordered = self
            .numbering
            .get(id)
            .and_then(|id| self.abstract_numbering.get(id))
            .and_then(|node| {
                node.children()
                    .find(|node| node.has_tag_name("lvl") && attr(*node, "ilvl") == Some(level))
            })
            .and_then(|node| value(node, "numFmt"))
            .is_some_and(|format| !matches!(format, "bullet" | "none"));
        Some((id, level, if ordered { "ol" } else { "ul" }))
    }

    fn blocks(&self, parent: Node<'a, 'input>, out: &mut String, depth: usize) -> io::Result<()> {
        if depth > 16 {
            return Err(io::Error::other(
                "Dokument zawiera zbyt wiele zagnieżdżonych elementów.",
            ));
        }
        let mut active_list = None;
        for node in parent.children().filter(Node::is_element) {
            let properties = child(node, "pPr");
            let list = properties.and_then(|p| self.list(p));
            if list != active_list {
                if let Some((_, _, tag)) = active_list {
                    out.push_str(&format!("</{tag}>"));
                }
                if let Some((_, _, tag)) = list {
                    out.push_str(&format!("<{tag}>"));
                }
                active_list = list;
            }
            match node.tag_name().name() {
                "p" => {
                    let tag = if list.is_some() {
                        "li".to_owned()
                    } else if let Some(level) = properties.and_then(|p| self.heading(p)) {
                        format!("h{level}")
                    } else {
                        "p".to_owned()
                    };
                    out.push_str(&format!("<{tag}>"));
                    self.inline(node, out, 0)?;
                    out.push_str(&format!("</{tag}>"));
                }
                "tbl" => {
                    out.push_str("<table><tbody>");
                    for row in node.children().filter(|node| node.has_tag_name("tr")) {
                        out.push_str("<tr>");
                        let header = child(row, "trPr")
                            .and_then(|p| child(p, "tblHeader"))
                            .is_some();
                        let (start, end) = if header {
                            ("<th scope=\"col\">", "</th>")
                        } else {
                            ("<td>", "</td>")
                        };
                        for cell in row.children().filter(|node| node.has_tag_name("tc")) {
                            out.push_str(start);
                            self.blocks(cell, out, depth + 1)?;
                            out.push_str(end);
                        }
                        out.push_str("</tr>");
                    }
                    out.push_str("</tbody></table>");
                }
                "sdt" => {
                    if let Some(content) = child(node, "sdtContent") {
                        self.blocks(content, out, depth + 1)?;
                    }
                }
                _ => {}
            }
            if out.len() > HTML_LIMIT {
                return Err(io::Error::other(
                    "Dokument przekracza rozmiar obsługiwany przez podgląd.",
                ));
            }
        }
        if let Some((_, _, tag)) = active_list {
            out.push_str(&format!("</{tag}>"));
        }
        Ok(())
    }

    fn inline(&self, parent: Node<'a, 'input>, out: &mut String, depth: usize) -> io::Result<()> {
        if depth > 32 {
            return Err(io::Error::other(
                "Dokument zawiera zbyt wiele zagnieżdżonych elementów.",
            ));
        }
        for node in parent.children().filter(Node::is_element) {
            match node.tag_name().name() {
                "t" => out.push_str(&escape(node.text().unwrap_or_default())),
                "br" | "cr" => out.push_str("<br>"),
                "tab" => out.push_str(" "),
                "bookmarkStart" => {
                    if let Some(name) = attr(node, "name").filter(|name| *name != "_GoBack") {
                        out.push_str(&format!("<span id=\"{}\" tabindex=\"-1\"></span>", escape(name)));
                    }
                }
                "hyperlink" => {
                    let link = attr(node, "id")
                        .and_then(|id| self.links.get(id))
                        .map(|url| (*url).to_owned())
                        .or_else(|| attr(node, "anchor").map(|anchor| format!("#{anchor}")));
                    if let Some(url) = link.as_ref() {
                        out.push_str(&format!("<a href=\"{}\">", escape(url)));
                    }
                    self.inline(node, out, depth + 1)?;
                    if link.is_some() {
                        out.push_str("</a>");
                    }
                }
                "r" | "smartTag" | "ins" | "fldSimple" | "sdt" | "sdtContent" => {
                    self.inline(node, out, depth + 1)?
                }
                "drawing" => {
                    if let Some(description) = node
                        .descendants()
                        .find(|node| node.has_tag_name("docPr"))
                        .and_then(|node| attr(node, "descr").or_else(|| attr(node, "title")))
                    {
                        out.push_str(&format!(" <span>{}</span> ", escape(description)));
                    }
                }
                _ => {}
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn markdown_metadata_is_not_a_fake_heading_or_list() {
        for br in ["\r", "\n", "\r\n"] {
            let text = ["\u{feff}---", "title: 'Łódź 😀 <b>'", "author:", "  - Ola", "  - Żaneta",
                        "# Prywatna notatka", "---", "# Rozdział", "", "- [Cel](./plik)"].join(br);
            let html = markdown_to_html(&text);
            assert!(html.contains("Tytuł – Łódź 😀 &lt;b&gt;<br>Autorzy – Ola, Żaneta"));
            assert!(!html.contains("Prywatna"));
            assert_eq!(html.matches("<h1>").count(), 1);
            assert_eq!(html.matches("<ul>").count(), 1);
            assert!(html.contains("href=\"./plik\""));
            let plain = ["# Rozdział", "", "- punkt"].join(br);
            assert!(markdown_to_html(&plain).contains("<li>punkt</li>"));
        }
        let text = "Rozdział\n---\n\n- [x] zadanie\n\n~~ok~~";
        let html = markdown_to_html(text);
        assert!(html.contains("<h2>Rozdział</h2>"));
        assert!(html.contains("checkbox"));
        assert!(html.contains("<del>ok</del>"));
        assert!(markdown_to_html("---\ntitle: niepełne").contains("niepełne"));
    }


    #[test]

    fn legacy_html_preview_and_truncated_prefix() {
        let s = "<meta charset=windows-1250><p>Zażółć gęślą jaźń.</p>";
        let (raw, _, _) = encoding_rs::WINDOWS_1250.encode(s);
        assert_eq!(html_source(&raw, false).unwrap(), s);
        assert_eq!(html_source(b"abc\xf0\x9f\x98", true).unwrap(), "abc");
        assert!(html_source(b"abc\xf0\x9f\x98", false).is_err());
    }

    #[test]
    fn structured_office_formats_preview_only_safe_rendered_markup() {
        for (file, reader) in [("Dokument.ODT", "odt"), ("List.RTF", "rtf")] {
            let path = Path::new(file);
            assert_eq!(Format::for_path(path).and_then(Format::pandoc_reader), Some(reader));
            assert_eq!(Format::convertible(path).and_then(Format::pandoc_reader), Some(reader));
            let view = from_rendered_html(file,
                "<h1>Nagłówek</h1><ul><li>Punkt</li></ul><a href='https://example.test/'>Link</a><script>alert(1)</script>").unwrap();
            assert!(view.source.is_none());
            assert!(view.html.contains("<h1>Nagłówek</h1>"));
            assert!(view.html.contains("<ul><li>Punkt</li></ul>"));
            assert!(view.html.contains("href=\"https://example.test/\""));
            assert!(!view.html.contains("<script"));
        }
    }

    #[test]
    fn epub_keeps_links_between_chapters_with_repeated_and_encoded_ids() {
        let routes = Arc::new(HashMap::from([
            ("OPS/tekst/Rozdział 1.xhtml".to_owned(), 0),
            ("OPS/Tekst 2.xhtml".to_owned(), 1),
        ]));
        let first = clean_epub_chapter(
            r##"<h1 id="Zażółć">Rozdział</h1><a href="#Za%C5%BC%C3%B3%C5%82%C4%87">Tutaj</a>
                <a href="../Tekst%202.xhtml#Za%C5%BC%C3%B3%C5%82%C4%87">Dalej</a>
                <a href="../Tekst%202.xhtml">Początek rozdziału</a>
                <a href="../poza-podgladem.xhtml">Pozostały rozdział</a>
                <a href="https://example.test/odsyłacz">Strona</a>"##,
            0, url::Url::parse("https://epub.invalid/OPS/tekst/Rozdzia%C5%82%201.xhtml").unwrap(), Arc::clone(&routes),
        );
        let second = clean_epub_chapter(
            r#"<h2 id="Zażółć">Cel</h2>"#,
            1, url::Url::parse("https://epub.invalid/OPS/Tekst%202.xhtml").unwrap(), routes,
        );
        let local = epub_anchor(0, "Zażółć");
        let next = epub_anchor(1, "Zażółć");
        assert!(first.contains(&format!("id=\"{local}\"")) && first.contains(&format!("href=\"#{local}\"")));
        assert!(first.contains(&format!("href=\"#{next}\"")) && second.contains(&format!("id=\"{next}\"")));
        assert!(first.contains("href=\"#epub-rozdzial-2\""));
        assert!(first.contains("Pozostały rozdział") && !first.contains("poza-podgladem.xhtml"));
        assert!(first.contains("href=\"https://example.test/odsy%C5%82acz\""));
    }

    #[test]
    fn pdf_preview_keeps_temporary_copy_until_the_last_reader_releases_it() {
        let temporary = super::super::unique_temp_file_path("AmigaFmTests", "pdf-preview.pdf").unwrap();
        std::fs::write(&temporary, b"example preview").unwrap();
        let document = from_pdf(temporary.clone(), true).unwrap();
        let reading = Arc::clone(&document.pdf.as_ref().unwrap().file);
        assert_eq!(document.pdf.as_ref().unwrap().url.to_file_path().unwrap(), temporary);
        drop(document);
        assert!(temporary.is_file());
        drop(reading);
        assert!(!temporary.exists());

        std::fs::write(&temporary, b"original").unwrap();
        drop(from_pdf(temporary.clone(), false).unwrap());
        assert_eq!(std::fs::read(&temporary).unwrap(), b"original");
        std::fs::remove_file(temporary).unwrap();
    }

    #[test]
    fn document_formats_expose_their_supported_conversion_targets() {
        let expected = [
            ("Notatka.TXT", &[ConversionTarget::Html, ConversionTarget::Markdown][..]),
            (
                "Notatka.md",
                &[ConversionTarget::Html, ConversionTarget::PlainText][..],
            ),
            (
                "Notatka.html",
                &[ConversionTarget::PlainText, ConversionTarget::Markdown][..],
            ),
            ("Notatka.docx", &[ConversionTarget::Html, ConversionTarget::Markdown, ConversionTarget::PlainText][..]),
            ("Notatka.epub", &[ConversionTarget::Html, ConversionTarget::Markdown, ConversionTarget::PlainText][..]),
            ("Notatka.pdf", &[ConversionTarget::PlainText, ConversionTarget::Html, ConversionTarget::Markdown][..]),
        ];
        for (name, targets) in expected {
            assert_eq!(Format::convertible(Path::new(name)).unwrap().conversion_targets(), targets);
        }
        let legacy = Path::new("Notatka.DOC");
        assert!(Format::for_path(legacy) == Some(Format::LegacyWord));
        assert!(Format::convertible(legacy) == Some(Format::LegacyWord));
    }

    #[test]
    fn plain_text_conversion_keeps_whitespace_and_escapes_markup() {
        let html = convert_text(
            Format::PlainText,
            ConversionTarget::Html,
            "Zażółć <tekst>",
            "\r\n  Rząd  1\r\n<script>dosłownie</script> & koniec".to_owned(),
        ).unwrap();
        assert!(html.contains("<title>Zażółć &lt;tekst&gt;</title>"));
        assert!(html.contains("<pre><span>\n  Rząd  1\n&lt;script&gt;dosłownie&lt;/script&gt; &amp; koniec</span></pre>"));
        assert!(!html.contains("<script>"));
    }

    #[test]
    fn plain_text_to_markdown_treats_markup_as_text_and_keeps_paragraphs_and_line_breaks() {
        let source = "# Zażółć\r\n* gwiazdka i [litery]\r\n\r\n<img src=x> & 1. pozycja";
        let markdown = convert_text(Format::PlainText, ConversionTarget::Markdown, "Notatka.txt", source.to_owned()).unwrap();
        let html = markdown_to_html(&markdown);
        assert_eq!(html_to_text(&html), source);
        assert!(!html.contains("<h1>") && !html.contains("<li>") && !html.contains("<img"), "{html}");
        assert!(html.contains("<br"), "{html}");
    }

    #[test]
    fn markdown_conversion_to_text_keeps_visible_content_and_omits_markup() {
        let source = "# Zażółć\n\n[Łącze](https://example.test/)\n\n- Punkt\n\n<script>ukryte()</script>";
        let text = convert_text(
            Format::Markdown,
            ConversionTarget::PlainText,
            "Notatka.md",
            source.to_owned(),
        ).unwrap();
        assert_eq!(text, "Zażółć\r\n\r\nŁącze\r\n\r\nPunkt");
    }

    #[test]
    fn html_to_plain_text_preserves_readable_blocks_and_alt_text() {
        let text = html_to_text(
            r#"<h1>Żółć &amp; tekst</h1><p>Pierwszy <strong>akapit</strong>.</p><script>hidden()</script>
            <p>Wiersz<br>drugi</p><p><img alt="Opis grafiki" src="https://example.test/"></p>
            <table><tr><th>Nazwa</th><th>Liczba</th></tr><tr><td>Arkusz</td><td>2</td></tr></table>"#,
        );
        assert_eq!(
            text,
            "Żółć & tekst\r\n\r\nPierwszy akapit.\r\n\r\nWiersz\r\ndrugi\r\n\r\nOpis grafiki\r\n\r\nNazwa Liczba\r\nArkusz 2"
        );
        assert!(Format::convertible(Path::new("Tifloświat3.html")) == Some(Format::Html));
    }

    #[test]
    fn html_to_markdown_preserves_structure_and_removes_executable_markup() {
        let source = r#"<h1>Zażółć</h1><p><strong>Pierwszy</strong> <a href="rozdzial.html">rozdział</a>.</p>
            <ol><li>Punkt</li><li>Kolejny punkt</li></ol><p><img src="wzor.png" alt="Wzór"></p>
            <table><tr><th>Nazwa</th><th>Liczba</th></tr><tr><td>Arkusz</td><td>2</td></tr></table>
            <p><a href="javascript:ukryte()">Zachowaj etykietę</a></p><script>ukryte()</script>"#;
        let result = convert_text(Format::Html, ConversionTarget::Markdown, "Tifloświat3.html", source.into()).unwrap();

        assert!(result.starts_with("# Zażółć"), "{result}");
        assert!(result.contains("**Pierwszy** [rozdział](rozdzial.html)"), "{result}");
        assert!(result.contains("1.  Punkt"), "{result}");
        assert!(result.contains("![Wzór](wzor.png)"), "{result}");
        assert!(result.contains("| Nazwa") && result.contains("| Arkusz"), "{result}");
        assert!(result.contains("Zachowaj etykietę"));
        assert!(!result.contains("ukryte") && !result.contains("<script"));
    }
    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;

    #[test]
    fn markdown_and_html_preserve_document_structure_without_active_content() {
        let source =
            "# Zażółć\n\n[Łącze](https://example.test/)\n\n- Punkt\n\n<script>bad()</script>";
        let document = from_text(Format::Markdown, "Tytuł < 5", source.to_owned(), false).unwrap();
        assert!(document.html.contains("<h1>Zażółć</h1>"));
        assert!(document.html.contains("href=\"https://example.test/\""));
        assert!(document.html.contains("<li>Punkt</li>"));
        assert!(document.html.contains("<title>Tytuł &lt; 5</title>"));
        assert!(!document.html.contains("bad()"));
        assert_eq!(document.source.as_deref(), Some(source));

        let html = from_text(Format::Html, "HTML", r##"<h2 id="cel" onclick="bad()">Tytuł</h2><a href="#cel">Przejdź</a><a href="javascript:bad()">Wpis</a><iframe src="https://example.test/"></iframe>"##.to_owned(), true).unwrap();
        assert!(html.html.contains("<h2 id=\"cel\">Tytuł</h2>"));
        assert!(html.html.contains("href=\"#cel\""));
        assert!(html.html.contains("Pokazano początek pliku."));
        assert!(!html.html.contains("bad()"));
        assert!(!html.html.contains("<iframe"));
        assert!(html.html.contains("default-src 'none'"));
    }

    #[test]
    fn docx_preserves_inherited_headings_links_and_table_headers() {
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (path, xml) in [
            (
                "word/document.xml",
                r#"<w:document xmlns:w="urn:test-word" xmlns:r="urn:test-rel"><w:body>
                <w:p><w:pPr><w:pStyle w:val="Sekcja"/></w:pPr><w:bookmarkStart w:name="_Toc1"/><w:r><w:t>Nagłówek &amp; tytuł</w:t></w:r></w:p>
                <w:p><w:hyperlink w:anchor="_Toc1"><w:r><w:t>Skok</w:t></w:r></w:hyperlink><w:hyperlink r:id="r1"><w:r><w:t>Zewnętrzny</w:t></w:r></w:hyperlink></w:p>
                <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Punkt</w:t></w:r></w:p>
                <w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>Kolumna</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                </w:body></w:document>"#,
            ),
            (
                "word/styles.xml",
                r#"<w:styles xmlns:w="urn:test-word"><w:style w:styleId="Sekcja"><w:basedOn w:val="Base"/></w:style><w:style w:styleId="Base"><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style></w:styles>"#,
            ),
            (
                "word/_rels/document.xml.rels",
                r#"<Relationships xmlns="urn:test-rel"><Relationship Id="r1" TargetMode="External" Type="urn/test/hyperlink" Target="https://example.test/strona"/></Relationships>"#,
            ),
            (
                "word/numbering.xml",
                r#"<w:numbering xmlns:w="urn:test-word"><w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="2"/></w:num></w:numbering>"#,
            ),
        ] {
            zip.start_file(path, SimpleFileOptions::default()).unwrap();
            zip.write_all(xml.as_bytes()).unwrap();
        }
        let document = from_docx(zip.finish().unwrap(), "Próba Word").unwrap();
        assert!(document.source.is_none());
        let markup = document.html;
        assert!(markup.contains("<h2>"));
        assert!(markup.contains("Nagłówek &amp; tytuł"));
        assert!(markup.contains("id=\"_Toc1\""));
        assert!(markup.contains("href=\"#_Toc1\""));
        assert!(markup.contains("href=\"https://example.test/strona\""));
        assert!(markup.contains("<ol><li>Punkt</li></ol>"));
        assert!(markup.contains("<th scope=\"col\"><p>Kolumna</p></th>"));
        assert!(from_docx(Cursor::new(b"nie jest DOCX"), "Błąd").is_err());
    }
}

#[test]
fn mathematical_preview_is_passive() {
    let source = r"Pierwiastek $\sqrt{x}$ i ułamek $\frac12$. Cena $10-$20. Kod $ \hbox{test} $.";
    let html = from_text(Format::Markdown, "Wzory", source.into(), false).unwrap().html;
    assert!(html.contains("<msqrt>") && html.contains("<mfrac>"), "{html}");
    assert!(html.contains("application/x-tex") && html.contains("$10-$20"));
    assert!(!html.contains("<script"));
    let plain = convert_text(Format::Markdown, ConversionTarget::PlainText, "Wzory", source.into()).unwrap();
    assert!(plain.contains(r"$\sqrt{x}$") && plain.contains(r"$\frac12$"), "{plain}");
}
