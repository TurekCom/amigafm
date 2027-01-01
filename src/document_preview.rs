use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::cell::{Cell, RefCell};
use std::fmt::Write as _;
use std::io::{self, Read, Seek};
use std::path::{Path, PathBuf};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};

use pulldown_cmark::{Options, Parser, html};
use html5ever::tokenizer::{BufferQueue, Tag, TagKind, Token, TokenSink, TokenSinkResult, Tokenizer};
use roxmltree::{Document as Xml, Node, ParsingOptions};
use zip::ZipArchive;
use super::text_decoding::{Decoded, decode};
use super::transfer_io::WorkingFile;
use super::word_numbering::{Item, Numbering, Shape, written};

// One part of a package after decompression.
const XML_LIMIT: u64 = 32 * 1024 * 1024;
// WebView2 takes at most 2 MB directly, in UTF-16. Longer pages go through a file.
const DIRECT_HTML: usize = 900 * 1024;
// With a screen reader attached the browser needs about 0.5 GB for a page of 4 MB.
const PREVIEW_LIMIT: usize = 4 * 1024 * 1024;
pub(super) const CONVERSION_LIMIT: usize = 64 * 1024 * 1024;
pub(super) const CONVERSION_TOO_LONG: &str = "Dokument ma ponad 64 MB tekstu. Konwersja obsługuje krótsze dokumenty.";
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
    pub complete: bool,
    pub source: Option<String>,
    pub pdf: Option<PageFile>,
    // Holds the page instead of `html` when it is long.
    pub page: Option<PageFile>,
    pub has_pdf_outline: bool,
    pub has_pdf_page_links: bool,
}

impl Document {
    pub(super) fn file_url(&self) -> Option<&url::Url> {
        self.pdf.as_ref().or(self.page.as_ref()).map(|page| &page.url)
    }
}

pub(super) struct PageFile {
    pub file: Arc<WorkingFile>,
    pub url: url::Url,
}

impl PageFile {
    fn new(file: WorkingFile) -> io::Result<Self> {
        let url = url::Url::from_file_path(&file.path)
            .map_err(|_| io::Error::other("Podgląd potrzebuje pełnej ścieżki pliku."))?;
        Ok(Self { file: Arc::new(file), url })
    }
}

// Gives the file that has to be opened instead of a page too long to pass directly.
pub(super) fn page_file(html: &str) -> io::Result<Option<PageFile>> {
    if html.encode_utf16().count() <= DIRECT_HTML {
        return Ok(None);
    }
    preview_working_file("strona.html", |file| io::Write::write_all(file, html.as_bytes()))
        .and_then(PageFile::new).map(Some)
}

pub(super) fn from_pdf(path: PathBuf, temporary: bool) -> io::Result<Document> {
    let file = WorkingFile { path, temporary };
    Ok(Document {
        html: String::new(),
        complete: true,
        source: None,
        pdf: Some(PageFile::new(file)?),
        page: None,
        has_pdf_outline: false,
        has_pdf_page_links: false,
    })
}

#[path = "html_encoding.rs"]
pub(crate) mod html_encoding;

pub(super) fn from_text(
    format: Format,
    title: &str,
    source: Decoded,
    shortened: bool,
) -> io::Result<Document> {
    let markup = render_text(format, &source.text)?;
    let cut = shortened.then(|| "Pokazano pierwsze 256 KB pliku.".to_owned());
    build_document(title, markup, Some(source.text), source.warning, cut)
}

fn render_text(format: Format, source: &str) -> io::Result<String> {
    Ok(match format {
        Format::Html => source.to_owned(),
        // The span keeps the leading text newline on subsequent HTML parses.
        Format::PlainText => format!("<pre><span>{}</span></pre>", escape(source)),
        Format::Markdown => markdown_to_html(source),
        Format::Word | Format::LegacyWord | Format::Pdf | Format::Epub | Format::OpenDocument | Format::RichText => {
            return Err(io::Error::other(
                "Ten format wymaga podglądu bezpośrednio z pliku.",
            ));
        }
    })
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

pub(super) fn from_pdf_text(title: &str, html: String, pages: usize) -> io::Result<Document> {
    // Escaped text cannot look like the heading of a page.
    let cut = shorter_end(&html, PREVIEW_LIMIT).and_then(|end| {
        let last = html[..end].rmatch_indices(">Strona ").find_map(|(at, name)| {
            html[at + name.len()..end].split_once("</h2>")?.0.parse::<usize>().ok()
        })?;
        Some(format!("Pokazano strony od 1 do {last} z {pages}."))
    });
    build_document(title, html, None, None, cut)
}

pub(super) fn from_rendered_html(title: &str, html: String) -> io::Result<Document> {
    build_document(title, html, None, None, None)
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
            text_document(format, title, &source)
        }
        _ => Err(io::Error::other("Wybrany format docelowy jest niedostępny.")),
    }
}

pub(super) fn text_document(format: Format, title: &str, source: &str) -> io::Result<String> {
    Ok(whole_page(title, &render_text(format, source)?, "", ""))
}

// Markdown has no letters, Roman numerals or numbers out of order, so these stay as text.
// It also needs a blank line before a list starting with another number.
fn markdown_list(handlers: &dyn htmd::element_handler::Handlers, element: &htmd::element_handler::Element)
    -> Option<htmd::element_handler::HandlerResult>
{
    let attribute = |name: &str| element.node.attr(name).map(|value| value.to_string());
    let children = element.node.children();
    let is_item = |tag: Option<&str>| tag == Some("li");
    let kind = attribute("type").unwrap_or_default();
    let reversed = attribute("reversed").is_some();
    let start = attribute("start").and_then(|start| start.parse::<i64>().ok());
    let inside_item = element.node.parent().is_some_and(|parent| is_item(parent.tag_name()));
    let frame = |text: &str, apart: bool| {
        let around = if apart || !inside_item { "\n\n" } else { "\n" };
        Some(format!("{around}{text}{around}").into())
    };
    if matches!(kind.as_str(), "" | "1") && !reversed && start.is_none_or(|start| start > 0)
        && !children.iter().any(|child| child.attr("value").is_some())
    {
        let list = handlers.fallback(element)?.content;
        let list = list.trim_matches('\n');
        return frame(list, start.is_some_and(|start| start != 1));
    }
    let count = children.iter().filter(|child| is_item(child.tag_name())).count() as i64;
    let mut next = start.unwrap_or(if reversed { count } else { 1 });
    let mut list = String::new();
    for child in children.iter() {
        let Some(result) = handlers.handle(&child, element.context) else { continue; };
        if !is_item(child.tag_name()) {
            if !result.content.trim().is_empty() {
                let _ = write!(list, "\n{}\n", result.content.trim_matches('\n'));
            }
            continue;
        }
        let number = child.attr("value").and_then(|value| value.to_string().parse().ok()).unwrap_or(next);
        next = if reversed { number.saturating_sub(1) } else { number.saturating_add(1) };
        let label = u32::try_from(number).map_or_else(|_| number.to_string(), |number| written(number, list_format(&kind)));
        // A backslash keeps digits from starting one more list.
        let escape = if label.ends_with(|c: char| c.is_ascii_digit()) { "\\" } else { "" };
        let _ = write!(list, "\n-   {label}{escape}.");
        for (index, line) in result.content.trim_matches('\n').lines().enumerate() {
            let before = match index { 0 => " ", _ if line.is_empty() => "\n", _ => "\n    " };
            list.push_str(before);
            list.push_str(line);
        }
    }
    let list = list.trim_matches('\n');
    if list.is_empty() { None } else { frame(list, false) }
}

fn list_format(kind: &str) -> &'static str {
    match kind {
        "a" => "lowerLetter",
        "A" => "upperLetter",
        "i" => "lowerRoman",
        "I" => "upperRoman",
        _ => "decimal",
    }
}

pub(super) fn html_to_markdown(markup: &str) -> io::Result<String> {
    markdown_converter().build().convert(html_for_markdown(markup))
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
        .convert(html_for_markdown(markup))
}

// Markdown joins neighbouring lists, so a comment has to stand between them.
fn html_for_markdown(markup: &str) -> String {
    const END: &str = "</ol>";
    let cleaned = clean_html(markup).to_string();
    let mut output = String::with_capacity(cleaned.len());
    let mut rest = cleaned.as_str();
    while let Some(at) = rest.find(END) {
        let (before, after) = rest.split_at(at + END.len());
        output.push_str(before);
        if after.trim_start().starts_with("<ol") {
            output.push_str("<!-- -->");
        }
        rest = after;
    }
    output.push_str(rest);
    output
}

fn markdown_converter() -> htmd::HtmlToMarkdownBuilder {
    htmd::HtmlToMarkdown::builder()
        .options(htmd::options::Options { pad_table_cells: false, ..Default::default() })
        .add_handler(vec!["ol"], markdown_list)
        .comment_handler(|_: &dyn htmd::element_handler::Handlers, _: &htmd::node::Node<'_>, _: htmd::element_handler::Context| {
            Some("\n\n<!-- -->\n\n".into())
        })
}

fn build_document(
    title: &str,
    mut markup: String,
    source: Option<String>,
    warning: Option<String>,
    mut cut: Option<String>,
) -> io::Result<Document> {
    if let Some(end) = shorter_end(&markup, PREVIEW_LIMIT) {
        let percent = (end as u64 * 100 / markup.len() as u64).max(1);
        markup.truncate(end);
        cut = Some(match cut {
            Some(cut) => format!("{cut} Ostatnia część może być niepełna."),
            None => format!("Pokazano około {percent} procent treści."),
        });
    }
    let mut before = warning.map(|text| format!("<p>Uwaga: {}</p>", escape(&text))).unwrap_or_default();
    let mut after = "";
    let complete = cut.is_none();
    if let Some(cut) = cut {
        let _ = write!(before, "<p>Uwaga: dokument jest za długi na podgląd i został skrócony. {} \
            Całość otwiera Enter w panelu.</p>", escape(&cut));
        after = "<p>Koniec podglądu. Pokazano początek pliku.</p>";
    }
    let html = whole_page(title, &markup, &before, after);
    drop(markup);
    let page = page_file(&html)?;
    Ok(Document {
        html: if page.is_some() { String::new() } else { html },
        complete,
        source,
        pdf: None,
        page,
        has_pdf_outline: false,
        has_pdf_page_links: false,
    })
}

// Where to end a text that is over the limit, best after a whole paragraph.
fn shorter_end(markup: &str, limit: usize) -> Option<usize> {
    if markup.len() <= limit {
        return None;
    }
    let part = &markup[..markup.floor_char_boundary(limit)];
    let whole = ["</p>", "</li>", "</tr>", "</div>", "</pre>"].iter()
        .filter_map(|tag| Some(part.rfind(tag)? + tag.len())).max().filter(|end| *end > part.len() / 2);
    Some(whole.unwrap_or_else(|| match part.rfind('<') {
        Some(open) if !part[open..].contains('>') => open,
        _ => part.rfind(char::is_whitespace).filter(|end| *end > part.len() / 2).unwrap_or(part.len()),
    }))
}

fn whole_page(title: &str, markup: &str, before: &str, after: &str) -> String {
    let body = clean_html(markup);
    let title = escape(title);
    format!(
        "<!doctype html><html lang=\"pl\"><head><meta charset=\"utf-8\">\
         <meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\">\
         <meta name=\"referrer\" content=\"no-referrer\"><title>{title}</title>\
         <style>:root{{color-scheme:light dark}}body{{font:1rem/1.6 system-ui;margin:1.75rem auto;padding:0 1.25rem;max-width:76ch}}\
         a{{color:LinkText}}th,td{{border:1px solid GrayText;padding:.2rem .6rem}}table{{border-collapse:collapse}}pre{{white-space:pre-wrap}}</style>\
         </head><body><main>{before}{body}{after}</main></body></html>"
    )
}

// Pandoc skips the numbers of single items and the reversed order, so the result has a warning then.
pub(super) fn html_for_offline_conversion(markup: &str) -> (String, Option<String>) {
    let mut sanitizer = html_sanitizer();
    for tag in ["img", "source", "video", "audio"] {
        sanitizer.rm_tag_attributes(tag, ["src", "srcset", "poster"]);
    }
    let html = sanitizer.clean(markup).to_string();
    let changed = html.split('<').any(|tag| {
        let tag = tag.split('>').next().unwrap_or_default();
        tag.starts_with("li ") && tag.contains(" value=") || tag.starts_with("ol ") && tag.contains(" reversed=")
    });
    let warning = changed.then(|| "Numery niektórych punktów list mogą być inne niż w pliku źródłowym.".to_owned());
    (html, warning)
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
        .add_tag_attributes("ol", ["type", "reversed"])
        .add_tag_attributes("li", ["value"])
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
    numbered: bool,
    // Every open list, nothing for bullets.
    lists: Vec<Option<PlainList>>,
    after_number: bool,
    // The place and the digits of the last number, until its item ends.
    label: Option<(usize, String)>,
}

struct PlainList {
    kind: String,
    next: u32,
    reversed: bool,
}

impl PlainHtml {
    fn list_tag(&mut self, tag: &Tag) {
        let attribute = |name: &str| tag.attrs.iter().find(|attr| &*attr.name.local == name).map(|attr| attr.value.to_string());
        let number = |name| attribute(name).and_then(|value| value.parse::<u32>().ok());
        self.drop_repeated_number();
        match (tag.name.as_ref(), tag.kind) {
            (_, TagKind::EndTag) => { self.lists.pop(); }
            ("ol", _) => {
                let reversed = attribute("reversed").is_some();
                // The first number of a reversed list is known only at its end, so it needs the start.
                let next = number("start").or_else(|| (!reversed).then_some(1));
                self.lists.push(next.map(|next| PlainList { kind: attribute("type").unwrap_or_default(), next, reversed }));
            }
            _ => self.lists.push(None),
        }
    }

    fn item(&mut self, tag: &Tag) {
        let value = tag.attrs.iter().find(|attr| &*attr.name.local == "value").and_then(|attr| attr.value.parse().ok());
        if let Some(Some(list)) = self.lists.last_mut() {
            let number = value.unwrap_or(list.next);
            list.next = if list.reversed { number.saturating_sub(1) } else { number.saturating_add(1) };
            let label = written(number, list_format(&list.kind));
            self.write(&format!("{label}. "));
            // Preformatted text keeps the space after the number.
            self.label = Some((self.text.trim_end().len() - label.len() - 1, label));
            self.after_number = true;
        }
    }

    // Some books hide the numbers of a list and type them in the text.
    fn drop_repeated_number(&mut self) {
        let Some((at, label)) = self.label.take() else { return; };
        let rest = self.text[at + label.len() + 1..].trim_start();
        let repeated = rest.strip_prefix(&label).and_then(|rest| rest.strip_prefix(['.', ')']))
            .is_some_and(|rest| !rest.starts_with(|c: char| c.is_ascii_digit()));
        if repeated {
            let end = self.text.len() - rest.len();
            self.text.replace_range(at..end, "");
        }
    }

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
            self.after_number = false;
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
        if let Token::TagToken(tag) = &token && matches!(tag.name.as_ref(), "ol" | "ul") {
            output.list_tag(tag);
        }
        match token {
            Token::CharacterTokens(text) => output.write(&text),
            Token::TagToken(tag) => match (tag.name.as_ref(), tag.kind) {
                ("pre", kind) => {
                    output.blank_lines = 2;
                    output.preformatted = kind == TagKind::StartTag;
                }
                ("p" | "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "div" | "section"
                | "article" | "blockquote" | "ul" | "ol" | "table", _) => {
                    if !output.after_number { output.blank_lines = 2; }
                }
                ("br", TagKind::StartTag) | ("li" | "tr", _) => {
                    output.blank_lines = output.blank_lines.max(1);
                    if &*tag.name == "li" { output.drop_repeated_number(); }
                    if output.numbered && &*tag.name == "li" && tag.kind == TagKind::StartTag {
                        output.item(&tag);
                    }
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
    plain_text(markup, true)
}

fn plain_text(markup: &str, numbered: bool) -> String {
    let input = BufferQueue::default();
    input.push_back(clean_html(markup).to_string().into());
    let tokenizer = Tokenizer::new(PlainHtmlSink(RefCell::new(PlainHtml { numbered, ..PlainHtml::default() })), Default::default());
    let _ = tokenizer.feed(&input);
    tokenizer.end();
    tokenizer.sink.0.into_inner().text.trim().replace('\n', "\r\n")
}

pub(super) fn from_epub(reader: impl Read + Seek, title: &str, canceled: &AtomicBool) -> io::Result<Document> {
    let book = epub_markup(reader, PREVIEW_LIMIT, canceled)?;
    // Cleaned chapters can take more space than their source.
    let cut = shorter_end(&book.html, PREVIEW_LIMIT).and_then(|end| {
        const START: &str = "<article><span id=\"epub-rozdzial-";
        let start = book.html[..end].rfind(START)? + START.len();
        let chapter = book.html[start..].split('"').next()?.parse::<usize>().ok()?;
        let last = book.places.get(chapter - 1)?;
        Some(format!("Pokazano części książki od 1 do {last} z {}.", book.total))
    });
    build_document(title, book.html, None, book.warning, cut.or(book.cut))
}

fn check_canceled(canceled: &AtomicBool) -> io::Result<()> {
    if canceled.load(Ordering::Acquire) { Err(io::ErrorKind::Interrupted.into()) } else { Ok(()) }
}

// The text and its warning for a conversion, which reports the warning on its own.
pub(super) fn whole_epub(reader: impl Read + Seek, title: &str, canceled: &AtomicBool) -> io::Result<(String, Option<String>)> {
    let book = epub_markup(reader, CONVERSION_LIMIT, canceled)?;
    if book.cut.is_some() {
        return Err(io::Error::other(CONVERSION_TOO_LONG));
    }
    Ok((whole_page(title, &book.html, "", ""), book.warning))
}

struct Book {
    html: String,
    warning: Option<String>,
    cut: Option<String>,
    total: usize,
    // The number in the table of contents of every chapter read.
    places: Vec<usize>,
}

fn epub_markup(reader: impl Read + Seek, limit: usize, canceled: &AtomicBool) -> io::Result<Book> {
    let mut archive = ZipArchive::new(reader).map_err(io::Error::other)?;
    let mut chapters = Vec::new();
    let mut loaded_bytes = 0;
    let mut cut = None;
    let mut missing = 0;
    let mut warning: Option<String> = None;
    let spine = epub_spine(&mut archive)?;
    let total = spine.len();
    let mut places = Vec::new();
    for (entry, place) in spine.into_iter().zip(1..) {
        check_canceled(canceled)?;
        let found = match entry {
            Some((url, path)) => part_bytes(&mut archive, &path)?.map(|chapter| (url, path, chapter)),
            None => None,
        };
        let Some((url, path, chapter)) = found else {
            missing += 1;
            continue;
        };
        let Decoded { text: mut chapter, warning: decoding } = decode(&chapter, true, false);
        loaded_bytes += chapter.len();
        if loaded_bytes > limit {
            if chapters.is_empty() {
                chapter.truncate(shorter_end(&chapter, limit).unwrap_or(chapter.len()));
                cut = Some(format!("Pokazano początek pierwszej z {total} części książki."));
            } else {
                cut = Some(format!("Pokazano części książki od 1 do {} z {total}.", chapters.len() + missing));
                break;
            }
        }
        warning = warning.or(decoding);
        chapters.push((url, path, chapter));
        places.push(place);
        if cut.is_some() {
            break;
        }
    }
    if missing > 0 {
        let warning = warning.get_or_insert_default();
        if !warning.is_empty() {
            warning.push(' ');
        }
        let _ = write!(warning, "W pliku EPUB brakuje {missing} z {total} części wymienionych w spisie.");
    }
    let mut routes = HashMap::new();
    for (index, (_, path, _)) in chapters.iter().enumerate() {
        routes.entry(path.clone()).or_insert(index);
    }
    let routes = Arc::new(routes);
    let mut markup = String::new();
    for (index, (url, _, chapter)) in chapters.into_iter().enumerate() {
        check_canceled(canceled)?;
        let cleaned = clean_epub_chapter(&chapter, index, url, Arc::clone(&routes));
        if !cleaned.trim().is_empty() {
            append_epub_article(&mut markup, index, &cleaned);
        }
    }
    if markup.is_empty() {
        return Err(io::Error::other(if total == 0 {
            "Spis treści tego pliku EPUB nie wymienia żadnych części książki."
        } else if missing == total {
            "W pliku EPUB brakuje wszystkich części książki wymienionych w spisie."
        } else {
            "Części tej książki EPUB nie zawierają tekstu."
        }));
    }
    Ok(Book { html: markup, warning, cut, total, places })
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
    let doc = build_document("Test", body, None, None, None).unwrap();
    assert_eq!(doc.html.matches("<article>").count(), 2);
    assert!(doc.html.contains("<h2>Rozdział 1</h2>"));
    assert!(!doc.html.contains("Rozdział 2"));
    assert!(doc.html.contains("<h3 id=\"abc\">"));
}

// An entry without a file in the book is empty.
fn epub_spine<R: Read + Seek>(archive: &mut ZipArchive<R>) -> io::Result<Vec<Option<(url::Url, String)>>> {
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
        let url = attr(node, "idref").and_then(|id| manifest.get(id)).and_then(|href| base.join(href).ok());
        paths.push(match url {
            Some(url) => epub_book_path(&url)?.map(|path| (url, path)),
            None => None,
        });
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
    for entry in paths {
        let chapter = entry.map(|(_, path)| part_bytes(&mut archive, &path)).transpose()?.flatten()
            .ok_or_else(|| io::Error::other("W EPUB brakuje rozdziału ze spisu treści."))?;
        loaded += chapter.len();
        if loaded > 64 * 1024 * 1024 {
            return Err(io::Error::other("EPUB przekracza rozmiar obsługiwany przez odczyt statystyk."));
        }
        visit(&plain_text(&decode(&chapter, true, false).text, false))?;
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
    // The fallback repeats the text of a text box.
    let paragraphs = body.descendants().filter(|node| {
        node.has_tag_name("p") && !node.ancestors().any(|node| node.has_tag_name("Fallback"))
    });
    for paragraph in paragraphs {
        if !output.is_empty() {
            output.push('\n');
        }
        for item in paragraph.descendants().filter(|node| node.is_element()) {
            if item.ancestors().skip(1).take_while(|node| *node != paragraph)
                .any(|node| ["p", "del", "moveFrom"].contains(&node.tag_name().name()))
            {
                continue;
            }
            match item.tag_name().name() {
                "t" => output.push_str(item.text().unwrap_or_default()),
                "noBreakHyphen" => output.push('-'),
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
    part_bytes(archive, path)?.map(|bytes| match decode(&bytes, true, false) {
        Decoded { text, warning: None } => Ok(text),
        _ => Err(io::Error::other("Część dokumentu zawiera znaki, których nie można odczytać.")),
    }).transpose()
}

fn part_bytes<R: Read + Seek>(archive: &mut ZipArchive<R>, path: &str) -> io::Result<Option<Vec<u8>>> {
    use zip::result::ZipError;
    let entry = match archive.by_name(path) {
        Ok(entry) => entry,
        Err(ZipError::FileNotFound) => return Ok(None),
        Err(error) => return Err(io::Error::other(error)),
    };
    let mut buffer = Vec::new();
    entry.take(XML_LIMIT + 1).read_to_end(&mut buffer)?;
    if buffer.len() as u64 > XML_LIMIT {
        return Err(io::Error::other(
            "Część dokumentu ma ponad 32 MB. Otwórz go klawiszem Enter w panelu.",
        ));
    }
    Ok(Some(buffer))
}

pub(super) fn from_docx(reader: impl Read + Seek, title: &str, canceled: &AtomicBool) -> io::Result<Document> {
    let (markup, warning) = docx_markup(reader, canceled)?;
    build_document(title, markup, None, warning, None)
}

pub(super) fn whole_docx(reader: impl Read + Seek, title: &str, canceled: &AtomicBool) -> io::Result<(String, Option<String>)> {
    let (markup, warning) = docx_markup(reader, canceled)?;
    check_canceled(canceled)?;
    Ok((whole_page(title, &markup, "", ""), warning))
}

fn docx_markup(reader: impl Read + Seek, canceled: &AtomicBool) -> io::Result<(String, Option<String>)> {
    let mut archive = ZipArchive::new(reader).map_err(io::Error::other)?;
    let body = part(&mut archive, "word/document.xml")?
        .ok_or_else(|| io::Error::other("Brak głównej części dokumentu Word."))?;
    let styles = part(&mut archive, "word/styles.xml")?;
    let numbering = part(&mut archive, "word/numbering.xml")?;
    let settings = part(&mut archive, "word/settings.xml")?;
    let mut read = |path: &str| part(&mut archive, path);
    let links = [
        read("word/_rels/document.xml.rels")?,
        read("word/_rels/footnotes.xml.rels")?,
        read("word/_rels/endnotes.xml.rels")?,
    ];
    let notes = [read("word/footnotes.xml")?, read("word/endnotes.xml")?];
    let body = parse_xml(&body)?;
    let styles = styles.as_deref().map(parse_xml).transpose()?;
    let numbering = numbering.as_deref().map(parse_xml).transpose()?;
    let settings = settings.as_deref().map(parse_xml).transpose()?;
    let links = links.iter().map(|part| part.as_deref().map(parse_xml).transpose()).collect::<io::Result<Vec<_>>>()?;
    let notes = notes.iter().map(|part| part.as_deref().map(parse_xml).transpose()).collect::<io::Result<Vec<_>>>()?;
    let render = Word::new(body.root_element(), styles.as_ref(), &links, numbering.as_ref(), &notes, settings.as_ref(), canceled);
    let body = child(body.root_element(), "body")
        .ok_or_else(|| io::Error::other("Brak treści dokumentu Word."))?;
    let mut markup = String::new();
    render.blocks(body, &mut markup, 0)?;
    render.notes(&mut markup)?;
    Ok((markup, render.warning()))
}

fn parse_xml(input: &str) -> io::Result<Xml<'_>> {
    let options = ParsingOptions {
        nodes_limit: 4_000_000,
        allow_dtd: false,
        ..ParsingOptions::default()
    };
    Xml::parse_with_options(input, options).map_err(io::Error::other)
}

pub(super) fn child<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<Node<'a, 'input>> {
    node.children().find(|node| node.has_tag_name(name))
}

pub(super) fn attr<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<&'a str> {
    node.attributes()
        .find(|attr| attr.name() == name)
        .map(|attr| attr.value())
}

pub(super) fn value<'a, 'input>(node: Node<'a, 'input>, name: &str) -> Option<&'a str> {
    child(node, name).and_then(|node| attr(node, "val"))
}

// Footnotes and endnotes, in the order used by the arrays of parts.
const NOTE_KINDS: [(&str, &str, &str); 2] = [
    ("footnote", "Przypisy dolne", "decimal"),
    ("endnote", "Przypisy końcowe", "lowerRoman"),
];

const WORD_TOO_LONG: &str = "Dokument ma ponad 64 MB tekstu. Otwórz go klawiszem Enter w panelu.";

struct Note<'a, 'input> {
    kind: usize,
    label: String,
    node: Node<'a, 'input>,
}

struct OpenList {
    level: usize,
    tag: &'static str,
    kind: &'static str,
    next: u32,
}

// A tracked change that removes or moves away the whole paragraph with its number.
fn removed(paragraph: Node<'_, '_>) -> bool {
    let gone = |node: Node<'_, '_>| node.has_tag_name("del") || node.has_tag_name("moveFrom");
    child(paragraph, "pPr").and_then(|p| child(p, "rPr")).is_some_and(|mark| mark.children().any(gone))
        && !paragraph.descendants().any(|node| {
            matches!(node.tag_name().name(), "t" | "sym" | "noBreakHyphen" | "drawing" | "pict" | "object" | "oMath"
                | "footnoteReference" | "endnoteReference")
                && !node.ancestors().take_while(|other| *other != paragraph).any(gone)
        })
}

// Rows and cells can be wrapped in content controls and tracked changes.
fn unwrapped<'a, 'input>(parent: Node<'a, 'input>, tag: &str, depth: usize) -> Vec<Node<'a, 'input>> {
    let mut found = Vec::new();
    for node in parent.children() {
        if node.has_tag_name(tag) {
            found.push(node);
        } else if depth < 16 && matches!(node.tag_name().name(), "sdt" | "sdtContent" | "customXml" | "ins" | "moveTo") {
            found.extend(unwrapped(node, tag, depth + 1));
        }
    }
    found
}

fn alternative<'a, 'input>(node: Node<'a, 'input>) -> Option<Node<'a, 'input>> {
    child(node, "Choice").or_else(|| child(node, "Fallback"))
}

// Symbol fonts keep their own signs under the codes of letters.
fn symbol(font: &str, code: &str) -> Option<char> {
    const SYMBOL: &str = "\u{a2}′\u{a3}≤\u{a5}∞\u{ab}↔\u{ac}←\u{ad}↑\u{ae}→\u{af}↓\u{b0}°\u{b1}±\u{b2}″\u{b3}≥\u{b4}×\u{b5}∝\u{b6}∂\
        \u{b7}•\u{b8}÷\u{b9}≠\u{ba}≡\u{bb}≈\u{bc}…\u{c6}∅\u{c7}∩\u{c8}∪\u{ce}∈\u{d0}∠\u{d5}∏\u{d6}√\u{d8}¬\u{d9}∧\u{da}∨\u{db}⇔\u{de}⇒\u{e5}∑\u{f2}∫";
    const WINGDINGS: &str = "\u{28}☎\u{2a}✉\u{4a}☺\u{6c}●\u{6e}■\u{6f}□\u{71}□\u{75}◆\u{76}❖\u{9f}•\u{a7}▪\u{a8}☐\u{d8}➢\
        \u{df}←\u{e0}→\u{e1}↑\u{e2}↓\u{e8}➔\u{fb}✗\u{fc}✓\u{fd}☒\u{fe}☑";
    const WINGDINGS_2: &str = "\u{4f}✗\u{50}✓\u{51}☒\u{52}☑\u{53}☒\u{54}☒\u{a3}☐";
    const GREEK: [&str; 2] = ["ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ", "αβχδεφγηιϕκλμνοπθρστυϖωξψζ"];
    let code = u32::from_str_radix(code, 16).ok()?;
    let own = if (0xf000..=0xf0ff).contains(&code) { code - 0xf000 } else { code };
    let sign = char::from_u32(own)?;
    let find = |signs: &str| {
        let mut signs = signs.chars();
        std::iter::from_fn(|| signs.next().zip(signs.next())).find(|(from, _)| *from == sign).map(|(_, to)| to)
    };
    match font.to_ascii_lowercase().as_str() {
        "symbol" => match sign {
            'A'..='Z' => GREEK[0].chars().nth((own - 0x41) as usize),
            'a'..='z' => GREEK[1].chars().nth((own - 0x61) as usize),
            '-' => Some('−'),
            '(' | ')' | '+' | ',' | '.' | '/' | '0'..='9' | ':'..='?' | '[' | ']' | '{' | '|' | '}' | ' ' | '!' | '#' | '%' | '&' => Some(sign),
            _ => find(SYMBOL),
        },
        "wingdings" => find(WINGDINGS),
        "wingdings 2" => find(WINGDINGS_2),
        "wingdings 3" | "webdings" | "mt extra" | "marlett" => None,
        _ => (own == code && !sign.is_control() && !('\u{e000}'..='\u{f8ff}').contains(&sign)).then_some(sign),
    }
}

struct Word<'a, 'input> {
    styles: HashMap<&'a str, Node<'a, 'input>>,
    // The links of the document itself, then of its footnotes and endnotes.
    links: Vec<HashMap<&'a str, &'a str>>,
    part: Cell<usize>,
    numbering: Numbering<'a, 'input>,
    note_sources: Vec<HashMap<&'a str, Node<'a, 'input>>>,
    // The settings of notes: of every section in order, then of the whole document.
    sections: Vec<Node<'a, 'input>>,
    settings: Option<Node<'a, 'input>>,
    section: Cell<usize>,
    // The last number and its section, for each kind.
    note_numbers: Cell<[Option<(u32, usize)>; 2]>,
    notes: RefCell<Vec<Note<'a, 'input>>>,
    note_places: RefCell<HashMap<(usize, &'a str), usize>>,
    // Text boxes wait for the end of the paragraph they are anchored in.
    boxes: RefCell<Vec<Node<'a, 'input>>>,
    not_shown: RefCell<Vec<&'static str>>,
    pages_restart_notes: Cell<bool>,
    canceled: &'a AtomicBool,
}

impl<'a, 'input: 'a> Word<'a, 'input> {
    fn new(
        root: Node<'a, 'input>,
        styles: Option<&'a Xml<'input>>,
        links: &'a [Option<Xml<'input>>],
        numbering: Option<&'a Xml<'input>>,
        notes: &'a [Option<Xml<'input>>],
        settings: Option<&'a Xml<'input>>,
        canceled: &'a AtomicBool,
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
            links: links.iter().map(|links| nodes(links.as_ref())
                .filter(|node| {
                    node.has_tag_name("Relationship")
                        && attr(*node, "TargetMode") == Some("External")
                        && attr(*node, "Type").is_some_and(|kind| kind.ends_with("/hyperlink"))
                })
                .filter_map(|node| Some((attr(node, "Id")?, attr(node, "Target")?)))
                .collect()).collect(),
            part: Cell::new(0),
            numbering: Numbering::new(nodes(numbering)),
            note_sources: notes.iter().zip(NOTE_KINDS).map(|(notes, (tag, ..))| nodes(notes.as_ref())
                .filter(|node| node.has_tag_name(tag))
                .filter_map(|node| Some((attr(node, "id")?, node)))
                .collect()).collect(),
            // A tracked change keeps the old settings of a section inside the new ones.
            sections: root.descendants().filter(|node| node.has_tag_name("sectPr")
                && node.parent().is_some_and(|parent| !parent.has_tag_name("sectPrChange"))).collect(),
            settings: settings.map(|xml| xml.root_element()),
            section: Cell::new(0),
            note_numbers: Cell::default(),
            notes: RefCell::default(),
            note_places: RefCell::default(),
            boxes: RefCell::default(),
            not_shown: RefCell::default(),
            pages_restart_notes: Cell::new(false),
            canceled,
        }
    }

    fn note_setting(&self, kind: usize, name: &str) -> Option<&'a str> {
        let group = if kind == 0 { "footnotePr" } else { "endnotePr" };
        [self.sections.get(self.section.get()).copied(), self.settings].into_iter().flatten()
            .find_map(|node| value(child(node, group)?, name))
    }

    fn note_number(&self, kind: usize) -> u32 {
        let section = self.section.get();
        let mut numbers = self.note_numbers.get();
        let restart = self.note_setting(kind, "numRestart");
        if restart == Some("eachPage") {
            self.pages_restart_notes.set(true);
        }
        // A reference inside a note comes after the last section.
        let number = match numbers[kind] {
            Some((last, place)) if self.part.get() != 0 || place == section || restart != Some("eachSect") => last.saturating_add(1),
            _ => self.note_setting(kind, "numStart").and_then(|start| start.parse().ok()).unwrap_or(1),
        };
        numbers[kind] = Some((number, section));
        self.note_numbers.set(numbers);
        number
    }

    fn note_reference(&self, node: Node<'a, 'input>, kind: usize, out: &mut String) {
        let Some((&id, &source)) = attr(node, "id").and_then(|id| self.note_sources.get(kind)?.get_key_value(id)) else { return; };
        let mut notes = self.notes.borrow_mut();
        let known = self.note_places.borrow().get(&(kind, id)).copied();
        let number = known.unwrap_or(notes.len() + 1);
        if known.is_none() {
            // A mark typed by the author follows in the text and is not counted.
            let own_mark = attr(node, "customMarkFollows").is_some_and(|value| !matches!(value, "0" | "false"));
            let label = if own_mark {
                "*".to_owned()
            } else {
                written(self.note_number(kind), self.note_setting(kind, "numFmt").unwrap_or(NOTE_KINDS[kind].2))
            };
            notes.push(Note { kind, label, node: source });
            self.note_places.borrow_mut().insert((kind, id), number);
            let _ = write!(out, "<a id=\"odsylacz-{number}\"");
        } else {
            out.push_str("<a");
        }
        let _ = write!(out, " href=\"#przypis-{number}\">[{}]</a>", escape(&notes[number - 1].label));
    }

    fn notes(&self, out: &mut String) -> io::Result<()> {
        let mut sections = [String::new(), String::new()];
        let mut index = 0;
        // A note can itself refer to another one, so the list may grow on the way.
        loop {
            let next = self.notes.borrow().get(index).map(|note| (note.kind, note.label.clone(), note.node));
            let Some((kind, label, node)) = next else { break; };
            index += 1;
            self.part.set(kind + 1);
            let mut text = String::new();
            self.blocks(node, &mut text, 0)?;
            let back = format!("<p><span id=\"przypis-{index}\" tabindex=\"-1\"></span><a href=\"#odsylacz-{index}\">[{}]</a> ", escape(&label));
            match text.strip_prefix("<p>") {
                Some(rest) => sections[kind].extend([back.as_str(), rest]),
                None => sections[kind].extend([back.as_str(), "</p>", &text]),
            }
            if out.len() + sections[0].len() + sections[1].len() > CONVERSION_LIMIT {
                return Err(io::Error::other(WORD_TOO_LONG));
            }
        }
        for (section, (_, title, _)) in sections.iter().zip(NOTE_KINDS).filter(|(section, _)| !section.is_empty()) {
            let _ = write!(out, "<section><h2>{title}</h2>{section}</section>");
        }
        Ok(())
    }

    fn skip(&self, what: &'static str) {
        let mut not_shown = self.not_shown.borrow_mut();
        if !not_shown.contains(&what) {
            not_shown.push(what);
        }
    }

    fn warning(&self) -> Option<String> {
        let mut parts = Vec::new();
        let not_shown = self.not_shown.borrow();
        if !not_shown.is_empty() {
            parts.push(format!("Dokument zawiera elementy, których treści tu nie ma: {}.", not_shown.join(", ")));
        }
        if self.pages_restart_notes.get() {
            parts.push("W dokumencie numery przypisów zaczynają się od nowa na każdej stronie, tutaj są kolejne.".to_owned());
        }
        (!parts.is_empty()).then(|| parts.join(" "))
    }

    // The text boxes of a drawing, with a mark for what cannot be shown as text.
    fn drawing(&self, node: Node<'a, 'input>, out: &mut String) -> io::Result<()> {
        let mut waiting = vec![node];
        while let Some(node) = waiting.pop() {
            check_canceled(self.canceled)?;
            match node.tag_name().name() {
                // A nested box is found later, with the text of the outer one.
                "txbxContent" => {
                    self.boxes.borrow_mut().push(node);
                    continue;
                }
                "chart" | "relIds" => {
                    self.skip("wykresy lub diagramy");
                    out.push_str(" [wykres lub diagram] ");
                }
                // Old WordArt.
                "textpath" => {
                    if let Some(text) = attr(node, "string") {
                        let _ = write!(out, " {} ", escape(text));
                    }
                }
                _ => {}
            }
            waiting.extend(node.children().rev().filter(Node::is_element));
        }
        Ok(())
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

    // Counts the paragraph when it is numbered directly or through its style.
    fn list(&self, properties: Node<'a, 'input>) -> Option<(usize, Item)> {
        let style = value(properties, "pStyle");
        let own = child(properties, "numPr");
        let mut list = own.and_then(|node| value(node, "numId"));
        let mut level = own.and_then(|node| value(node, "ilvl")).and_then(|level| level.parse().ok());
        let mut id = style;
        for _ in 0..16 {
            let Some((name, node)) = id.filter(|_| list.is_none()).and_then(|id| Some((id, *self.styles.get(id)?))) else { break; };
            if let Some(node) = child(node, "pPr").and_then(|node| child(node, "numPr")) {
                list = value(node, "numId");
                level = level.or_else(|| {
                    let tied = |style| self.numbering.style_level(list?, style, &self.styles);
                    tied(style?).or_else(|| tied(name)).or_else(|| value(node, "ilvl")?.parse().ok())
                });
            }
            id = value(node, "basedOn");
        }
        let list = list.filter(|id| *id != "0")?;
        let level = level.unwrap_or(0);
        Some((level, self.numbering.next(list, level, &self.styles)))
    }

    fn close_lists(open: &mut Vec<OpenList>, level: usize, out: &mut String) {
        while let Some(list) = open.pop_if(|list| list.level >= level) {
            let _ = write!(out, "</li></{}>", list.tag);
        }
    }

    fn open_item(open: &mut Vec<OpenList>, level: usize, shape: &Shape, out: &mut String) {
        let (tag, kind, number) = match *shape {
            Shape::Number { kind, number } => ("ol", kind, number),
            _ => ("ul", "", 0),
        };
        Self::close_lists(open, level + 1, out);
        // Another number starts a new list, because converters ignore the number of a single item.
        if let Some(list) = open.last_mut().filter(|list| {
            list.level == level && list.tag == tag && list.kind == kind && list.next == number
        }) {
            out.push_str("</li><li>");
            list.next = number.saturating_add(u32::from(tag == "ol"));
            return;
        }
        Self::close_lists(open, level, out);
        let _ = write!(out, "<{tag}");
        if tag == "ol" && kind != "1" {
            let _ = write!(out, " type=\"{kind}\"");
        }
        if tag == "ol" && number != 1 {
            let _ = write!(out, " start=\"{number}\"");
        }
        out.push_str("><li>");
        open.push(OpenList { level, tag, kind, next: number.saturating_add(u32::from(tag == "ol")) });
    }

    fn blocks(&self, parent: Node<'a, 'input>, out: &mut String, depth: usize) -> io::Result<()> {
        if depth > 16 {
            return Err(io::Error::other(
                "Dokument zawiera zbyt wiele zagnieżdżonych elementów.",
            ));
        }
        let mut open = Vec::new();
        for node in parent.children().filter(Node::is_element) {
            check_canceled(self.canceled)?;
            let paragraph = node.has_tag_name("p");
            let properties = child(node, "pPr").filter(|_| paragraph);
            let ends_section = properties.is_some_and(|p| child(p, "sectPr").is_some());
            if paragraph && removed(node) {
                self.section.set(self.section.get() + usize::from(ends_section));
                continue;
            }
            let heading = properties.and_then(|p| self.heading(p));
            let item = properties.and_then(|p| self.list(p));
            let list_level = item.as_ref().filter(|_| heading.is_none()).map(|(level, _)| *level);
            if !paragraph && matches!(node.tag_name().name(), "sectPr" | "bookmarkStart" | "bookmarkEnd" | "proofErr" | "del" | "moveFrom"
                | "commentRangeStart" | "commentRangeEnd" | "moveFromRangeStart" | "moveFromRangeEnd" | "moveToRangeStart" | "moveToRangeEnd") {
                continue;
            }
            if list_level.is_none() {
                Self::close_lists(&mut open, 0, out);
            }
            match node.tag_name().name() {
                "p" => match (item, list_level) {
                    (Some((level, Item { shape: shape @ (Shape::Bullet | Shape::Number { .. }), .. })), Some(_)) => {
                        Self::open_item(&mut open, level, &shape, out);
                        self.inline(node, out, 0)?;
                    }
                    (item, _) => {
                        if let Some(level) = list_level {
                            Self::close_lists(&mut open, level, out);
                        }
                        let tag = heading.map_or_else(|| "p".to_owned(), |level| format!("h{level}"));
                        let _ = write!(out, "<{tag}>");
                        if let Some((_, item)) = item.filter(|(_, item)| !item.label.is_empty()) {
                            let _ = write!(out, "{} ", escape(&item.label));
                        }
                        self.inline(node, out, 0)?;
                        let _ = write!(out, "</{tag}>");
                    }
                },
                "tbl" => {
                    out.push_str("<table><tbody>");
                    for row in unwrapped(node, "tr", 0) {
                        if child(row, "trPr").is_some_and(|p| child(p, "del").is_some()) {
                            continue;
                        }
                        out.push_str("<tr>");
                        let header = child(row, "trPr")
                            .and_then(|p| child(p, "tblHeader"))
                            .is_some();
                        let (start, end) = if header {
                            ("<th scope=\"col\">", "</th>")
                        } else {
                            ("<td>", "</td>")
                        };
                        for cell in unwrapped(row, "tc", 0) {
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
                "customXml" | "ins" | "moveTo" => self.blocks(node, out, depth + 1)?,
                "AlternateContent" => {
                    if let Some(content) = alternative(node) {
                        self.blocks(content, out, depth + 1)?;
                    }
                }
                "oMathPara" | "oMath" => {
                    self.skip("wzory");
                    out.push_str("<p>[wzór]</p>");
                }
                "altChunk" | "subDoc" => self.skip("dołączone dokumenty"),
                _ => {}
            }
            if paragraph {
                for text in self.boxes.take() {
                    self.blocks(text, out, depth + 1)?;
                }
                self.section.set(self.section.get() + usize::from(ends_section));
            }
            if out.len() > CONVERSION_LIMIT {
                return Err(io::Error::other(WORD_TOO_LONG));
            }
        }
        Self::close_lists(&mut open, 0, out);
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
                "tab" | "ptab" => out.push_str(" "),
                "noBreakHyphen" => out.push('-'),
                "sym" => match symbol(attr(node, "font").unwrap_or_default(), attr(node, "char").unwrap_or_default()) {
                    Some(symbol) => out.push_str(&escape(symbol.encode_utf8(&mut [0; 4]))),
                    None => {
                        self.skip("nietypowe symbole");
                        out.push_str("[symbol]");
                    }
                },
                "bookmarkStart" => {
                    if let Some(name) = attr(node, "name").filter(|name| *name != "_GoBack") {
                        out.push_str(&format!("<span id=\"{}\" tabindex=\"-1\"></span>", escape(name)));
                    }
                }
                "hyperlink" => {
                    let link = attr(node, "id")
                        .and_then(|id| self.links.get(self.part.get())?.get(id))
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
                "r" | "smartTag" | "ins" | "moveTo" | "customXml" | "fldSimple" | "sdt" | "sdtContent" | "dir" | "bdo"
                | "ruby" | "rubyBase" => {
                    self.inline(node, out, depth + 1)?
                }
                "AlternateContent" => {
                    if let Some(content) = alternative(node) {
                        self.inline(content, out, depth + 1)?;
                    }
                }
                "oMath" | "oMathPara" => {
                    self.skip("wzory");
                    out.push_str(" [wzór] ");
                }
                "object" => {
                    self.skip("osadzone obiekty");
                    out.push_str(" [obiekt] ");
                }
                "pict" => self.drawing(node, out)?,
                "footnoteReference" => self.note_reference(node, 0, out),
                "endnoteReference" => self.note_reference(node, 1, out),
                "drawing" => {
                    if let Some(description) = node
                        .descendants()
                        .find(|node| node.has_tag_name("docPr"))
                        .and_then(|node| attr(node, "descr").or_else(|| attr(node, "title")))
                    {
                        out.push_str(&format!(" <span>{}</span> ", escape(description)));
                    }
                    self.drawing(node, out)?;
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

    static GO: AtomicBool = AtomicBool::new(false);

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
        assert_eq!(decode(&raw, true, false).text, s);
        assert_eq!(decode(b"abc\xf0\x9f\x98", true, true).text, "abc");
        assert!(decode(b"abc\xf0\x9f\x98", true, false).warning.is_some());
    }

    #[test]
    fn structured_office_formats_preview_only_safe_rendered_markup() {
        for (file, reader) in [("Dokument.ODT", "odt"), ("List.RTF", "rtf")] {
            let path = Path::new(file);
            assert_eq!(Format::for_path(path).and_then(Format::pandoc_reader), Some(reader));
            assert_eq!(Format::convertible(path).and_then(Format::pandoc_reader), Some(reader));
            let view = from_rendered_html(file,
                "<h1>Nagłówek</h1><ul><li>Punkt</li></ul><a href='https://example.test/'>Link</a><script>alert(1)</script>".to_owned()).unwrap();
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
        let document = from_text(Format::Markdown, "Tytuł < 5", decode(source.as_bytes(), false, false), false).unwrap();
        assert!(document.html.contains("<h1>Zażółć</h1>"));
        assert!(document.html.contains("href=\"https://example.test/\""));
        assert!(document.html.contains("<li>Punkt</li>"));
        assert!(document.html.contains("<title>Tytuł &lt; 5</title>"));
        assert!(!document.html.contains("bad()"));
        assert_eq!(document.source.as_deref(), Some(source));

        let source = r##"<h2 id="cel" onclick="bad()">Tytuł</h2><a href="#cel">Przejdź</a><a href="javascript:bad()">Wpis</a><iframe src="https://example.test/"></iframe>"##;
        let html = from_text(Format::Html, "HTML", decode(source.as_bytes(), true, true), true).unwrap();
        assert!(html.html.contains("<h2 id=\"cel\">Tytuł</h2>"));
        assert!(html.html.contains("href=\"#cel\""));
        assert!(html.html.contains("Pokazano początek pliku."));
        assert!(!html.html.contains("bad()"));
        assert!(!html.html.contains("<iframe"));
        assert!(html.html.contains("default-src 'none'"));
    }

    fn package(parts: &[(&str, &[u8])]) -> Cursor<Vec<u8>> {
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (path, contents) in parts {
            zip.start_file(*path, SimpleFileOptions::default()).unwrap();
            zip.write_all(contents).unwrap();
        }
        zip.finish().unwrap()
    }

    fn book(chapters: &[&[u8]]) -> Cursor<Vec<u8>> {
        let names: Vec<_> = (1..=chapters.len()).map(|n| format!("r{n}.xhtml")).collect();
        let list = |entry: &str| names.iter().map(|name| entry.replace('@', name)).collect::<String>();
        let opf = format!("<package><manifest>{}</manifest><spine>{}</spine></package>",
            list("<item id='@' href='@'/>"), list("<itemref idref='@'/>"));
        let mut parts: Vec<(&str, &[u8])> = vec![
            ("META-INF/container.xml", b"<container><rootfile full-path='k.opf'/></container>"),
            ("k.opf", opf.as_bytes()),
        ];
        parts.extend(names.iter().map(String::as_str).zip(chapters.iter().copied()));
        package(&parts)
    }

    #[test]
    fn epub_chapters_honor_their_encoding_and_warn_about_a_guess() {
        let declared = b"<?xml version='1.0' encoding='iso-8859-2'?><p>\xb6nieg</p>";
        let view = from_epub(book(&[declared, "<p>łąka</p>".as_bytes()]), "K", &GO).unwrap();
        assert!(view.html.contains("śnieg") && view.html.contains("łąka") && !view.html.contains("Uwaga"));
        let guessed = b"<p>\x9cnieg</p>";
        assert!(from_epub(book(&[declared, guessed]), "K", &GO).unwrap().html.contains("<main><p>Uwaga: "));
        let (html, warning) = whole_epub(book(&[declared, guessed]), "K", &GO).unwrap();
        assert!(html.matches("śnieg").count() == 2 && !html.contains("Uwaga") && warning.is_some());
    }

    const W: &str = "xmlns:w='urn:w' xmlns:r='urn:r' xmlns:mc='urn:mc' xmlns:wps='urn:wps' xmlns:m='urn:m'";

    fn word(body: &str, numbering: &str, styles: &str, more: &[(&str, &str)]) -> String {
        let document = format!("<w:document {W}><w:body>{body}</w:body></w:document>");
        let numbering = format!("<w:numbering {W}>{numbering}</w:numbering>");
        let styles = format!("<w:styles {W}>{styles}</w:styles>");
        let mut parts = vec![("word/document.xml", document.as_bytes()), ("word/numbering.xml", numbering.as_bytes()),
            ("word/styles.xml", styles.as_bytes())];
        parts.extend(more.iter().map(|(path, text)| (*path, text.as_bytes())));
        let html = from_docx(package(&parts), "Umowa", &GO).unwrap().html;
        let start = html.find("<main>").unwrap() + 6;
        html[start..html.find("</main>").unwrap()].to_owned()
    }

    fn item(list: u8, level: u8, text: &str) -> String {
        format!("<w:p><w:pPr><w:numPr><w:ilvl w:val='{level}'/><w:numId w:val='{list}'/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")
    }

    fn paragraph(style: &str, text: &str) -> String {
        format!("<w:p><w:pPr><w:pStyle w:val='{style}'/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")
    }

    fn level(number: u8, format: &str, text: &str, more: &str) -> String {
        format!("<w:lvl w:ilvl='{number}'>{more}<w:numFmt w:val='{format}'/><w:lvlText w:val='{text}'/></w:lvl>")
    }

    fn lists(levels: &str, more: &str) -> String {
        format!("<w:abstractNum w:abstractNumId='0'>{levels}</w:abstractNum><w:num w:numId='1'><w:abstractNumId w:val='0'/></w:num>{more}")
    }

    #[test]
    fn docx_numbers_continue_over_levels_and_interrupting_paragraphs() {
        let levels = [level(0, "decimal", "%1.", ""), level(1, "lowerLetter", "%2)", "")].concat();
        let body = [item(1, 0, "Raz"), item(1, 1, "A"), item(1, 1, "B"), item(1, 0, "Dwa"),
            paragraph("", "Zwykły"), item(1, 0, "Trzy"), item(1, 1, "Znowu A")].concat();
        let html = word(&body, &lists(&levels, ""), "", &[]);
        assert_eq!(html, "<ol><li>Raz<ol type=\"a\"><li>A</li><li>B</li></ol></li><li>Dwa</li></ol>\
            <p>Zwykły</p><ol start=\"3\"><li>Trzy<ol type=\"a\"><li>Znowu A</li></ol></li></ol>");
        assert_eq!(html_to_text(&html), "1. Raz\r\n\r\na. A\r\nb. B\r\n\r\n2. Dwa\r\n\r\nZwykły\r\n\r\n3. Trzy\r\n\r\na. Znowu A");
        let markdown = html_to_markdown(&html).unwrap();
        assert_eq!(markdown, "1.  Raz\n    -   a. A\n    -   b. B\n2.  Dwa\n\nZwykły\n\n3.  Trzy\n    -   a. Znowu A");
        assert_eq!(html_to_text(&markdown_to_html(&markdown)).matches("a. ").count(), 2);
    }

    #[test]
    fn docx_numbers_honor_start_overrides_and_shared_definitions() {
        let levels = [level(0, "upperRoman", "%1.", "<w:start w:val='4'/>"),
            level(1, "decimal", "%2.", "<w:lvlRestart w:val='0'/>")].concat();
        let more = "<w:num w:numId='2'><w:abstractNumId w:val='0'/><w:lvlOverride w:ilvl='0'><w:startOverride w:val='9'/></w:lvlOverride></w:num>\
            <w:num w:numId='3'><w:abstractNumId w:val='0'/></w:num>";
        let body = [item(1, 0, "x"), item(1, 1, "x"), item(3, 0, "x"), item(1, 1, "x"), item(2, 0, "x"), item(2, 0, "x")].concat();
        assert_eq!(word(&body, &lists(&levels, more), "", &[]),
            "<ol type=\"I\" start=\"4\"><li>x<ol><li>x</li></ol></li><li>x<ol start=\"2\"><li>x</li></ol></li></ol><ol type=\"I\" start=\"9\"><li>x</li><li>x</li></ol>");
    }

    #[test]
    fn numbers_survive_every_conversion_of_a_list() {
        // The second list starts again, the inner one starts at 4 right after the text of its item.
        let html = "<ol><li>A</li><li>B<ol start='4'><li>C</li></ol></li></ol><ol><li>D</li></ol><ol type='I'><li>E</li></ol>\
            <ol><li>F</li><li value='7'>G</li></ol><ol reversed><li>H</li><li>I</li></ol><ol><li>1. J</li><li>2.5 K</li></ol>";
        assert_eq!(html_to_text(html).replace("\r\n\r\n", " ").replace("\r\n", " "),
            "1. A 2. B 4. C 1. D I. E 1. F 7. G H I 1. J 2. 2.5 K");
        let markdown = html_to_markdown(html).unwrap();
        let again = markdown_to_html(&markdown).replace('\n', "");
        assert!(again.starts_with("<ol><li><p>A</p></li><li><p>B</p><ol start=\"4\"><li>C</li></ol></li></ol><!-- --><ol><li>D</li></ol>"), "{again}");
        for text in ["-   I. E", "-   1\\. F", "-   7\\. G", "-   2\\. H", "-   1\\. I"] {
            assert!(markdown.contains(text), "{markdown}");
        }
        assert_eq!(html_to_text("<pre><ol><li>1. Wstęp</li></ol></pre>"), "1. Wstęp");
        for (html, warned) in [("<ol><li id='a' value='7'>G</li></ol>", true), ("<ol reversed><li>H</li></ol>", true),
            ("<ol start='7'><li>value= reversed=</li></ol>", false)] {
            assert_eq!(html_for_offline_conversion(html).1.is_some(), warned, "{html}");
        }
        assert!(html_to_markdown("<p>01. x</p>").is_ok_and(|text| !markdown_to_html(&text).contains("<ol")));
    }

    #[test]
    fn docx_keeps_or_reports_text_outside_plain_runs() {
        let run = |inner: &str| format!("<w:p><w:r>{inner}</w:r></w:p>");
        let boxed = |text: &str| format!("<w:txbxContent>{}</w:txbxContent>", item(1, 0, text));
        let body = [
            run("<w:t>art. 10</w:t><w:noBreakHyphen/><w:t>12</w:t><w:sym w:font='Wingdings' w:char='F0FC'/><w:sym w:font='Symbol' w:char='F061'/>"),
            "<w:p><w:moveFrom><w:r><w:t>Stary</w:t></w:r></w:moveFrom><w:moveTo><w:r><w:t>Nowy</w:t></w:r></w:moveTo>\
                <w:customXml><w:r><w:t> xml</w:t></w:r></w:customXml></w:p>".to_owned(),
            run(&format!("<w:t>Ramka</w:t><mc:AlternateContent><mc:Choice><w:drawing><wps:txbx>{}</wps:txbx></w:drawing></mc:Choice>\
                <mc:Fallback><w:pict>{}</w:pict></mc:Fallback></mc:AlternateContent>", boxed("W ramce"), boxed("Dubel"))),
            format!("<w:tbl><w:sdt><w:sdtContent><w:tr><w:sdt><w:sdtContent><w:tc>{}</w:tc></w:sdtContent></w:sdt></w:tr></w:sdtContent></w:sdt>\
                <w:tr><w:trPr><w:del/></w:trPr><w:tc>{}</w:tc></w:tr></w:tbl>", item(1, 0, "Komórka"), item(1, 0, "Usunięta")),
            item(1, 0, "Dalej"),
        ].concat();
        let numbers = lists(&level(0, "decimal", "%1.", ""), "");
        let html = word(&body, &numbers, "", &[]);
        assert_eq!(html, "<p>art. 10-12✓α</p><p>Nowy xml</p><p>Ramka</p><ol><li>W ramce</li></ol>\
            <table><tbody><tr><td><ol start=\"2\"><li>Komórka</li></ol></td></tr></tbody></table><ol start=\"3\"><li>Dalej</li></ol>");
        let art = "<w:t>Tytuł</w:t><w:pict><v:shape xmlns:v='urn:v'><v:textpath string='Zaproszenie'/><w:txbxContent>\
            <w:p><w:r><w:t>Obok</w:t></w:r></w:p></w:txbxContent></v:shape></w:pict>";
        assert_eq!(word(&run(art), "", "", &[]), "<p>Tytuł Zaproszenie </p><p>Obok</p>");
        let lost = run("<m:oMath><m:r><m:t>x2</m:t></m:r></m:oMath><w:t>dalej</w:t><w:object/><m:oMath/><w:sym w:font='Webdings' w:char='F001'/>");
        assert_eq!(word(&lost, "", "", &[]), "<p>Uwaga: Dokument zawiera elementy, których treści tu nie ma: wzory, osadzone obiekty, nietypowe symbole.</p>\
            <p> [wzór] dalej [obiekt]  [wzór] [symbol]</p>");
        let document = format!("<w:document {W}><w:body>{body}</w:body></w:document>");
        let text = docx_body_text(package(&[("word/document.xml", document.as_bytes())])).unwrap();
        assert!(text.contains("10-12") && text.contains("Nowy") && !text.contains("Stary") && !text.contains("Dubel"), "{text}");
    }

    #[test]
    fn docx_leaves_out_paragraphs_removed_by_tracked_changes() {
        let gone = |mark: &str, text: &str| format!("<w:p><w:pPr><w:numPr><w:numId w:val='1'/></w:numPr><w:rPr><w:{mark}/></w:rPr></w:pPr>{text}</w:p>");
        let body = [item(1, 0, "Raz"), gone("del", "<w:del><w:r><w:delText>x</w:delText></w:r></w:del>"),
            gone("moveFrom", "<w:moveFrom><w:r><w:t>y</w:t></w:r></w:moveFrom>"),
            gone("del", "<w:r><w:t>Dwa</w:t></w:r>"), item(1, 0, "Trzy")].concat();
        assert_eq!(word(&body, &lists(&level(0, "decimal", "%1.", ""), ""), "", &[]), "<ol><li>Raz</li><li>Dwa</li><li>Trzy</li></ol>");
    }

    #[test]
    fn docx_notes_follow_the_settings_and_can_refer_to_each_other() {
        let mark = |kind: &str, id: u8| format!("<w:r><w:{kind}Reference w:id='{id}'/></w:r>");
        let section = |settings: &str, notes: String| format!("<w:p><w:pPr><w:sectPr>{settings}</w:sectPr></w:pPr>{notes}</w:p>");
        let foot = |id: u8| mark("footnote", id);
        let body = [
            section("", foot(1) + &foot(2)),
            section("<w:footnotePr><w:numFmt w:val='upperRoman'/></w:footnotePr>", foot(3) + &mark("endnote", 1)),
            format!("<w:p>{}</w:p><w:sectPr/>", foot(4)),
        ].concat();
        let note = |tag: &str, id: u8, inner: &str| format!("<w:{tag} w:id='{id}'><w:p><w:r><w:t>N{id}</w:t></w:r>{inner}</w:p></w:{tag}>");
        // The endnote refers to a footnote, which refers to itself and back.
        let circle = [foot(5), mark("endnote", 1)].concat();
        let footnotes = format!("<w:footnotes {W}>{}{}</w:footnotes>", (1..5).map(|id| note("footnote", id, "")).collect::<String>(), note("footnote", 5, &circle));
        let endnotes = format!("<w:endnotes {W}>{}</w:endnotes>", note("endnote", 1, &foot(5)));
        let settings = |restart: &str| format!("<w:settings {W}><w:footnotePr><w:numRestart w:val='{restart}'/><w:numStart w:val='3'/></w:footnotePr></w:settings>");
        let read = |settings: &str| html_to_text(&word(&body, "", "", &[
            ("word/footnotes.xml", &footnotes), ("word/endnotes.xml", &endnotes), ("word/settings.xml", settings)]));
        let text = read(&settings("eachSect"));
        assert!(text.starts_with("[3][4]\r\n\r\n[III][i]\r\n\r\n[3]\r\n\r\nPrzypisy dolne"), "{text}");
        assert!(text.contains("[4] N5[4][i]") && text.ends_with("[i] N1[4]"), "{text}");
        let text = read(&settings("eachPage"));
        assert!(text.starts_with("Uwaga: W dokumencie numery przypisów") && text.contains("[3][4]\r\n\r\n[V][i]\r\n\r\n[6]"), "{text}");
    }

    #[test]
    fn canceling_stops_the_reading_of_packages() {
        let stop = AtomicBool::new(true);
        let document = format!("<w:document {W}><w:body>{}</w:body></w:document>", paragraph("", "x"));
        let kinds = [
            whole_docx(package(&[("word/document.xml", document.as_bytes())]), "K", &stop).err().unwrap().kind(),
            whole_epub(book(&[b"<p>x</p>"]), "K", &stop).err().unwrap().kind(),
        ];
        assert_eq!(kinds, [io::ErrorKind::Interrupted; 2]);
    }

    #[test]
    fn docx_numbering_from_styles_reaches_headings_and_labels_without_an_html_form() {
        let levels = [level(0, "decimal", "§ %1.", "<w:pStyle w:val='Heading1'/>"),
            level(1, "decimal", "%1.%2.", "<w:pStyle w:val='Ust'/>"), level(2, "bullet", "-", "")].concat();
        let styles = "<w:style w:styleId='Heading1'><w:pPr><w:numPr><w:numId w:val='1'/></w:numPr></w:pPr></w:style>\
            <w:style w:styleId='Ust'><w:pPr><w:numPr><w:numId w:val='1'/></w:numPr></w:pPr></w:style>\
            <w:style w:styleId='Nowy'><w:basedOn w:val='Ust'/></w:style>";
        let off = "<w:p><w:pPr><w:pStyle w:val='Ust'/><w:numPr><w:numId w:val='0'/></w:numPr></w:pPr><w:r><w:t>Bez</w:t></w:r></w:p>";
        let body = [&paragraph("Heading1", "Strony"), &paragraph("Ust", "Pierwszy"), &paragraph("Nowy", "Drugi"),
            &item(1, 2, "kropka"), off, &paragraph("Heading1", "Cena"), &paragraph("Ust", "Znowu")]
            .map(|text: &str| text.to_owned()).concat();
        assert_eq!(word(&body, &lists(&levels, ""), styles, &[]),
            "<h1>§ 1. Strony</h1><p>1.1. Pierwszy</p><p>1.2. Drugi</p><ul><li>kropka</li></ul><p>Bez</p><h1>§ 2. Cena</h1><p>2.1. Znowu</p>");
    }

    #[test]
    fn docx_notes_are_numbered_linked_and_kept_in_conversions() {
        let reference = |kind: &str, id: u8| format!("<w:r><w:{kind}Reference w:id='{id}'/></w:r>");
        let body = format!("<w:p><w:r><w:t>Tekst</w:t></w:r>{}<w:r><w:t> dalej</w:t></w:r>{}{}</w:p>",
            reference("footnote", 5), reference("endnote", 2), reference("footnote", 3));
        let notes = |tag: &str, list: &[(u8, &str)]| format!("<w:{tag}s {W}>{}</w:{tag}s>", list.iter().map(|(id, text)|
            format!("<w:{tag} w:id='{id}'><w:p><w:r><w:{tag}Ref/></w:r>{text}</w:p></w:{tag}>")).collect::<String>());
        let html = word(&body, "", "", &[
            ("word/footnotes.xml", &notes("footnote", &[(0, "<w:r><w:t>separator</w:t></w:r>"), (3, "<w:r><w:t>Drugi.</w:t></w:r>"),
                (5, "<w:hyperlink r:id='r1'><w:r><w:t>Pierwszy.</w:t></w:r></w:hyperlink>")])),
            ("word/endnotes.xml", &notes("endnote", &[(2, "<w:r><w:t>Koniec.</w:t></w:r>")])),
            ("word/_rels/footnotes.xml.rels", "<Relationships><Relationship Id='r1' TargetMode='External' Type='x/hyperlink' Target='https://example.test/a'/></Relationships>"),
        ]);
        assert!(html.contains("id=\"odsylacz-1\"") && html.contains("href=\"#przypis-1\"") && html.contains("href=\"https://example.test/a\""), "{html}");
        assert_eq!(html_to_text(&html), "Tekst[1] dalej[i][2]\r\n\r\nPrzypisy dolne\r\n\r\n[1] Pierwszy.\r\n\r\n[2] Drugi.\r\n\r\nPrzypisy końcowe\r\n\r\n[i] Koniec.");
        assert!(html_to_markdown(&html).unwrap().contains("Drugi."));
    }

    #[test]
    fn long_epub_says_first_where_it_is_cut_and_converts_whole() {
        let long = format!("<p>{}</p>", "słowo ".repeat(200));
        let parts = [long.as_bytes(), long.as_bytes(), b"<p>Koniec</p>"];
        let cut = epub_markup(book(&parts), long.len() + 10, &GO).unwrap();
        assert_eq!(cut.cut.as_deref(), Some("Pokazano części książki od 1 do 1 z 3."));
        assert_eq!(cut.html.matches("<article>").count(), 1);
        let first = epub_markup(book(&parts), 600, &GO).unwrap();
        assert_eq!(first.cut.as_deref(), Some("Pokazano początek pierwszej z 3 części książki."));
        assert!(first.html.contains("słowo słowo"));
        assert!(epub_markup(book(&parts), PREVIEW_LIMIT, &GO).unwrap().cut.is_none());

        let page = build_document("K", cut.html, None, None, cut.cut).unwrap().html;
        // Escaping makes the cleaned chapters longer than their source.
        let grown = format!("<p>{}</p>", "&".repeat(10)).repeat(PREVIEW_LIMIT / 65);
        let grown = [grown.as_bytes(), grown.as_bytes(), grown.as_bytes()];
        let view = from_epub(book(&grown), "K", &GO).unwrap();
        assert!(std::fs::read_to_string(&view.page.unwrap().file.path).unwrap()
            .contains("skrócony. Pokazano części książki od 1 do 2 z 3. Ostatnia część może być niepełna. Całość"));
        // A chapter missing before the cut is counted too.
        let list = "<itemref idref='z'/><itemref idref='a'/><itemref idref='a'/><itemref idref='a'/>";
        let opf = format!("<package><manifest><item id='a' href='a'/></manifest><spine>{list}</spine></package>");
        let damaged = package(&[("META-INF/container.xml", b"<container><rootfile full-path='k.opf'/></container>"),
            ("k.opf", opf.as_bytes()), ("a", grown[0])]);
        let view = from_epub(damaged, "K", &GO).unwrap();
        assert!(std::fs::read_to_string(&view.page.unwrap().file.path).unwrap().contains("od 1 do 3 z 4."));
        assert!(page.contains("<main><p>Uwaga: dokument jest za długi na podgląd i został skrócony. Pokazano części książki od 1 do 1 z 3."));
        assert!(page.contains("<p>Koniec podglądu."));
        assert!(whole_epub(book(&parts), "K", &GO).unwrap().0.contains("Koniec"));
    }

    #[test]
    fn epub_without_text_gives_the_real_reason() {
        let error = |file| from_epub(file, "K", &GO).err().unwrap().to_string();
        assert!(error(book(&[])).contains("nie wymienia"));
        assert!(error(book(&[b" "])).contains("nie zawierają tekstu"));
        let opf = b"<package><manifest><item id='a' href='a'/><item id='b' href='b'/></manifest><spine><itemref idref='a'/><itemref idref='b'/></spine></package>";
        let container = b"<container><rootfile full-path='k.opf'/></container>";
        let parts: [(&str, &[u8]); 3] = [("META-INF/container.xml", container), ("k.opf", opf), ("b", b"<p>Jest</p>")];
        assert!(error(package(&parts[..2])).contains("brakuje wszystkich"));
        let (html, warning) = whole_epub(package(&parts), "K", &GO).unwrap();
        assert!(html.contains("Jest"));
        assert_eq!(warning.as_deref(), Some("W pliku EPUB brakuje 1 z 2 części wymienionych w spisie."));
        // An entry of the spine unknown to the manifest is missing as well.
        let opf = b"<package><manifest><item id='b' href='b'/></manifest><spine><itemref idref='z'/><itemref idref='b'/></spine></package>";
        let (_, warning) = whole_epub(package(&[parts[0], ("k.opf", opf), parts[2]]), "K", &GO).unwrap();
        assert!(warning.unwrap().contains("brakuje 1 z 2"));
    }

    #[test]
    fn long_page_uses_a_temporary_file_and_an_overlong_one_is_cut_at_a_paragraph() {
        let paragraph = "<p>Zażółć gęślą jaźń</p>";
        let whole = from_rendered_html("K", paragraph.repeat(50_000)).unwrap();
        let path = whole.page.as_ref().unwrap().file.path.clone();
        assert!(whole.html.is_empty() && whole.file_url().is_some());
        assert!(!std::fs::read_to_string(&path).unwrap().contains("Uwaga"));
        drop(whole);
        assert!(!path.exists());

        let cut = from_rendered_html("K", paragraph.repeat(200_000)).unwrap();
        let html = std::fs::read_to_string(&cut.page.as_ref().unwrap().file.path).unwrap();
        assert!(html.contains("skrócony. Pokazano około 63 procent treści."));
        assert!(html.contains("jaźń</p><p>Koniec podglądu.") && html.len() < PREVIEW_LIMIT + 4096);
        let pages: String = (1..=900).map(|n| format!("<section><h2>Strona {n}</h2>{}</section>", paragraph.repeat(200))).collect();
        let cut = from_pdf_text("K", pages, 900).unwrap();
        let html = std::fs::read_to_string(&cut.page.as_ref().unwrap().file.path).unwrap();
        assert!(html.contains("Pokazano strony od 1 do 632 z 900. Ostatnia część może być niepełna. "), "{:?}", html.split("skrócony").nth(1).map(|s| &s[..60]));
        assert_eq!(shorter_end("krótki", 7), None);
        assert_eq!(shorter_end("ab <a href='x'>c", 6), Some(3));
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
        let document = from_docx(zip.finish().unwrap(), "Próba Word", &GO).unwrap();
        assert!(document.source.is_none());
        let markup = document.html;
        assert!(markup.contains("<h2>"));
        assert!(markup.contains("Nagłówek &amp; tytuł"));
        assert!(markup.contains("id=\"_Toc1\""));
        assert!(markup.contains("href=\"#_Toc1\""));
        assert!(markup.contains("href=\"https://example.test/strona\""));
        assert!(markup.contains("<ol><li>Punkt</li></ol>"));
        assert!(markup.contains("<th scope=\"col\"><p>Kolumna</p></th>"));
        assert!(from_docx(Cursor::new(b"nie jest DOCX"), "Błąd", &GO).is_err());
    }
}

#[test]
fn mathematical_preview_is_passive() {
    let source = r"Pierwiastek $\sqrt{x}$ i ułamek $\frac12$. Cena $10-$20. Kod $ \hbox{test} $.";
    let html = from_text(Format::Markdown, "Wzory", decode(source.as_bytes(), false, false), false).unwrap().html;
    assert!(html.contains("<msqrt>") && html.contains("<mfrac>"), "{html}");
    assert!(html.contains("application/x-tex") && html.contains("$10-$20"));
    assert!(!html.contains("<script"));
    let plain = convert_text(Format::Markdown, ConversionTarget::PlainText, "Wzory", source.into()).unwrap();
    assert!(plain.contains(r"$\sqrt{x}$") && plain.contains(r"$\frac12$"), "{plain}");
}
