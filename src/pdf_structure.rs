use std::collections::{BTreeMap, HashMap, HashSet};
use std::fmt::Write as _;

use pdf_extract::{Dictionary, Document, Encoding, Object, ObjectId, decode_text_string};

use super::document_preview::escape;
use super::pdf_outline::{self, Bookmark, Destinations, LinkTarget};

const MAX_DEPTH: usize = 64;
const MAX_NODES: usize = 100_000;
const MAX_HTML: usize = 4 * 1024 * 1024;

#[derive(Clone, Copy, Default)]
enum Mark {
    #[default]
    Outside,
    Artifact,
    Content(i64),
}

#[derive(Default)]
struct Fragment {
    text: String,
    actual_text: Option<String>,
}

type PageFragments = HashMap<i64, Fragment>;

#[derive(Default)]
pub(super) struct ReadingOrder {
    pub(super) bookmarks: Vec<Bookmark>,
    pub(super) tagged: Option<TaggedHtml>,
}

pub(super) struct TaggedHtml {
    pub(super) markup: String,
    pub(super) anchors: HashSet<u32>,
    pub(super) has_page_links: bool,
}

pub(super) fn analyze(doc: &Document, page_count: usize, tagged: bool) -> ReadingOrder {
    let pages = doc.get_pages();
    if pages.len() != page_count {
        return ReadingOrder::default();
    }
    let numbers: HashMap<_, _> = pages.into_iter().map(|(number, id)| (id, number)).collect();
    let destinations = Destinations::new(doc, &numbers);
    let bookmarks = destinations.bookmarks();
    let targets = pdf_outline::target_pages(&bookmarks);
    let tagged = tagged.then(|| tagged_html(doc, &numbers, &destinations, targets)).flatten();
    ReadingOrder { bookmarks, tagged }
}

fn tagged_html(
    doc: &Document, pages: &HashMap<ObjectId, u32>, destinations: &Destinations<'_>, targets: HashSet<u32>,
) -> Option<TaggedHtml> {
    let root = dict(doc, doc.catalog().ok()?, b"StructTreeRoot")?;
    let children = root.get(b"K").ok()?;
    let fragments = pages.keys().copied()
        .map(|page| Some((page, page_fragments(doc, page)?)))
        .collect::<Option<_>>()?;
    let mut renderer = Renderer {
        doc,
        roles: dict(doc, root, b"RoleMap"),
        fragments,
        pages,
        destinations,
        targets,
        anchors: Vec::new(),
        anchored: HashSet::new(),
        links: Vec::new(),
        link_active: false,
        visited: HashSet::new(),
        nodes: 0,
        output: String::new(),
        text_seen: false,
        decimal_item: None,
    };
    renderer.render(children, None, 0)?;
    if !renderer.text_seen
        || renderer.fragments.values().any(|page| {
            page.values().any(|part| {
                !part
                    .actual_text
                    .as_ref()
                    .unwrap_or(&part.text)
                    .trim()
                    .is_empty()
            })
        })
    {
        return None;
    }
    let mut markup = renderer.marked_output();
    if let Some(language) = doc
        .catalog()
        .ok()?
        .get_deref(b"Lang", doc)
        .ok()
        .and_then(|value| decode_text_string(value).ok())
        && !language.is_empty()
        && language
            .bytes()
            .all(|byte| byte.is_ascii_alphanumeric() || byte == b'-')
    {
        markup = format!("<article lang=\"{language}\">{markup}</article>");
    }
    Some(TaggedHtml { markup, anchors: renderer.anchored, has_page_links: !renderer.links.is_empty() })
}

#[cfg(test)]
fn html(bytes: &[u8], page_count: usize) -> Option<String> {
    let document = Document::load_mem(bytes).ok()?;
    analyze(&document, page_count, true).tagged.map(|result| result.markup)
}

fn dict<'a>(doc: &'a Document, parent: &'a Dictionary, name: &[u8]) -> Option<&'a Dictionary> {
    parent.get_deref(name, doc).ok()?.as_dict().ok()
}

fn page_resources(doc: &Document, page: ObjectId) -> Option<&Dictionary> {
    let mut page = page;
    for _ in 0..MAX_DEPTH {
        let entry = doc.get_dictionary(page).ok()?;
        if let Some(resources) = dict(doc, entry, b"Resources") {
            return Some(resources);
        }
        page = entry.get(b"Parent").ok()?.as_reference().ok()?;
    }
    None
}

fn page_fragments(doc: &Document, page: ObjectId) -> Option<PageFragments> {
    let fonts: BTreeMap<_, _> = doc
        .get_page_fonts(page)
        .ok()?
        .into_iter()
        .filter_map(|(name, font)| Some((name, font.get_font_encoding(doc).ok()?)))
        .collect();
    let resources = page_resources(doc, page);
    let properties = resources.and_then(|resources| dict(doc, resources, b"Properties"));
    let xobjects = resources.and_then(|resources| dict(doc, resources, b"XObject"));
    let mut encoding = None;
    let mut saved_fonts = Vec::new();
    let mut marks = vec![Mark::Outside];
    let mut fragments = PageFragments::new();
    let mut new_line = false;
    for operation in doc.get_and_decode_page_content(page).ok()?.operations {
        let operands = &operation.operands;
        match operation.operator.as_str() {
            "q" => saved_fonts.push(encoding),
            "Q" => encoding = saved_fonts.pop()?,
            "Tf" => encoding = fonts.get(operands.first()?.as_name().ok()?),
            "BMC" | "BDC" => {
                let parent = *marks.last()?;
                let tag = operands.first()?.as_name().ok()?;
                let mark = if tag == b"Artifact" || matches!(parent, Mark::Artifact) {
                    Mark::Artifact
                } else if let Some(properties) = operands.get(1).and_then(|object| {
                    object
                        .as_dict()
                        .ok()
                        .or_else(|| dict(doc, properties?, object.as_name().ok()?))
                }) && let Ok(id) = properties.get(b"MCID").and_then(Object::as_i64)
                {
                    let fragment = Fragment {
                        actual_text: properties
                            .get_deref(b"ActualText", doc)
                            .ok()
                            .and_then(|value| decode_text_string(value).ok()),
                        ..Fragment::default()
                    };
                    if fragments.insert(id, fragment).is_some() {
                        return None;
                    }
                    new_line = false;
                    Mark::Content(id)
                } else {
                    parent
                };
                marks.push(mark);
            }
            "EMC" => {
                marks.pop()?;
                marks.last()?;
            }
            "ET" | "T*" => new_line = true,
            "Td" | "TD" if operands.get(1)?.as_float().ok()? != 0.0 => new_line = true,
            "Tj" | "TJ" | "'" | "\"" => {
                let value = operands.last()?;
                match *marks.last()? {
                    Mark::Artifact => {}
                    Mark::Content(id) => {
                        let text = &mut fragments.get_mut(&id)?.text;
                        if new_line || matches!(operation.operator.as_str(), "'" | "\"") {
                            space(text);
                        }
                        append_value(text, value, encoding?)?;
                    }
                    Mark::Outside if value.as_str().is_ok_and(|bytes| bytes.is_empty()) => {}
                    Mark::Outside => return None,
                }
                new_line = false;
            }
            "Do" if !matches!(marks.last()?, Mark::Artifact) => {
                let stream = xobjects?
                    .get_deref(operands.first()?.as_name().ok()?, doc)
                    .ok()?
                    .as_stream()
                    .ok()?;
                if stream.dict.get(b"Subtype").and_then(Object::as_name).ok()? != b"Image" {
                    return None;
                }
            }
            _ => {}
        }
    }
    (marks.len() == 1).then_some(fragments)
}

fn space(text: &mut String) {
    if !text.is_empty() && !text.ends_with(char::is_whitespace) {
        text.push(' ');
    }
}

fn append_value(text: &mut String, value: &Object, encoding: &Encoding) -> Option<()> {
    let append = |text: &mut String, bytes: &[u8]| {
        let decoded = Document::decode_text(encoding, bytes).ok()?;
        if decoded.is_empty() && !bytes.is_empty() {
            return None;
        }
        text.push_str(&decoded);
        Some(())
    };
    if let Ok(parts) = value.as_array() {
        for part in parts {
            if let Ok(bytes) = part.as_str() {
                append(text, bytes)?;
            } else if part.as_float().ok()? < -150.0 {
                space(text);
            }
        }
    } else {
        append(text, value.as_str().ok()?)?;
    }
    Some(())
}

struct Renderer<'a> {
    doc: &'a Document,
    roles: Option<&'a Dictionary>,
    fragments: HashMap<ObjectId, PageFragments>,
    pages: &'a HashMap<ObjectId, u32>,
    destinations: &'a Destinations<'a>,
    targets: HashSet<u32>,
    anchors: Vec<(usize, u32)>,
    anchored: HashSet<u32>,
    links: Vec<PageLink>,
    link_active: bool,
    visited: HashSet<ObjectId>,
    nodes: usize,
    output: String,
    text_seen: bool,
    decimal_item: Option<usize>,
}

struct PageLink {
    start: usize,
    end: usize,
    page: u32,
}

#[derive(PartialEq, Eq, PartialOrd, Ord)]
enum InsertTag {
    CloseLink,
    PageAnchor(u32),
    OpenLink(u32),
}

impl<'a> Renderer<'a> {
    fn render(&mut self, node: &'a Object, page: Option<ObjectId>, depth: usize) -> Option<()> {
        self.nodes += 1;
        if depth > MAX_DEPTH || self.nodes > MAX_NODES || self.output.len() > MAX_HTML {
            return None;
        }
        match node {
            Object::Reference(id) => {
                if !self.visited.insert(*id) {
                    return None;
                }
                self.render(self.doc.get_object(*id).ok()?, page, depth + 1)?;
            }
            Object::Array(children) => {
                for child in children {
                    self.render(child, page, depth + 1)?;
                }
            }
            Object::Integer(id) => self.fragment(page?, *id)?,
            Object::Dictionary(element) => {
                let page = element
                    .get(b"Pg")
                    .and_then(Object::as_reference)
                    .ok()
                    .or(page);
                match element
                    .get(b"Type")
                    .and_then(Object::as_name)
                    .unwrap_or_default()
                {
                    b"MCR" if !element.has(b"Stm") => {
                        self.fragment(page?, element.get(b"MCID").ok()?.as_i64().ok()?)?
                    }
                    b"MCR" => return None,
                    b"OBJR" => {}
                    _ => self.element(element, page, depth)?,
                }
            }
            Object::Null => {}
            _ => return None,
        }
        Some(())
    }

    fn fragment(&mut self, page: ObjectId, id: i64) -> Option<()> {
        let part = self.fragments.get_mut(&page)?.remove(&id)?;
        let text = part.actual_text.as_ref().unwrap_or(&part.text);
        self.push_text(text, self.pages.get(&page).copied());
        Some(())
    }

    fn push_text(&mut self, text: &str, page: Option<u32>) {
        if !text.trim().is_empty() {
            self.text_seen = true;
            if let Some(page) = page && self.anchored.insert(page) {
                self.anchors.push((self.output.len(), page));
            }
        }
        self.output.push_str(&escape(text));
    }

    fn truncate_text(&mut self, length: usize) {
        self.output.truncate(length);
        while self.links.last().is_some_and(|link| link.end > length) {
            self.links.pop();
        }
        while let Some(&(offset, page)) = self.anchors.last() {
            if offset < length { break; }
            self.anchors.pop();
            self.anchored.remove(&page);
        }
    }

    fn marked_output(&mut self) -> String {
        self.links.retain(|link| self.anchored.contains(&link.page));
        self.targets.extend(self.links.iter().map(|link| link.page));
        self.anchored.retain(|page| self.targets.contains(page));
        let mut insertions = self.anchors.iter().filter(|(_, page)| self.anchored.contains(page))
            .map(|&(offset, page)| (offset, InsertTag::PageAnchor(page)))
            .chain(self.links.iter().flat_map(|link| [
                (link.start, InsertTag::OpenLink(link.page)),
                (link.end, InsertTag::CloseLink),
            ]))
            .collect::<Vec<_>>();
        let output = std::mem::take(&mut self.output);
        if insertions.is_empty() {
            return output;
        }
        insertions.sort_unstable();
        let mut markup = String::with_capacity(output.len());
        let mut previous = 0;
        for (offset, tag) in insertions {
            markup.push_str(&output[previous..offset]);
            match tag {
                InsertTag::CloseLink => markup.push_str("</a>"),
                InsertTag::PageAnchor(page) => {
                    let _ = write!(markup, "<span id=\"{}\" tabindex=\"-1\"></span>", pdf_outline::page_anchor(page));
                }
                InsertTag::OpenLink(page) => {
                    let _ = write!(markup, "<a href=\"#{}\">", pdf_outline::page_anchor(page));
                }
            }
            previous = offset;
        }
        markup.push_str(&output[previous..]);
        markup
    }

    fn element(
        &mut self,
        entry: &'a Dictionary,
        page: Option<ObjectId>,
        depth: usize,
    ) -> Option<()> {
        let role = entry.get(b"S").and_then(Object::as_name).ok()?;
        let role = self.mapped_role(role);
        let children = entry.get(b"K").ok();
        let mut attributes = String::new();
        let previous_item = self.decimal_item;
        let previous_link = self.link_active;
        let mut linked_page = None;
        let tag = match role {
            b"H1" => "h1",
            b"H" | b"H2" => "h2",
            b"H3" => "h3",
            b"H4" => "h4",
            b"H5" => "h5",
            b"H6" => "h6",
            b"P" => "p",
            b"Quote" | b"BlockQuote" => "blockquote",
            b"Code" => "code",
            b"Strong" => "strong",
            b"Em" => "em",
            b"LI" => "li",
            b"L" => {
                self.decimal_item = None;
                match attribute(self.doc, entry, b"ListNumbering")
                    .and_then(|value| value.as_name().ok())
                {
                    Some(b"Decimal") => {
                        self.decimal_item = Some(1);
                        "ol"
                    }
                    Some(b"UpperRoman") => {
                        attributes.push_str(" type=\"I\"");
                        "ol"
                    }
                    Some(b"LowerRoman") => {
                        attributes.push_str(" type=\"i\"");
                        "ol"
                    }
                    Some(b"UpperAlpha") => {
                        attributes.push_str(" type=\"A\"");
                        "ol"
                    }
                    Some(b"LowerAlpha") => {
                        attributes.push_str(" type=\"a\"");
                        "ol"
                    }
                    _ => "ul",
                }
            }
            b"Table" => "table",
            b"THead" => "thead",
            b"TBody" => "tbody",
            b"TFoot" => "tfoot",
            b"TR" => "tr",
            b"TH" | b"TD" => {
                for (pdf, html) in [(b"RowSpan".as_slice(), "rowspan"), (b"ColSpan", "colspan")] {
                    if let Some(span @ 2..=1000) =
                        attribute(self.doc, entry, pdf).and_then(|value| value.as_i64().ok())
                    {
                        let _ = write!(attributes, " {html}=\"{span}\"");
                    }
                }
                if role == b"TH" {
                    match attribute(self.doc, entry, b"Scope")
                        .and_then(|value| value.as_name().ok())
                    {
                        Some(b"Row") => attributes.push_str(" scope=\"row\""),
                        Some(b"Column") => attributes.push_str(" scope=\"col\""),
                        _ => {}
                    }
                    "th"
                } else {
                    "td"
                }
            }
            b"Link" if !previous_link => {
                let target = children.and_then(|node| link_target(self.doc, self.destinations, node, 0));
                self.link_active = target.is_some();
                match target {
                    Some(LinkTarget::Uri(uri)) => {
                        let _ = write!(attributes, " href=\"{}\"", escape(uri.as_str()));
                        "a"
                    }
                    Some(LinkTarget::Page(page)) => {
                        linked_page = Some(page);
                        ""
                    }
                    None => "",
                }
            }
            b"Figure" => "figure",
            _ => "",
        };
        if !tag.is_empty() {
            let _ = write!(self.output, "<{tag}{attributes}>");
        }
        let start = self.output.len();
        if let Some(children) = children {
            self.render(children, page, depth + 1)?;
        }
        if let Some(actual) = entry
            .get_deref(b"ActualText", self.doc)
            .ok()
            .and_then(|value| decode_text_string(value).ok())
        {
            let page = page.and_then(|id| self.pages.get(&id).copied())
                .or_else(|| self.anchors.iter().find_map(|&(offset, page)| (offset >= start).then_some(page)));
            self.truncate_text(start);
            self.push_text(&actual, page);
        }
        if role == b"Lbl" {
            let label = self.output[start..].trim();
            if matches!(label, "•" | "○" | "▪" | "–")
                || label
                    .strip_suffix('.')
                    .and_then(|number| number.parse::<usize>().ok())
                    .is_some_and(|number| self.decimal_item == Some(number))
            {
                self.truncate_text(start);
            }
        }
        if role == b"Figure"
            && self.output[start..].trim().is_empty()
            && let Some(alt) = entry
                .get_deref(b"Alt", self.doc)
                .ok()
                .and_then(|value| decode_text_string(value).ok())
            && !alt.trim().is_empty()
        {
            self.output.push_str("<figcaption>");
            self.push_text(&alt, page.and_then(|id| self.pages.get(&id).copied()));
            self.output.push_str("</figcaption>");
        }
        if !tag.is_empty() {
            let _ = write!(self.output, "</{tag}>");
        }
        if let Some(page) = linked_page
            && !self.output[start..].trim().is_empty()
        {
            self.links.push(PageLink { start, end: self.output.len(), page });
        }
        self.link_active = previous_link;
        if role == b"L" {
            self.decimal_item = previous_item;
        } else if role == b"LI" {
            self.decimal_item = previous_item.map(|index| index + 1);
        }
        Some(())
    }

    fn mapped_role(&self, role: &'a [u8]) -> &'a [u8] {
        let mut role = role;
        for _ in 0..8 {
            let Some(mapped) = self
                .roles
                .and_then(|map| map.get(role).ok())
                .and_then(|entry| entry.as_name().ok())
            else {
                break;
            };
            role = mapped;
        }
        role
    }
}

fn attribute<'a>(doc: &'a Document, element: &'a Dictionary, name: &[u8]) -> Option<&'a Object> {
    let attributes = element.get_deref(b"A", doc).ok()?;
    if let Ok(list) = attributes.as_array() {
        list.iter().find_map(|value| {
            doc.dereference(value)
                .ok()?
                .1
                .as_dict()
                .ok()?
                .get_deref(name, doc)
                .ok()
        })
    } else {
        attributes.as_dict().ok()?.get_deref(name, doc).ok()
    }
}

fn link_target(doc: &Document, destinations: &Destinations<'_>, node: &Object, depth: usize) -> Option<LinkTarget> {
    if depth > 8 {
        return None;
    }
    let node = doc.dereference(node).ok()?.1;
    if let Ok(children) = node.as_array() {
        return children
            .iter()
            .find_map(|child| link_target(doc, destinations, child, depth + 1));
    }
    let item = node.as_dict().ok()?;
    if item.get(b"Type").and_then(Object::as_name).ok()? != b"OBJR" {
        return None;
    }
    let annotation = dict(doc, item, b"Obj")?;
    destinations.link(annotation)
}

#[cfg(test)]
mod tests {
    use super::*;
    use pdf_extract::{Stream, dictionary};

    fn sample(unmapped: bool, uri: &str) -> Vec<u8> {
        let mut doc = Document::with_version("1.7");
        let page_tree = doc.new_object_id();
        let font = doc.add_object(dictionary! { "Type" => "Font", "Subtype" => "Type1",
        "BaseFont" => "Helvetica", "Encoding" => "WinAnsiEncoding" });
        let mut operations = b"BT /F1 12 Tf /P <</MCID 0>> BDC (Second & <text>) Tj EMC \
            /CustomHeading <</MCID 1>> BDC (First heading) Tj EMC \
            /Artifact BMC (Running footer) Tj EMC /Link <</MCID 2>> BDC (Guide) Tj EMC \
            /Lbl <</MCID 3>> BDC (1.) Tj EMC /LBody <</MCID 4>> BDC (List item) Tj EMC \
            /TH <</MCID 5>> BDC (Column heading) Tj EMC /TD <</MCID 6>> BDC (Cell text) Tj EMC "
            .to_vec();
        if unmapped {
            operations.extend_from_slice(b"(This text has no content ID) Tj ");
        }
        operations.extend_from_slice(b"ET");
        let stream = doc.add_object(Stream::new(Dictionary::new(), operations));
        let page = doc.add_object(dictionary! { "Type" => "Page", "Parent" => page_tree,
        "MediaBox" => vec![0.into(), 0.into(), 612.into(), 792.into()], "Contents" => stream,
        "Resources" => dictionary! { "Font" => dictionary! { "F1" => font } } });
        doc.objects.insert(
            page_tree,
            dictionary! { "Type" => "Pages",
            "Kids" => vec![Object::Reference(page)], "Count" => 1 }
            .into(),
        );
        let annot = doc.add_object(dictionary! { "Type" => "Annot", "Subtype" => "Link",
        "A" => dictionary! { "S" => "URI", "URI" => Object::string_literal(uri) } });
        let item = |role: &str, id| dictionary! { "S" => role, "K" => id };
        let heading = doc.add_object(item("CustomHeading", 1));
        let structure = doc.add_object(dictionary! { "Type" => "StructTreeRoot",
            "RoleMap" => dictionary! { "CustomHeading" => "H1" },
            "K" => dictionary! { "S" => "Document", "Pg" => page,
                "K" => vec![
                    Object::Reference(heading),
                    item("P", 0).into(),
                    dictionary! { "S" => "Link", "K" => vec![Object::Integer(2),
                        dictionary! { "Type" => "OBJR", "Obj" => annot }.into()] }.into(),
                    dictionary! { "S" => "L", "A" => dictionary! { "ListNumbering" => "Decimal" },
                        "K" => dictionary! { "S" => "LI", "K" => vec![Object::from(item("Lbl", 3)), item("LBody", 4).into()] } }.into(),
                    dictionary! { "S" => "Table", "K" => vec![
                        Object::from(dictionary! { "S" => "TR", "K" => item("TH", 5) }),
                        dictionary! { "S" => "TR", "K" => item("TD", 6) }.into()] }.into()
                ]
            }
        });
        let catalog = doc.add_object(dictionary! { "Type" => "Catalog", "Pages" => page_tree,
        "Lang" => Object::string_literal("en-GB"), "StructTreeRoot" => structure });
        doc.trailer.set("Root", catalog);
        let mut bytes = Vec::new();
        doc.save_to(&mut bytes).unwrap();
        bytes
    }

    #[test]
    fn preserves_logical_structure_with_reading_order_independent_of_page_stream() {
        let html = html(&sample(false, "https://example.test/guide?a=1&b=2"), 1).unwrap();
        assert!(
            html.starts_with(
                "<article lang=\"en-GB\"><h1>First heading</h1><p>Second &amp; &lt;text&gt;</p>"
            ),
            "{html}"
        );
        assert!(html.contains("<a href=\"https://example.test/guide?a=1&amp;b=2\">Guide</a>"));
        assert!(html.contains("<ol><li>List item</li></ol>"));
        assert!(html.contains(
            "<table><tr><th>Column heading</th></tr><tr><td>Cell text</td></tr></table>"
        ));
        assert!(!html.contains("Running footer"));
    }

    #[test]
    fn falls_back_if_significant_content_is_untagged_and_keeps_unsafe_link_labels_as_text() {
        assert!(html(&sample(true, "https://example.test"), 1).is_none());
        let html = html(&sample(false, "file:///C:/Windows/win.ini"), 1).unwrap();
        assert!(html.contains("Guide"));
        assert!(!html.contains("href="));
    }

    #[test]
    fn link_annotations_resolve_only_destinations_in_this_document() {
        let mut doc = Document::load_mem(&sample(false, "https://example.test/guide")).unwrap();
        let page = doc.get_pages()[&1];
        let annotation = doc.objects.iter().find_map(|(&id, object)| {
            let dict = object.as_dict().ok()?;
            (dict.get(b"Subtype").and_then(Object::as_name).ok()? == b"Link").then_some(id)
        }).unwrap();
        let target = |page| Object::Array(vec![Object::Reference(page), Object::Name(b"Fit".to_vec())]);
        let mut render = |action: Option<Dictionary>, destination: Object| {
            let dict = doc.objects.get_mut(&annotation).unwrap().as_dict_mut().unwrap();
            dict.remove(b"A");
            if let Some(action) = action {
                dict.set("A", action);
            }
            dict.set("Dest", destination);
            analyze(&doc, 1, true).tagged.unwrap()
        };
        let linked = render(None, target(page));
        assert!(linked.has_page_links);
        assert_eq!(linked.anchors, HashSet::from([1]));
        assert!(linked.markup.contains("<span id=\"pdf-strona-1\" tabindex=\"-1\"></span>First heading"));
        assert!(linked.markup.contains("<a href=\"#pdf-strona-1\">Guide</a>"));

        for result in [
            render(None, target((999, 0))),
            render(Some(dictionary! { "S" => "GoToR", "D" => target(page) }), target(page)),
        ] {
            assert!(!result.has_page_links);
            assert!(result.anchors.is_empty());
            assert!(result.markup.contains("Guide") && !result.markup.contains("href="));
        }
    }
}
