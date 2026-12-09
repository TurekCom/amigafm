use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;

use pdf_extract::{Dictionary, Document, Object, ObjectId, decode_text_string};
use serde::{Deserialize, Serialize};

use super::document_preview::escape;

const MAX_DEPTH: usize = 24;
const MAX_ITEMS: usize = 2048;
const MAX_DESTINATIONS: usize = 8192;
const MAX_TITLE: usize = 256;

#[derive(Deserialize, Serialize)]
pub(super) struct Bookmark {
    title: String,
    page: Option<u32>,
    children: Vec<Self>,
}

#[derive(Clone, Deserialize, Serialize)]
pub(super) enum LinkTarget {
    Uri(String),
    Page(u32),
}

impl LinkTarget {
    pub(super) fn href(&self) -> String {
        match self {
            Self::Uri(uri) => uri.clone(),
            Self::Page(page) => format!("#{}", page_anchor(*page)),
        }
    }

    pub(super) fn label(&self) -> String {
        match self {
            Self::Uri(uri) => uri.clone(),
            Self::Page(page) => format!("Przejdź do strony {page}"),
        }
    }
}

pub(super) fn page_anchor(page: u32) -> String {
    format!("pdf-strona-{page}")
}

pub(super) fn target_pages(bookmarks: &[Bookmark]) -> HashSet<u32> {
    fn collect(bookmarks: &[Bookmark], pages: &mut HashSet<u32>) {
        for bookmark in bookmarks {
            pages.extend(bookmark.page);
            collect(&bookmark.children, pages);
        }
    }
    let mut pages = HashSet::new();
    collect(bookmarks, &mut pages);
    pages
}

pub(super) fn html(bookmarks: &[Bookmark], has_anchor: impl Fn(u32) -> bool) -> String {
    fn list(bookmarks: &[Bookmark], has_anchor: &impl Fn(u32) -> bool) -> String {
        let mut items = String::new();
        for bookmark in bookmarks {
            let children = list(&bookmark.children, has_anchor);
            let page = bookmark.page.filter(|&page| has_anchor(page));
            if let Some(page) = page {
                let anchor = page_anchor(page);
                let _ = write!(items, "<li><a href=\"#{anchor}\">{}</a>{children}</li>", escape(&bookmark.title));
            } else if !children.is_empty() {
                let _ = write!(items, "<li>{}{children}</li>", escape(&bookmark.title));
            }
        }
        if items.is_empty() { items } else { format!("<ul>{items}</ul>") }
    }
    let items = list(bookmarks, &has_anchor);
    if items.is_empty() {
        return items;
    }
    format!("<nav aria-label=\"Spis treści PDF\"><h2>Spis treści</h2>{items}</nav>\n")
}

pub(super) struct Destinations<'a> {
    doc: &'a Document,
    pages: &'a HashMap<ObjectId, u32>,
    names: HashMap<Vec<u8>, u32>,
}

impl<'a> Destinations<'a> {
    pub(super) fn new(doc: &'a Document, pages: &'a HashMap<ObjectId, u32>) -> Self {
        let names = doc.catalog().ok().map_or_else(HashMap::new, |catalog| {
            named_destinations(doc, catalog, pages)
        });
        Self { doc, pages, names }
    }

    pub(super) fn page(&self, item: &Dictionary) -> Option<u32> {
        let target = if item.has(b"A") {
            let action = dict(self.doc, item, b"A")?;
            if action.get(b"S").ok()?.as_name().ok()? != b"GoTo" {
                return None;
            }
            action.get_deref(b"D", self.doc).ok()?
        } else {
            item.get_deref(b"Dest", self.doc).ok()?
        };
        match target {
            Object::Name(name) | Object::String(name, _) => self.names.get(name).copied(),
            _ => explicit_page(self.doc, target, self.pages),
        }
    }

    pub(super) fn link(&self, annotation: &Dictionary) -> Option<LinkTarget> {
        if annotation.get(b"Subtype").and_then(Object::as_name).ok()? != b"Link" {
            return None;
        }
        if let Some(action) = dict(self.doc, annotation, b"A")
            && action.get(b"S").and_then(Object::as_name).ok()? == b"URI"
        {
            let value = action.get_deref(b"URI", self.doc).ok()?;
            if value.as_str().ok()?.len() > 4096 { return None; }
            let uri = url::Url::parse(&decode_text_string(value).ok()?).ok()?;
            return matches!(uri.scheme(), "http" | "https").then(|| LinkTarget::Uri(uri.into()));
        }
        self.page(annotation).map(LinkTarget::Page)
    }

    pub(super) fn bookmarks(&self) -> Vec<Bookmark> {
        let Some(first) = self.doc.catalog().ok()
            .and_then(|catalog| dict(self.doc, catalog, b"Outlines"))
            .and_then(|root| root.get(b"First").ok())
        else {
            return Vec::new();
        };
        self.siblings(Some(first), 0, &mut HashSet::new())
    }

    fn siblings(
        &self, mut next: Option<&'a Object>, depth: usize, visited: &mut HashSet<ObjectId>,
    ) -> Vec<Bookmark> {
        let mut bookmarks = Vec::new();
        while let Some(node) = next {
            if depth >= MAX_DEPTH || visited.len() >= MAX_ITEMS {
                break;
            }
            let Ok(reference) = node.as_reference() else { break; };
            if !visited.insert(reference) {
                break;
            }
            let Ok(item) = self.doc.get_dictionary(reference) else { break; };
            next = item.get(b"Next").ok();
            let children = self.siblings(item.get(b"First").ok(), depth + 1, visited);
            let page = self.page(item);
            let title = item.get_deref(b"Title", self.doc).ok()
                .filter(|value| value.as_str().is_ok_and(|bytes| bytes.len() <= 8192))
                .and_then(|value| decode_text_string(value).ok())
                .map(|title| title.split_whitespace().collect::<Vec<_>>().join(" ")
                    .chars().take(MAX_TITLE).collect::<String>())
                .filter(|title| !title.is_empty());
            match title {
                Some(title) if page.is_some() || !children.is_empty() => bookmarks.push(Bookmark { title, page, children }),
                _ => bookmarks.extend(children),
            }
        }
        bookmarks
    }

}

fn dict<'a>(doc: &'a Document, parent: &'a Dictionary, key: &[u8]) -> Option<&'a Dictionary> {
    parent.get_deref(key, doc).ok()?.as_dict().ok()
}

fn explicit_page(doc: &Document, target: &Object, pages: &HashMap<ObjectId, u32>) -> Option<u32> {
    let (_, target) = doc.dereference(target).ok()?;
    let values = match target {
        Object::Dictionary(value) => value.get_deref(b"D", doc).ok()?.as_array().ok()?,
        _ => target.as_array().ok()?,
    };
    values.get(1)?.as_name().ok()?;
    pages.get(&values.first()?.as_reference().ok()?).copied()
}

fn named_destinations(doc: &Document, catalog: &Dictionary, pages: &HashMap<ObjectId, u32>) -> HashMap<Vec<u8>, u32> {
    let mut destinations = HashMap::new();
    if let Some(legacy) = dict(doc, catalog, b"Dests") {
        for (name, value) in legacy.iter().take(MAX_DESTINATIONS) {
            if let Some(page) = explicit_page(doc, value, pages) {
                destinations.insert(name.clone(), page);
            }
        }
    }
    let Some(tree) = dict(doc, catalog, b"Names").and_then(|names| dict(doc, names, b"Dests")) else {
        return destinations;
    };
    let mut pending = vec![tree];
    let mut visited = HashSet::new();
    let mut remaining = MAX_DESTINATIONS;
    while let Some(tree) = pending.pop() {
        if let Ok(names) = tree.get_deref(b"Names", doc).and_then(Object::as_array) {
            for pair in names.chunks_exact(2).take(remaining) {
                remaining -= 1;
                if let Ok(name) = pair[0].as_str()
                    && let Some(page) = explicit_page(doc, &pair[1], pages)
                {
                    destinations.insert(name.to_vec(), page);
                }
            }
        }
        if remaining == 0 { break; }
        if let Ok(kids) = tree.get_deref(b"Kids", doc).and_then(Object::as_array) {
            for item in kids.iter().take(MAX_ITEMS - visited.len()) {
                if let Ok(child) = item.as_reference() && visited.insert(child)
                    && let Ok(child) = doc.get_dictionary(child)
                {
                    pending.push(child);
                }
            }
        }
    }
    destinations
}

#[cfg(test)]
mod tests {
    use super::*;
    use pdf_extract::{dictionary, text_string};

    #[test]
    fn outline_preserves_duplicate_titles_and_named_destinations_without_trusting_actions() {
        let mut doc = Document::new();
        let first = doc.new_object_id();
        let second = doc.new_object_id();
        let group = doc.new_object_id();
        let external = doc.new_object_id();
        let page1 = doc.new_object_id();
        let page2 = doc.new_object_id();
        let target = |page| Object::Array(vec![Object::Reference(page), Object::Name(b"Fit".to_vec())]);
        let tree = doc.add_object(dictionary! {
            "Names" => vec![Object::string_literal("inside"), target(page2)],
        });
        doc.objects.insert(first, dictionary! {
            "Title" => text_string("Łódź & okolice"),
            "Dest" => Object::Name(b"legacy".to_vec()),
            "Next" => Object::Reference(group),
        }.into());
        doc.objects.insert(group, dictionary! {
            "Title" => text_string("Dalsza część"),
            "First" => Object::Reference(second),
            "Next" => Object::Reference(external),
        }.into());
        doc.objects.insert(second, dictionary! {
            "Title" => text_string("Łódź & okolice"),
            "A" => dictionary! { "S" => Object::Name(b"GoTo".to_vec()), "D" => Object::string_literal("inside") },
        }.into());
        doc.objects.insert(external, dictionary! {
            "Title" => text_string("Niebezpośredni adres"),
            "A" => dictionary! { "S" => Object::Name(b"GoToR".to_vec()), "D" => target(page1) },
            "Next" => Object::Reference(first),
        }.into());
        let catalog = doc.add_object(dictionary! {
            "Type" => Object::Name(b"Catalog".to_vec()),
            "Outlines" => dictionary! { "First" => Object::Reference(first) },
            "Dests" => dictionary! { "legacy" => target(page1) },
            "Names" => dictionary! { "Dests" => dictionary! { "Kids" => vec![Object::Reference(tree)] } },
        });
        doc.trailer.set(b"Root", Object::Reference(catalog));
        let bookmarks = Destinations::new(&doc, &HashMap::from([(page1, 1), (page2, 2)])).bookmarks();
        assert_eq!(target_pages(&bookmarks), HashSet::from([1, 2]));
        let markup = html(&bookmarks, |_| true);
        assert!(markup.contains("<a href=\"#pdf-strona-1\">Łódź &amp; okolice</a>"));
        assert!(markup.contains("<li>Dalsza część<ul><li><a href=\"#pdf-strona-2\">Łódź &amp; okolice</a>"));
        assert!(!markup.contains("Niebezpośredni adres"));
        let first_page_only = html(&bookmarks, |page| page == 1);
        assert!(!first_page_only.contains("Dalsza część"));
        assert!(!first_page_only.contains("#pdf-strona-2"));
    }
}
