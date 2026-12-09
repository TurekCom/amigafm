use std::fmt::Write as _;

use pdf_extract::{Dictionary, Document, Object, ObjectId, decode_text_string};
use serde::{Deserialize, Serialize};

use super::{document_preview::escape, pdf_outline::{Destinations, LinkTarget}};

const MAX_ANNOTATIONS_PER_PAGE: usize = 1024;
const MAX_LINKS_PER_PAGE: usize = 128;
const NON_VISIBLE: i64 = 1 | 2 | 32;

#[derive(Deserialize, Serialize)]
pub(super) struct Link {
    pub(super) target: LinkTarget,
    label: String,
    in_text: bool,
}

pub(super) struct Annotation {
    target: LinkTarget,
    caption: Option<String>,
    areas: Vec<Rect>,
}

struct Rect {
    left: f64,
    bottom: f64,
    right: f64,
    top: f64,
}

impl Rect {
    fn bounding_box(points: &[f64]) -> Option<Self> {
        let mut area = Self { left: f64::INFINITY, bottom: f64::INFINITY, right: f64::NEG_INFINITY, top: f64::NEG_INFINITY };
        for pair in points.chunks_exact(2) {
            area.left = area.left.min(pair[0]);
            area.right = area.right.max(pair[0]);
            area.bottom = area.bottom.min(pair[1]);
            area.top = area.top.max(pair[1]);
        }
        (area.left < area.right && area.bottom < area.top).then_some(area)
    }

    fn contains(&self, x: f64, y: f64) -> bool {
        (self.left..=self.right).contains(&x) && (self.bottom..=self.top).contains(&y)
    }
}

impl Annotation {
    pub(super) fn contains(&self, x: f64, y: f64) -> bool {
        self.areas.iter().any(|area| area.contains(x, y))
    }

    pub(super) fn identify(self, text: Option<String>) -> Link {
        let text = text.filter(|label| !label.is_empty());
        let in_text = text.is_some();
        let label = text.or(self.caption).unwrap_or_else(|| self.target.label());
        Link { target: self.target, label, in_text }
    }
}

pub(super) fn on_page(doc: &Document, destinations: &Destinations<'_>, page: ObjectId, limit: usize) -> Vec<Annotation> {
    let Some(annotations) = doc.get_dictionary(page).ok()
        .and_then(|page| page.get_deref(b"Annots", doc).ok()?.as_array().ok())
    else { return Vec::new(); };
    annotations.iter().take(MAX_ANNOTATIONS_PER_PAGE).filter_map(|item| {
        let dict = doc.dereference(item).ok()?.1.as_dict().ok()?;
        if dict.get(b"F").and_then(Object::as_i64).unwrap_or_default() & NON_VISIBLE != 0 {
            return None;
        }
        let target = destinations.link(dict)?;
        let box_points = coordinates(dict, doc, b"Rect", 4)?;
        let bounds = Rect::bounding_box(&box_points).filter(|_| box_points.len() == 4)?;
        let areas = coordinates(dict, doc, b"QuadPoints", 8 * 32)
            .filter(|points| !points.is_empty() && points.len() % 8 == 0
                && points.chunks_exact(2).all(|pair| bounds.contains(pair[0], pair[1])))
            .and_then(|points| points.chunks_exact(8).map(Rect::bounding_box).collect::<Option<Vec<_>>>())
            .unwrap_or_else(|| vec![bounds]);
        let caption = dict.get_deref(b"Contents", doc).ok()
            .filter(|value| value.as_str().is_ok_and(|bytes| bytes.len() <= 4096))
            .and_then(|value| decode_text_string(value).ok())
            .map(|text| spoken_caption(&text)).filter(|value| !value.is_empty());
        Some(Annotation { target, caption, areas })
    }).take(limit.min(MAX_LINKS_PER_PAGE)).collect()
}

fn coordinates(dict: &Dictionary, doc: &Document, key: &[u8], limit: usize) -> Option<Vec<f64>> {
    let values = dict.get_deref(key, doc).ok()?.as_array().ok()?;
    if values.len() > limit { return None; }
    values.iter().map(|value| {
        let value = f64::from(value.as_float().ok()?);
        value.is_finite().then_some(value)
    }).collect()
}

pub(super) fn spoken_caption(value: &str) -> String {
    value.split_whitespace().collect::<Vec<_>>().join(" ").chars().take(256).collect()
}

pub(super) fn write_text(output: &mut String, text: &str, links: &[Link]) {
    let text = text.trim();
    let mut ranges: Vec<_> = links.iter().enumerate().filter(|(_, link)| link.in_text)
        .filter_map(|(index, link)| {
            let mut matches = text.match_indices(&link.label);
            let (start, label) = matches.next()?;
            matches.next().is_none().then_some((start, start + label.len(), index))
        }).collect();
    ranges.sort_unstable();
    let mut previous_end = 0;
    let mut inline = ranges.iter().enumerate().filter_map(|(index, &(from, to, link))| {
        let overlap = previous_end > from || ranges.get(index + 1).is_some_and(|next| next.0 < to);
        previous_end = previous_end.max(to);
        (!overlap).then_some((from, to, link))
    }).peekable();
    let mut placed = vec![false; links.len()];
    let mut offset = 0;
    for paragraph in text.split("\n\n") {
        let start = offset + paragraph.len() - paragraph.trim_start().len();
        let end = offset + paragraph.trim_end().len();
        offset += paragraph.len() + 2;
        if start >= end { continue; }
        output.push_str("<p>");
        let mut cursor = start;
        while let Some((from, to, link)) = inline.next_if(|range| range.0 < end) {
            if from < cursor || to > end { continue; }
            write_lines(output, &text[cursor..from]);
            write_link(output, &links[link], &links[link].label);
            placed[link] = true;
            cursor = to;
        }
        write_lines(output, &text[cursor..end]);
        output.push_str("</p>\n");
    }
    if placed.contains(&false) {
        output.push_str("<h3>Odsyłacze na stronie</h3><ul>\n");
        for (index, link) in links.iter().enumerate().filter(|(index, _)| !placed[*index]) {
            let label = if links.iter().enumerate().any(|(i, other)| i != index && other.label == link.label) {
                format!("{}, {}", link.label, link.target.label())
            } else {
                link.label.clone()
            };
            output.push_str("<li>");
            write_link(output, link, &label);
            output.push_str("</li>\n");
        }
        output.push_str("</ul>\n");
    }
}

fn write_lines(output: &mut String, text: &str) {
    output.push_str(&escape(text).replace('\n', "<br>\n"));
}

fn write_link(output: &mut String, link: &Link, label: &str) {
    let _ = write!(output, "<a href=\"{}\">{}</a>", escape(&link.target.href()), escape(label));
}

#[cfg(test)]
mod tests {
    use super::*;
    use pdf_extract::{dictionary, text_string};

    #[test]
    fn link_regions_use_valid_quads_and_disregard_hidden_or_unsupported_actions() {
        let mut doc = Document::new();
        let page1 = doc.new_object_id();
        let page2 = doc.new_object_id();
        let rectangle: Vec<Object> = vec![40.into(), 100.into(), 240.into(), 150.into()];
        let quad = |x, y| vec![Object::Integer(x), Object::Integer(y), (x + 25).into(), y.into(),
            x.into(), (y - 10).into(), (x + 25).into(), (y - 10).into()];
        let area = [quad(60, 140), quad(165, 117)].concat();
        let inline = dictionary! { "Subtype" => "Link", "Rect" => rectangle.clone(), "QuadPoints" => area,
            "Dest" => vec![Object::Reference(page2), Object::Name(b"Fit".to_vec())] };
        let invalid_quads = dictionary! { "Subtype" => "Link", "Rect" => rectangle.clone(), "QuadPoints" => quad(0, 20),
            "A" => dictionary! { "S" => "URI", "URI" => text_string("https://example.test/guide") } };
        let hidden = dictionary! { "Subtype" => "Link", "Rect" => rectangle.clone(), "F" => 32,
            "A" => dictionary! { "S" => "URI", "URI" => text_string("https://example.test/hidden") } };
        let unsupported = dictionary! { "Subtype" => "Link", "Rect" => rectangle,
            "A" => dictionary! { "S" => "URI", "URI" => text_string("file:///example") } };
        doc.objects.insert(page1, dictionary! {"Annots" => vec![Object::Dictionary(inline),
            Object::Dictionary(invalid_quads), Object::Dictionary(hidden), Object::Dictionary(unsupported)]}.into());
        let numbers = [(page1, 1), (page2, 2)].into_iter().collect();
        let destinations = Destinations::new(&doc, &numbers);
        let annotations = on_page(&doc, &destinations, page1, 8);
        assert_eq!(annotations.len(), 2);
        assert!(annotations[0].contains(65.0, 135.0));
        assert!(annotations[0].contains(170.0, 110.0));
        assert!(!annotations[0].contains(105.0, 125.0));
        assert!(annotations[1].contains(105.0, 125.0));
        assert!(matches!(annotations[0].target, LinkTarget::Page(2)));
        assert!(matches!(&annotations[1].target, LinkTarget::Uri(uri) if uri == "https://example.test/guide"));
    }

    #[test]
    fn renders_a_unique_label_inline_and_keeps_ambiguous_links_available() {
        let links = [
            Link { label: "Dalszy rozdział".into(), target: LinkTarget::Page(2), in_text: true },
            Link { label: "Więcej".into(), target: LinkTarget::Page(4), in_text: true },
            Link { label: "Więcej".into(), target: LinkTarget::Uri("https://example.test/?a=1&b=2".into()), in_text: true },
        ];
        let mut html = String::new();
        write_text(&mut html, "Treść & opis. Dalszy rozdział.\n\nWięcej opisu. Więcej szczegółów.", &links);
        assert!(html.contains("<p>Treść &amp; opis. <a href=\"#pdf-strona-2\">Dalszy rozdział</a>.</p>"));
        assert!(html.contains("<p>Więcej opisu. Więcej szczegółów.</p>"));
        assert!(html.contains("<h3>Odsyłacze na stronie</h3>"));
        assert!(html.contains("<a href=\"#pdf-strona-4\">Więcej, Przejdź do strony 4</a>"));
        assert!(html.contains("<a href=\"https://example.test/?a=1&amp;b=2\">Więcej, https://"));
    }
}
