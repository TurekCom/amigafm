use std::collections::HashMap;
use std::panic::{AssertUnwindSafe, catch_unwind};

use pdf_extract::{Document, MediaBox, ObjectId, OutputDev, OutputError, PlainTextOutput, Transform};
use windows::Foundation::Rect;

use super::{pdf_import::PageText, pdf_links, pdf_outline::Destinations};

const MAX_GLYPHS: usize = 32_000;
const MIN_PAIRED_ROWS: usize = 3;
const MAX_LINKS: usize = 2048;
const MAX_LINK_GLYPHS: usize = 512;

// `report` gets every page, its index and the number of pages in the document.
pub(super) fn read_pages(doc: &Document, mut report: impl FnMut(usize, usize, &PageText)) -> Vec<PageText> {
    let untagged = doc.catalog().is_ok_and(|catalog| !catalog.has(b"StructTreeRoot"));
    let order = doc.get_pages();
    let total = order.len();
    let numbers = order.iter().map(|(&number, &id)| (id, number)).collect();
    let destinations = Destinations::new(doc, &numbers);
    let mut pages = Vec::new();
    let mut links_remaining = MAX_LINKS;
    for (number, page) in order {
        let annotations = pdf_links::on_page(doc, &destinations, page, links_remaining);
        links_remaining -= annotations.len();
        let mut plain = String::new();
        let mut output = PageOutput {
            plain: PlainTextOutput::new(&mut plain),
            layout: ((untagged || !annotations.is_empty()) && horizontal_page(doc, page)).then(Layout::default),
        };
        // The library panics on some font tables. Such a page is left for OCR.
        let read = catch_unwind(AssertUnwindSafe(|| pdf_extract::output_doc_page(doc, &mut output, number)));
        match read {
            Ok(Ok(())) => {}
            Ok(Err(_)) => break,
            Err(_) => {
                drop(output);
                let page = PageText { text: String::new(), recognized: false, unread: false, links: Vec::new() };
                report(pages.len(), total, &page);
                pages.push(page);
                continue;
            }
        }
        let links = annotations.into_iter().map(|annotation| {
            let label = output.layout.as_ref().and_then(|layout| layout.link_label(&annotation));
            annotation.identify(label)
        }).collect();
        let reordered = output.layout.take().filter(|_| untagged).and_then(Layout::reading_order);
        let text = reordered.filter(|text| same_words(&plain, text)).unwrap_or(plain);
        let page = PageText { text, recognized: false, unread: false, links };
        report(pages.len(), total, &page);
        pages.push(page);
    }
    pages
}

fn horizontal_page(doc: &Document, mut page: ObjectId) -> bool {
    for _ in 0..32 {
        let Ok(dict) = doc.get_dictionary(page) else { return false; };
        if let Ok(rotation) = dict.get_deref(b"Rotate", doc) {
            return rotation.as_i64().is_ok_and(|degrees| degrees % 360 == 0);
        }
        let Ok(parent) = dict.get(b"Parent").and_then(pdf_extract::Object::as_reference) else {
            return true;
        };
        page = parent;
    }
    false
}

fn same_words(before: &str, after: &str) -> bool {
    let mut words = HashMap::new();
    for word in before.split_whitespace() {
        *words.entry(word).or_insert(0_u32) += 1;
    }
    for word in after.split_whitespace() {
        let Some(count) = words.get_mut(word) else { return false; };
        if *count == 0 { return false; }
        *count -= 1;
    }
    words.values().all(|count| *count == 0)
}

pub(super) struct OcrWord {
    pub(super) bounds: Rect,
    pub(super) text: String,
}

pub(super) fn ocr_columns(original: &str, lines: Vec<Vec<OcrWord>>, page_width: u32) -> Option<String> {
    let mut rows: Vec<_> = lines.into_iter().filter(|words| !words.is_empty())
        .map(Row::from_ocr).collect::<Option<_>>()?;
    rows.sort_by(|first, second| second.y.total_cmp(&first.y));
    reorder_columns(&rows, 0.0, f64::from(page_width)).filter(|ordered| same_words(original, ordered))
}

struct PageOutput<'a> {
    plain: PlainTextOutput<&'a mut String>,
    layout: Option<Layout>,
}

impl OutputDev for PageOutput<'_> {
    fn begin_page(&mut self, number: u32, media: &MediaBox, art: Option<(f64, f64, f64, f64)>) -> Result<(), OutputError> {
        if let Some(layout) = &mut self.layout {
            layout.page_left = media.llx;
            layout.page_width = media.urx - media.llx;
        }
        self.plain.begin_page(number, media, art)
    }

    fn end_page(&mut self) -> Result<(), OutputError> {
        self.plain.end_page()
    }

    fn output_character(&mut self, transform: &Transform, width: f64, spacing: f64, font: f64, text: &str) -> Result<(), OutputError> {
        if let Some(layout) = &mut self.layout
            && !layout.add_glyph(transform, width, font, text)
        {
            self.layout = None;
        }
        self.plain.output_character(transform, width, spacing, font, text)
    }

    fn begin_word(&mut self) -> Result<(), OutputError> { self.plain.begin_word() }
    fn end_word(&mut self) -> Result<(), OutputError> { self.plain.end_word() }
    fn end_line(&mut self) -> Result<(), OutputError> { self.plain.end_line() }
}

struct Glyph {
    left: f64,
    right: f64,
    y: f64,
    font: f64,
    text: Box<str>,
}

fn close_baselines(first: &Glyph, second: &Glyph) -> bool {
    first.y - second.y <= (first.font.min(second.font) * 0.14).clamp(0.7, 2.0)
}

fn left_to_right(text: &str) -> bool {
    !text.chars().any(|ch| matches!(ch as u32,
        0x0590..=0x08ff | 0xfb1d..=0xfdff | 0xfe70..=0xfeff | 0x10800..=0x10fff | 0x1e800..=0x1eeff))
}

#[derive(Default)]
struct Layout {
    page_left: f64,
    page_width: f64,
    glyphs: Vec<Glyph>,
}

struct Line {
    left: f64,
    right: f64,
    text: String,
}

struct Row {
    y: f64,
    font: f64,
    lines: Vec<Line>,
}

impl Layout {
    fn add_glyph(&mut self, position: &Transform, width: f64, font: f64, text: &str) -> bool {
        if text.is_empty() { return true; }
        let size = font * position.m22;
        let left = position.m31;
        let right = left + width * font * position.m11;
        let y = position.m32;
        if self.glyphs.len() == MAX_GLYPHS || text.len() > 64
            || ![left, right, y, size].into_iter().all(f64::is_finite)
            || size <= 0.0 || position.m11 <= 0.0 || position.m22 <= 0.0
            || position.m12.abs() > 0.01 || position.m21.abs() > 0.01
            || right < left || !left_to_right(text)
        {
            return false;
        }
        self.glyphs.push(Glyph { left, right, y, font: size, text: text.into() });
        true
    }

    fn reading_order(mut self) -> Option<String> {
        self.glyphs.sort_by(|first, second| second.y.total_cmp(&first.y));
        let rows: Vec<_> = self.glyphs.chunk_by(close_baselines)
            .filter_map(|row| Row::from_glyphs(row.iter())).collect();
        reorder_columns(&rows, self.page_left, self.page_width)
    }

    fn link_label(&self, annotation: &pdf_links::Annotation) -> Option<String> {
        let mut glyphs: Vec<_> = self.glyphs.iter().filter(|glyph| {
            annotation.contains((glyph.left + glyph.right) * 0.5, glyph.y + glyph.font * 0.24)
        }).take(MAX_LINK_GLYPHS + 1).collect();
        if glyphs.is_empty() || glyphs.len() > MAX_LINK_GLYPHS { return None; }
        glyphs.sort_by(|first, second| second.y.total_cmp(&first.y));
        let mut lines = glyphs.chunk_by(|first, second| close_baselines(first, second))
            .filter_map(|line| Row::from_glyphs(line.iter().copied()));
        let mut label = String::new();
        for row in &mut lines {
            let [line] = row.lines.as_slice() else { return None; };
            if !label.is_empty() { label.push(' '); }
            label.push_str(line.text.trim());
        }
        Some(pdf_links::spoken_caption(&label))
    }
}

fn reorder_columns(rows: &[Row], page_left: f64, page_width: f64) -> Option<String> {
    let candidate = |index: usize| {
        let (left, right, last) = pair_at(rows, index)?;
        let position = (right.left - page_left) / page_width;
        let prose = |line: &Line| line.text.chars().count() >= 24 && line.text.split_whitespace().take(4).count() == 4;
        (left.right < right.left && (0.32..=0.76).contains(&position) && prose(left) && prose(right))
            .then_some((index, last, left, right))
    };
    let (first, _, left_edge, right_edge) = (0..rows.len()).find_map(candidate)?;
    let font = rows[first].font;
    let (mut widest_left, mut nearest_right) = (f64::NEG_INFINITY, f64::INFINITY);
    let mut evidence = Vec::new();
    for (index, last, left, right) in (first..rows.len()).filter_map(candidate) {
        if evidence.last().is_none_or(|&(_, end)| index > end)
            && (left.left - left_edge.left).abs() <= font
            && (right.left - right_edge.left).abs() <= font
        {
            widest_left = widest_left.max(left.right);
            nearest_right = nearest_right.min(right.left);
            evidence.push((index, last));
        }
    }
    if evidence.len() < MIN_PAIRED_ROWS || nearest_right - widest_left < font * 1.5 {
        return None;
    }
    let gutter = (widest_left + nearest_right) * 0.5;
    let start = evidence.first()?.0;
    let end = evidence.last()?.1;
    let start = (0..start).rev().find(|&index| rows[index].y - rows[index + 1].y > font * 3.0)
        .map_or(0, |index| index + 1);
    let end = (end..rows.len() - 1).find(|&index| rows[index].y - rows[index + 1].y > font * 3.0)
        .unwrap_or(rows.len() - 1);
    if rows[start..=end].iter().any(|row| match row.lines.as_slice() {
        [_] => false,
        [left, right] => left.right > gutter || right.left < gutter
            || (right.left - right_edge.left).abs() > font * 1.5,
        _ => true,
    }) {
        return None;
    }

    let mut paragraphs = Vec::new();
    let (mut left, mut right) = (Vec::new(), Vec::new());
    for (index, row) in rows.iter().enumerate() {
        for line in &row.lines {
            if index >= start && index <= end && line.right <= gutter {
                left.push(line.text.as_str());
            } else if index >= start && index <= end && line.left >= gutter {
                right.push(line.text.as_str());
            } else {
                finish_columns(&mut paragraphs, &mut left, &mut right);
                paragraphs.push(line.text.clone());
            }
        }
    }
    finish_columns(&mut paragraphs, &mut left, &mut right);
    Some(paragraphs.join("\n\n"))
}

fn pair_at(rows: &[Row], index: usize) -> Option<(&Line, &Line, usize)> {
    let row = &rows[index];
    match row.lines.as_slice() {
        [left, right] => Some((left, right, index)),
        [first] => {
            let next = rows.get(index + 1)?;
            let [second] = next.lines.as_slice() else { return None; };
            if row.y - next.y > row.font.min(next.font) * 0.9 {
                return None;
            }
            if first.left < second.left {
                Some((first, second, index + 1))
            } else {
                Some((second, first, index + 1))
            }
        }
        _ => None,
    }
}

impl Row {
    fn from_glyphs<'a>(glyphs: impl IntoIterator<Item = &'a Glyph>) -> Option<Self> {
        let mut glyphs: Vec<_> = glyphs.into_iter().collect();
        let y = glyphs.first()?.y;
        let font = glyphs.iter().map(|glyph| glyph.font).fold(0.0_f64, f64::max);
        glyphs.sort_by(|first, second| first.left.total_cmp(&second.left));
        let mut lines: Vec<Line> = Vec::new();
        for glyph in glyphs {
            if let Some(line) = lines.last_mut()
                && glyph.left - line.right <= font * 1.3
            {
                if glyph.left - line.right > font * 0.16
                    && !line.text.ends_with(char::is_whitespace)
                    && !glyph.text.starts_with(char::is_whitespace)
                {
                    line.text.push(' ');
                }
                line.text.push_str(&glyph.text);
                line.right = line.right.max(glyph.right);
            } else {
                lines.push(Line { left: glyph.left, right: glyph.right, text: glyph.text.to_string() });
            }
        }
        lines.retain(|line| !line.text.trim().is_empty());
        (!lines.is_empty()).then_some(Self { y, font, lines })
    }

    fn from_ocr(mut words: Vec<OcrWord>) -> Option<Self> {
        if words.iter().any(|word| {
            let Rect { X, Y, Width, Height } = word.bounds;
            ![X, Y, Width, Height].into_iter().all(f32::is_finite)
                || Width <= 0.0 || Height <= 0.0 || word.text.trim().is_empty() || !left_to_right(&word.text)
        }) {
            return None;
        }
        let count = words.len() as f64;
        let y = -words.iter().map(|word| f64::from(word.bounds.Y + word.bounds.Height)).sum::<f64>() / count;
        let font = words.iter().map(|word| f64::from(word.bounds.Height)).sum::<f64>() / count;
        words.sort_by(|first, second| first.bounds.X.total_cmp(&second.bounds.X));
        let mut lines: Vec<Line> = Vec::new();
        for word in words {
            let left = f64::from(word.bounds.X);
            let right = left + f64::from(word.bounds.Width);
            if let Some(line) = lines.last_mut()
                && left - line.right <= font * 1.3
            {
                line.text.push(' ');
                line.text.push_str(word.text.trim());
                line.right = line.right.max(right);
            } else {
                lines.push(Line { left, right, text: word.text.trim().to_owned() });
            }
        }
        Some(Self { y, font, lines })
    }
}

fn finish_columns<'a>(paragraphs: &mut Vec<String>, left: &mut Vec<&'a str>, right: &mut Vec<&'a str>) {
    for column in [left, right] {
        if !column.is_empty() {
            paragraphs.push(column.join("\n"));
            column.clear();
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use pdf_extract::{Dictionary, Object, Stream, dictionary};
    use std::fmt::Write as _;

    fn document(text: &str, tagged: bool, rotation: i64) -> Document {
        let mut doc = Document::with_version("1.7");
        let tree = doc.new_object_id();
        let font = doc.add_object(dictionary! { "Type" => "Font", "Subtype" => "Type1",
            "BaseFont" => "Helvetica", "Encoding" => "WinAnsiEncoding" });
        let stream = doc.add_object(Stream::new(Dictionary::new(), text.as_bytes().to_vec()));
        let page = doc.add_object(dictionary! { "Type" => "Page", "Parent" => tree, "Contents" => stream,
            "Resources" => dictionary! { "Font" => dictionary! { "F1" => font } } });
        doc.objects.insert(tree, dictionary! { "Type" => "Pages",
            "Kids" => vec![Object::Reference(page)], "Count" => 1, "Rotate" => rotation,
            "MediaBox" => vec![0.into(), 0.into(), 612.into(), 792.into()] }.into());
        let mut catalog = dictionary! { "Type" => "Catalog", "Pages" => tree };
        if tagged {
            catalog.set("StructTreeRoot", dictionary! { "Type" => "StructTreeRoot", "K" => Vec::<Object>::new() });
        }
        let root = doc.add_object(catalog);
        doc.trailer.set("Root", root);
        doc
    }

    fn plain_text(doc: &Document) -> String {
        let mut plain = String::new();
        pdf_extract::output_doc_page(doc, &mut PlainTextOutput::new(&mut plain), 1).unwrap();
        plain
    }

    #[test]
    fn reflows_a_pair_of_columns_and_keeps_spanning_text_at_its_place() {
        let mut text = String::from("BT /F1 11 Tf 1 0 0 1 70 740 Tm (Heading of this long document across both columns and the entire page) Tj ");
        for row in 1..=4 {
            let y = 710 - row * 15;
            write!(text, "1 0 0 1 56 {y} Tm (Left paragraph from line {row} in column one.) Tj \
                1 0 0 1 329 {y} Tm (Right paragraph from line {row} in column two.) Tj ").unwrap();
        }
        text.push_str("1 0 0 1 110 633 Tm (Footer spanning both columns and staying below the full content) Tj ET");
        let doc = document(&text, false, 0);
        let plain = plain_text(&doc);
        let ordered = &read_pages(&doc, |_, _, _| {})[0].text;
        assert!(plain.find("Right paragraph from line 1").unwrap() < plain.find("Left paragraph from line 2").unwrap());
        assert!(ordered.find("Left paragraph from line 4").unwrap() < ordered.find("Right paragraph from line 1").unwrap());
        assert!(ordered.starts_with("Heading of this long document"));
        assert!(ordered.find("Right paragraph from line 4").unwrap() < ordered.find("Footer spanning").unwrap());
        assert!(same_words(&plain, ordered));
        for (tagged, rotation) in [(true, 0), (false, 90)] {
            let doc = document(&text, tagged, rotation);
            assert_eq!(read_pages(&doc, |_, _, _| {})[0].text, plain_text(&doc));
        }
    }

    #[test]
    fn a_broken_font_table_leaves_the_page_for_ocr() {
        let mut doc = document("BT /F1 11 Tf 60 730 Td (City) Tj ET", false, 0);
        // The table promises more letters than it has.
        let table = b"/CIDInit /ProcSet findresource begin begincmap 9 beginbfchar <0043> <0043> endbfchar";
        let table = doc.add_object(Stream::new(Dictionary::new(), table.to_vec()));
        for object in doc.objects.values_mut() {
            if let Ok(font) = object.as_dict_mut() && font.has(b"BaseFont") {
                font.set("ToUnicode", table);
            }
        }
        let mut reported = 0;
        let pages = read_pages(&doc, |_, total, _| reported += total);
        assert!(reported == 1 && pages.len() == 1 && pages[0].text.is_empty());
    }

    #[test]
    fn keeps_content_order_without_sustained_prose_in_two_columns() {
        let doc = document("BT /F1 11 Tf 1 0 0 1 60 730 Tm (City) Tj 1 0 0 1 340 730 Tm (Population) Tj \
            1 0 0 1 60 715 Tm (Gdynia) Tj 1 0 0 1 340 715 Tm (244000) Tj \
            1 0 0 1 60 700 Tm (Gdansk) Tj 1 0 0 1 340 700 Tm (486000) Tj ET", false, 0);
        assert_eq!(read_pages(&doc, |_, _, _| {})[0].text, plain_text(&doc));
    }

    #[test]
    fn reads_columns_with_staggered_baselines_and_a_shorter_right_column() {
        let mut text = String::from("BT /F1 11 Tf ");
        for row in 1..=5 {
            let y = 710 - row * 17;
            write!(text, "1 0 0 1 56 {y} Tm (Left paragraph at line {row} in column one.) Tj ").unwrap();
            if row < 5 {
                write!(text, "1 0 0 1 329 {} Tm (Right paragraph at line {row} in column two.) Tj ", y - 6).unwrap();
            }
        }
        text.push_str("ET");
        let doc = document(&text, false, 0);
        let ordered = &read_pages(&doc, |_, _, _| {})[0].text;
        assert!(ordered.find("Left paragraph at line 5").unwrap() < ordered.find("Right paragraph at line 1").unwrap());
        assert!(same_words(&plain_text(&doc), ordered));
    }

    fn words(mut x: f32, y: f32, text: &str) -> Vec<OcrWord> {
        text.split_whitespace().map(|text| {
            let width = text.len() as f32 * 10.0;
            let bounds = Rect { X: x, Y: y, Width: width, Height: 20.0 };
            x += width + 8.0;
            OcrWord { bounds, text: text.to_owned() }
        }).collect()
    }

    #[test]
    fn reflows_ocr_words_with_joined_rows_and_different_baselines() {
        let mut positions = Vec::new();
        let mut original = Vec::new();
        for index in 1..=4 {
            let y = 55.0 + index as f32 * 30.0;
            let left = format!("Left column provides useful text at line {index}.");
            let right = format!("Right column documents this example at line {index}.");
            let mut first = words(65.0, y, &left);
            let second = words(620.0, y + 8.0, &right);
            if index < 3 {
                first.extend(second);
                positions.push(first);
            } else {
                positions.push(first);
                positions.push(second);
            }
            original.push(left);
            original.push(right);
        }
        let text = original.join("\n");
        let ordered = ocr_columns(&text, positions, 1200).unwrap();
        assert!(ordered.find(&original[6]).unwrap() < ordered.find(&original[1]).unwrap());
        assert!(same_words(&text, &ordered));
    }
}
