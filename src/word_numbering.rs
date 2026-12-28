use std::cell::RefCell;
use std::collections::{HashMap, HashSet};

use roxmltree::Node;

use super::document_preview::{attr, child, value};

const LEVELS: usize = 9;

pub(super) enum Shape {
    Bullet,
    // The kind is the HTML `type` of the list.
    Number { kind: &'static str, number: u32 },
    // HTML has no such number, for example "1.2" or "§ 3", so the label belongs in the text.
    Text,
}

pub(super) struct Item {
    pub label: String,
    pub shape: Shape,
}

const BULLET: Item = Item { label: String::new(), shape: Shape::Bullet };

#[derive(Default)]
struct Counters {
    // Lists based on the same definition continue each other.
    numbers: HashMap<String, [Option<u32>; LEVELS]>,
    started: HashSet<(String, usize)>,
}

pub(super) struct Numbering<'a, 'input> {
    lists: HashMap<&'a str, Node<'a, 'input>>,
    definitions: HashMap<&'a str, Node<'a, 'input>>,
    counters: RefCell<Counters>,
}

impl<'a, 'input: 'a> Numbering<'a, 'input> {
    pub(super) fn new(nodes: impl Iterator<Item = Node<'a, 'input>> + Clone) -> Self {
        let by_id = |tag: &'static str, id: &'static str| nodes.clone()
            .filter(move |node| node.has_tag_name(tag))
            .filter_map(move |node| Some((attr(node, id)?, node))).collect();
        Self {
            lists: by_id("num", "numId"),
            definitions: by_id("abstractNum", "abstractNumId"),
            counters: RefCell::default(),
        }
    }

    fn definition(&self, list: &str, styles: &HashMap<&'a str, Node<'a, 'input>>) -> Option<(&'a str, Node<'a, 'input>)> {
        let id = value(*self.lists.get(list)?, "abstractNumId")?;
        let node = *self.definitions.get(id)?;
        // A list style keeps its levels in another definition.
        let linked = value(node, "numStyleLink").and_then(|style| styles.get(style))
            .and_then(|style| child(child(*style, "pPr")?, "numPr"))
            .and_then(|properties| value(*self.lists.get(value(properties, "numId")?)?, "abstractNumId"))
            .and_then(|id| Some((id, *self.definitions.get(id)?)));
        Some(linked.unwrap_or((id, node)))
    }

    fn override_of(&self, list: &str, level: usize) -> Option<Node<'a, 'input>> {
        self.lists.get(list)?.children()
            .find(|node| node.has_tag_name("lvlOverride") && level_of(*node) == Some(level))
    }

    fn level(&self, list: &str, definition: Node<'a, 'input>, level: usize) -> Option<Node<'a, 'input>> {
        self.override_of(list, level).and_then(|node| child(node, "lvl")).or_else(|| {
            definition.children().find(|node| node.has_tag_name("lvl") && level_of(*node) == Some(level))
        })
    }

    // The level a paragraph style is tied to in the definition.
    pub(super) fn style_level(&self, list: &str, style: &str, styles: &HashMap<&'a str, Node<'a, 'input>>) -> Option<usize> {
        self.definition(list, styles)?.1.children()
            .find(|node| node.has_tag_name("lvl") && value(*node, "pStyle") == Some(style))
            .and_then(level_of)
    }

    // Counts one paragraph. Has to be called in document order.
    pub(super) fn next(&self, list: &str, level: usize, styles: &HashMap<&'a str, Node<'a, 'input>>) -> Item {
        let Some((id, definition)) = self.definition(list, styles).filter(|_| level < LEVELS) else {
            return BULLET;
        };
        let restart = |level: usize| self.override_of(list, level)
            .and_then(|node| value(node, "startOverride")).and_then(|start| start.parse().ok());
        let start = |level: usize| restart(level).or_else(|| {
            self.level(list, definition, level).and_then(|node| value(node, "start"))?.parse().ok()
        }).unwrap_or(1);
        let mut counters = self.counters.borrow_mut();
        let Counters { numbers, started } = &mut *counters;
        let numbers = numbers.entry(id.to_owned()).or_default();
        let restarted = started.insert((list.to_owned(), level)).then(|| restart(level)).flatten();
        numbers[level] = Some(match (restarted, numbers[level]) {
            (Some(start), _) => start,
            (None, Some(number)) => number.saturating_add(1),
            (None, None) => start(level),
        });
        for deeper in level + 1..LEVELS {
            let limit = self.level(list, definition, deeper).and_then(|node| value(node, "lvlRestart"))
                .and_then(|limit| limit.parse::<usize>().ok());
            if limit.is_none_or(|limit| level < limit) {
                numbers[deeper] = None;
            }
        }
        let format = |level| self.level(list, definition, level)
            .and_then(|node| value(node, "numFmt")).unwrap_or("decimal");
        let own = format(level);
        let Some(node) = self.level(list, definition, level).filter(|_| own != "bullet") else { return BULLET; };
        let simple = format!("%{}", level + 1);
        let pattern = value(node, "lvlText").map_or_else(|| format!("{simple}."), str::to_owned);
        let legal = child(node, "isLgl").is_some();
        let mut label = pattern.clone();
        for shown in 0..=level {
            let number = numbers[shown].unwrap_or_else(|| start(shown));
            let format = if legal && shown < level { "decimal" } else { format(shown) };
            label = label.replace(&format!("%{}", shown + 1), &written(number, format));
        }
        let number = numbers[level].unwrap_or_default();
        let kind = match own {
            "decimal" => Some("1"),
            // Word repeats the letter after z, HTML goes on with ab.
            "lowerLetter" if number <= 26 => Some("a"),
            "upperLetter" if number <= 26 => Some("A"),
            "lowerRoman" => Some("i"),
            "upperRoman" => Some("I"),
            _ => None,
        };
        let plain = pattern.trim_matches([' ', '.', ')', '(', '\u{a0}']) == simple;
        Item {
            label: label.trim().to_owned(),
            shape: kind.filter(|_| plain).map_or(Shape::Text, |kind| Shape::Number { kind, number }),
        }
    }
}

fn level_of(node: Node<'_, '_>) -> Option<usize> {
    attr(node, "ilvl")?.parse().ok()
}

pub(super) fn written(number: u32, format: &str) -> String {
    match format {
        "decimalZero" => format!("{number:02}"),
        "lowerLetter" | "upperLetter" if number > 0 => {
            let letter = char::from(if format == "lowerLetter" { b'a' } else { b'A' } + ((number - 1) % 26) as u8);
            letter.to_string().repeat(((number - 1) / 26 + 1).min(20) as usize)
        }
        "lowerRoman" => roman(number).to_ascii_lowercase(),
        "upperRoman" => roman(number),
        "none" => String::new(),
        _ => number.to_string(),
    }
}

fn roman(mut number: u32) -> String {
    if !(1..4000).contains(&number) {
        return number.to_string();
    }
    let mut text = String::new();
    for (value, digits) in [
        (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
        (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
    ] {
        while number >= value {
            text.push_str(digits);
            number -= value;
        }
    }
    text
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn numbers_are_written_like_in_word() {
        for (number, format, text) in [
            (4, "decimalZero", "04"), (28, "lowerLetter", "bb"), (3, "upperLetter", "C"),
            (1994, "upperRoman", "MCMXCIV"), (4, "lowerRoman", "iv"), (0, "lowerLetter", "0"), (12, "chicago", "12"),
        ] {
            assert_eq!(written(number, format), text);
        }
    }
}
