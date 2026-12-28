//! Decisions about extracted PDF text. Never modify the source PDF.
use std::collections::{HashMap, HashSet};
pub(crate) struct Words(HashSet<String>);
impl Words {
    pub fn from(text: &str) -> Self {
        Self(
            text.split(|c: char| !c.is_alphabetic() && c != '-')
                .filter(|w| w.len() >= 4 && w.len() <= 128)
                .map(str::to_lowercase)
                .collect(),
        )
    }
    pub fn drop_hyphen(&self, left: &str, right: &str) -> bool {
        let Some(stem) = left.strip_suffix(['-', '\u{ad}']) else {
            return false;
        };
        let a = stem
            .rsplit(|c: char| !c.is_alphabetic())
            .next()
            .unwrap_or("");
        let b = right
            .split(|c: char| !c.is_alphabetic())
            .next()
            .unwrap_or("");
        if a.is_empty() || !b.starts_with(char::is_lowercase) {
            return false;
        }
        if left.ends_with('\u{ad}') {
            return true;
        }
        self.0.contains(&format!("{a}{b}").to_lowercase())
            && !self.0.contains(&format!("{a}-{b}").to_lowercase())
    }
}
fn key(s: &str) -> String {
    s.split_whitespace()
        .map(|word| {
            if word.chars().all(|c| c.is_ascii_digit()) {
                "#"
            } else {
                word
            }
        })
        .collect::<Vec<_>>()
        .join(" ")
}
fn edges(p: &str) -> [Option<&str>; 2] {
    let mut iter = p.lines().map(str::trim).filter(|s| !s.is_empty());
    let first = iter.next();
    let last = iter.next_back();
    [first, last]
}
pub(crate) fn repeated(pages: &[String]) -> [HashSet<String>; 2] {
    std::array::from_fn(|edge| {
        let mut counts = HashMap::new();
        for page in pages {
            if let Some(line) = edges(page)[edge].filter(|s| s.len() <= 120) {
                *counts.entry(key(line)).or_insert(0usize) += 1;
            }
        }
        counts
            .into_iter()
            .filter(|(_, n)| *n >= 3 && n * 4 >= pages.len() * 3)
            .map(|(s, _)| s)
            .collect()
    })
}
pub(crate) fn clean(pages: &[String]) -> Vec<String> {
    let repeats = repeated(pages);
    let words = Words::from(&pages.join("\n"));
    let mut out = Vec::new();
    for page in pages {
        let rows = page.trim().lines().collect::<Vec<_>>();
        let mut body = String::new();
        for (i, &row) in rows.iter().enumerate() {
            if rows.len() > 2
                && ((i == 0 && repeats[0].contains(&key(row)))
                    || (i + 1 == rows.len() && repeats[1].contains(&key(row))))
            {
                continue;
            }
            if words.drop_hyphen(&body, row.trim_start()) {
                body.pop();
                body.push_str(row.trim_start());
            } else {
                if !body.is_empty() {
                    body.push('\n');
                }
                body.push_str(row);
            }
        }
        out.push(body);
    }
    out
}
pub(crate) fn marginal_text(s: &str, common: &[HashSet<String>; 2]) -> bool {
    let rows = s
        .lines()
        .map(str::trim)
        .filter(|v| !v.is_empty())
        .collect::<Vec<_>>();
    rows.len() <= 2
        && rows.iter().all(|r| {
            let k = key(r);
            k == "#"
                || ["strona #", "page #", "str. #", "# / #"].contains(&k.to_lowercase().as_str())
                || common.iter().any(|set| set.contains(&k))
        })
}
#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn headers_pages_and_hyphens() {
        let pages = (1..=4)
            .map(|i| {
                format!(
                    "Raport\nTo przykład. Drugi przy-\nkład. Kolor biało-\nczerwony.\nStrona {i}"
                )
            })
            .collect::<Vec<_>>();
        let out = clean(&pages).join("\n\n");
        assert_eq!(out.matches("Drugi przykład").count(), 4);
        assert!(!out.contains("Raport") && !out.contains("Strona"));
        assert!(out.contains("biało-\nczerwony"));
        assert!(!Words::from("biało-czerwony").drop_hyphen("biało-", "czerwony"));
        assert!(Words::from("").drop_hyphen("przy\u{ad}", "kład"));
        let common = repeated(&pages);
        assert!(marginal_text("Raport\nStrona 42", &common));
        assert!(!marginal_text("Decyzja o przyznaniu nagrody", &common));
        assert!(clean(&pages[..2]).join("\n\n").contains("Raport"));
    }
}
