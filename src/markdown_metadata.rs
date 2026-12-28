//! Recognize a small, unambiguous Markdown metadata header. No YAML
//! evaluation, includes, tags or aliases. Offsets refer to untouched input.
#[derive(Debug, Default)]
pub(super) struct Metadata {
    pub end: usize,
    title: String,
    authors: Vec<String>,
}

impl Metadata {
    pub fn label(&self) -> String {
        let mut parts = Vec::new();
        if !self.title.is_empty() {
            parts.push(format!("Tytuł – {}", self.title));
        }
        if !self.authors.is_empty() {
            let label = if self.authors.len() == 1 {
                "Autor"
            } else {
                "Autorzy"
            };
            parts.push(format!("{label} – {}", self.authors.join(", ")));
        }
        parts.join("\n")
    }
}

fn scalar(value: &str) -> Option<String> {
    let v = value.trim();
    if v.starts_with(['\'', '"']) {
        let quote = v.chars().next()?;
        return Some(
            v.strip_prefix(quote)?
                .strip_suffix(quote)?
                .trim()
                .to_owned(),
        );
    }
    if v.starts_with(['|', '>', '&', '*', '!', '{', '[']) {
        return None;
    }
    Some(v.split_once(" #").map_or(v, |(x, _)| x).trim().to_owned())
}

fn authors(value: &str) -> Option<Vec<String>> {
    let Some(list) = value.strip_prefix('[') else {
        return Some(vec![scalar(value)?]);
    };
    let list = list.strip_suffix(']')?;
    let mut names = Vec::new();
    let mut begin = 0;
    let mut quoted = None;
    for (i, c) in list.char_indices() {
        if let Some(q) = quoted {
            if c == q {
                quoted = None;
            }
        } else if c == ',' {
            names.push(scalar(&list[begin..i])?);
            begin = i + 1;
        } else if matches!(c, '\'' | '"') && list[begin..i].trim().is_empty() {
            quoted = Some(c);
        }
    }
    if quoted.is_some() {
        return None;
    }
    names.push(scalar(&list[begin..])?);
    Some(names)
}

pub(super) fn read(source: &str) -> Option<Metadata> {
    let s = source.strip_prefix('\u{feff}').unwrap_or(source);
    if !s.starts_with("---") {
        return None;
    }
    let mut m = Metadata::default();
    let mut input = s;
    let mut in_authors = false;
    let mut first = true;
    while !input.is_empty() && source.len() - input.len() < 65_536 {
        let len = input.find(['\r', '\n']).unwrap_or(input.len());
        let line = input[..len].trim_end();
        let rest = &input[len..];
        input = rest
            .strip_prefix("\r\n")
            .or_else(|| rest.strip_prefix(['\r', '\n']))
            .unwrap_or(rest);
        if first {
            if line != "---" {
                return None;
            }
            first = false;
            continue;
        }
        if matches!(line, "---" | "...") {
            m.end = source.len() - input.len();
            m.authors.retain(|name| !name.is_empty());
            return (!m.title.is_empty() || !m.authors.is_empty()).then_some(m);
        }
        if line.is_empty() || line.trim_start().starts_with('#') {
            continue;
        }
        if in_authors && let Some(v) = line.trim_start().strip_prefix("- ") {
            m.authors.push(scalar(v)?);
            continue;
        }
        let (key, value) = line.split_once(':')?;
        if key.is_empty()
            || !key
                .chars()
                .all(|c| c.is_alphanumeric() || matches!(c, '_' | '-'))
        {
            return None;
        }
        let value = value.trim();
        in_authors = matches!(key, "author" | "authors") && value.is_empty();
        match key {
            "title" => m.title = scalar(value)?,
            "author" | "authors" if !in_authors => m.authors.extend(authors(value)?),
            _ => {}
        }
    }
    None
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn header_offsets_metadata_and_ordinary_markdown() {
        for br in ["\r", "\n", "\r\n"] {
            let s = [
                "\u{feff}---",
                "title: \"Łódź 😀\"",
                "author:",
                "  - Ola",
                "  - 'Żaneta'",
                "...",
                "# Rozdział",
            ]
            .join(br);
            let m = read(&s).unwrap();
            assert_eq!(m.label(), "Tytuł – Łódź 😀\nAutorzy – Ola, Żaneta");
            assert_eq!(&s[m.end..], "# Rozdział");
        }
        let one = read("---\ntitle: T\nauthor: [\"Kot, Jan\", 'Żaneta']\n---\nBody").unwrap();
        assert_eq!(one.authors, ["Kot, Jan", "Żaneta"]);
        for s in [
            "Tytuł\n---",
            "---\nTekst\n---\n",
            "---\n# Rozdział\n---",
            "---\ntitle: brak końca",
            "---\ntitle: |\n  złożony\n---",
            "---\nauthor: [A, B\n---",
        ] {
            assert!(read(s).is_none(), "{s:?}");
        }
    }
}
