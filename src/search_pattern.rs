use regex::{Regex, RegexBuilder};
use std::io;

#[derive(Clone)]
pub(super) enum Pattern {
    Text(String),
    Mask(Regex),
    Expression(Regex),
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Scope {
    Filename,
    FileFilter,
    Label,
}

pub(super) const HINT: &str = "Wpisz fragment nazwy, maskę z gwiazdką lub pytajnikiem, glob: z zakresem w nawiasach kwadratowych albo re: i wyrażenie regularne. Przedrostek text: oznacza dosłowny tekst.";

impl Pattern {
    pub(super) fn filename(query: &str) -> io::Result<Self> {
        Self::compile(query, Scope::Filename)
    }

    pub(super) fn file_filter(query: &str) -> io::Result<Self> {
        Self::compile(query, Scope::FileFilter)
    }

    pub(super) fn filter_expression(query: &str, scope: Scope) -> Option<io::Result<Self>> {
        let query = query.trim();
        (query.contains(['*', '?']) || ["re:", "glob:", "text:"].into_iter().any(|prefix| strip_prefix(query, prefix).is_some()))
            .then(|| Self::compile(query, scope))
    }

    pub(super) fn matches(&self, name: &str) -> bool {
        match self {
            Self::Text(needle) => name.to_lowercase().contains(needle),
            Self::Mask(expression) | Self::Expression(expression) => expression.is_match(name),
        }
    }

    fn compile(query: &str, scope: Scope) -> io::Result<Self> {
        let query = query.trim();
        if let Some(expression) = strip_prefix(query, "re:") {
            return Self::expression(expression);
        }
        if let Some(text) = strip_prefix(query, "text:") {
            if text.is_empty() {
                return Err(io::Error::other("Wpisz tekst po text:."));
            }
            return Ok(Self::Text(text.to_lowercase()));
        }
        if let Some(mask) = strip_prefix(query, "glob:") {
            return Self::mask(mask, scope, true);
        }
        if scope == Scope::Filename && (query.starts_with('^') || query.ends_with('$')
            || query.contains(['\\', '|'])
            || query.contains("(?")
            || query.contains('[') && query.contains(']') && query.contains('-')
            || query.contains('{') && query.contains('}'))
        {
            Self::expression(query)
        } else if query.contains(['*', '?']) {
            Self::mask(query, scope, false)
        } else {
            Ok(Self::Text(query.to_lowercase()))
        }
    }

    fn mask(mask: &str, scope: Scope, extended: bool) -> io::Result<Self> {
        if mask.is_empty() {
            return Err(io::Error::other("Wpisz maskę po glob:."));
        }
        let compile = |extended| {
            let body = mask_body(mask, extended);
            let pattern = if scope == Scope::Label { body } else { format!(r"\A{body}\z") };
            RegexBuilder::new(&pattern).case_insensitive(true).build()
        };
        compile(extended)
            // Older glob: expressions could contain literal bracketed names.
            .or_else(|error| if extended { compile(false) } else { Err(error) })
            .map(Self::Mask)
            .map_err(|_| io::Error::other("Nie można przygotować maski wyszukiwania."))
    }

    fn expression(expression: &str) -> io::Result<Self> {
        if expression.is_empty() {
            return Err(io::Error::other("Wpisz wyrażenie regularne po re:."));
        }
        RegexBuilder::new(expression)
            .case_insensitive(true)
            .build()
            .map(Self::Expression)
            .map_err(|_| io::Error::other("Nieprawidłowe wyrażenie regularne."))
    }
}

fn strip_prefix<'a>(query: &'a str, prefix: &str) -> Option<&'a str> {
    query.get(..prefix.len())?.eq_ignore_ascii_case(prefix).then(|| &query[prefix.len()..])
}

fn mask_body(mask: &str, extended: bool) -> String {
    let mut expression = String::new();
    let mut chars = mask.chars().peekable();
    let mut classes = extended;
    while let Some(ch) = chars.next() {
        match ch {
            '*' => expression.push_str(".*"),
            '?' => expression.push('.'),
            '\\' if extended && chars.peek().is_some_and(|next| matches!(next, '*' | '?' | '[' | ']' | '\\')) => {
                push_literal(&mut expression, chars.next().unwrap());
            }
            '[' if classes => {
                let mut after_class = chars.clone();
                if let Some(class) = mask_class(&mut after_class) {
                    expression.push_str(&class);
                    chars = after_class;
                } else {
                    classes = after_class.peek().is_some();
                    push_literal(&mut expression, '[');
                }
            }
            ch => push_literal(&mut expression, ch),
        }
    }
    expression
}

fn mask_class(chars: &mut std::iter::Peekable<std::str::Chars<'_>>) -> Option<String> {
    let mut expression = String::from("[");
    if chars.peek() == Some(&'!') {
        chars.next();
        expression.push('^');
    }
    let mut has_member = false;
    while let Some(ch) = chars.next() {
        match ch {
            ']' => {
                expression.push(']');
                return has_member.then_some(expression);
            }
            '\\' => push_literal(&mut expression, chars.next()?),
            '-' => expression.push('-'),
            literal => push_literal(&mut expression, literal),
        }
        has_member = true;
    }
    None
}

fn push_literal(output: &mut String, ch: char) {
    if matches!(ch, '\\' | '.' | '+' | '*' | '?' | '(' | ')' | '|' | '[' | ']' | '{'
        | '}' | '^' | '$' | '#' | '&' | '-' | '~')
    {
        output.push('\\');
    }
    output.push(ch);
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn filenames_support_literals_globs_and_explicit_or_legacy_regex() {
        let literal = Pattern::filename("Z.Ż").unwrap();
        assert!(literal.matches("z.ż.txt"));
        assert!(!literal.matches("zaż.txt"));
        let mask = Pattern::filename("Raport ?*.txt").unwrap();
        assert!(mask.matches("RAPORT Łódź.TXT"));
        assert!(!mask.matches("Mój raport Łódź.txt"));
        assert!(!mask.matches("Raport Łódź.txt.bak"));
        let extensions = Pattern::filename("Raport.*").unwrap();
        assert!(extensions.matches("Raport.txt"));
        assert!(!extensions.matches("Raport1.txt"));
        let expression = Pattern::filename(r"re:^raport\s[0-9]+\.(md|txt)$").unwrap();
        assert!(expression.matches("Raport 12.MD"));
        assert!(!expression.matches("Raport Archiwum.MD"));
        assert!(Pattern::filename(r"^Raport\d+\.txt$").unwrap().matches("Raport1.txt"));
        assert!(Pattern::filename("re:[").is_err());
        assert!(Pattern::filename("glob:").is_err());
    }

    #[test]
    fn list_patterns_can_match_the_filename_within_a_longer_label() {
        assert!(Pattern::filter_expression(r"D:\Projekty", Scope::Label).is_none());
        let mask = Pattern::filter_expression("*.txt", Scope::Label).unwrap().unwrap();
        assert!(mask.matches(r"Zapis 1.txt, folder D:\Projekty"));
        let expression = Pattern::filter_expression(r"re:Zapis \d+\.txt", Scope::Label).unwrap().unwrap();
        assert!(expression.matches(r"Zapis 1.txt, folder D:\Projekty"));
    }

    #[test]
    fn file_filters_match_complete_names_and_share_the_explicit_prefixes() {
        let mask = Pattern::file_filter("*.txt").unwrap();
        assert!(mask.matches("Zapis 1.txt"));
        assert!(!mask.matches("Zapis 1.txt.bak"));
        for compile in [Pattern::filename, Pattern::file_filter] {
            let range = compile("GLOB:Raport[1-3]-[!ab].txt").unwrap();
            assert!(range.matches("RAPORT2-Ł.TXT"));
            assert!(!range.matches("Raport2-A.txt"));
            assert!(!range.matches("Raport4-Ł.txt"));
            assert!(!range.matches("Raport2-Ł.txt.bak"));
            assert!(compile(r"glob:Raport\[1-3\].txt").unwrap().matches("Raport[1-3].txt"));
            assert!(compile("text:dział{stary}.txt").unwrap().matches("Mój dział{stary}.txt"));
            assert!(compile(r"RE:^zapis\d\.txt$").unwrap().matches("Zapis1.TXT"));
            assert!(compile("glob:Raport[a-").unwrap().matches("Raport[a-"));
            assert!(compile("glob:[9-0]").unwrap().matches("[9-0]"));
        }
    }
}
