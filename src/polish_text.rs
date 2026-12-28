// High half of each byte page. Unassigned Windows bytes retain C1 code points.
// CP667 follows the original Mazovia layout (CP437 with 17 replacements).
const MAZ: [char; 128] = [
    'Ç', 'ü', 'é', 'â', 'ä', 'à', 'ą', 'ç', 'ê', 'ë', 'è', 'ï', 'î', 'ć', 'Ä', 'Ą', 'Ę', 'ę', 'ł',
    'ô', 'ö', 'Ć', 'û', 'ù', 'Ś', 'Ö', 'Ü', '¢', 'Ł', '¥', 'ś', 'ƒ', 'Ź', 'Ż', 'ó', 'Ó', 'ń', 'Ń',
    'ź', 'ż', '¿', '⌐', '¬', '½', '¼', '¡', '«', '»', '░', '▒', '▓', '│', '┤', '╡', '╢', '╖', '╕',
    '╣', '║', '╗', '╝', '╜', '╛', '┐', '└', '┴', '┬', '├', '─', '┼', '╞', '╟', '╚', '╔', '╩', '╦',
    '╠', '═', '╬', '╧', '╨', '╤', '╥', '╙', '╘', '╒', '╓', '╫', '╪', '┘', '┌', '█', '▄', '▌', '▐',
    '▀', 'α', 'ß', 'Γ', 'π', 'Σ', 'σ', 'µ', 'τ', 'Φ', 'Θ', 'Ω', 'δ', '∞', 'φ', 'ε', '∩', '≡', '±',
    '≥', '≤', '⌠', '⌡', '÷', '≈', '°', '∙', '·', '√', 'ⁿ', '²', '■', '\u{a0}',
];
const DOS: [char; 128] = [
    'Ç', 'ü', 'é', 'â', 'ä', 'ů', 'ć', 'ç', 'ł', 'ë', 'Ő', 'ő', 'î', 'Ź', 'Ä', 'Ć', 'É', 'Ĺ', 'ĺ',
    'ô', 'ö', 'Ľ', 'ľ', 'Ś', 'ś', 'Ö', 'Ü', 'Ť', 'ť', 'Ł', '×', 'č', 'á', 'í', 'ó', 'ú', 'Ą', 'ą',
    'Ž', 'ž', 'Ę', 'ę', '¬', 'ź', 'Č', 'ş', '«', '»', '░', '▒', '▓', '│', '┤', 'Á', 'Â', 'Ě', 'Ş',
    '╣', '║', '╗', '╝', 'Ż', 'ż', '┐', '└', '┴', '┬', '├', '─', '┼', 'Ă', 'ă', '╚', '╔', '╩', '╦',
    '╠', '═', '╬', '¤', 'đ', 'Đ', 'Ď', 'Ë', 'ď', 'Ň', 'Í', 'Î', 'ě', '┘', '┌', '█', '▄', 'Ţ', 'Ů',
    '▀', 'Ó', 'ß', 'Ô', 'Ń', 'ń', 'ň', 'Š', 'š', 'Ŕ', 'Ú', 'ŕ', 'Ű', 'ý', 'Ý', 'ţ', '´', '\u{ad}',
    '˝', '˛', 'ˇ', '˘', '§', '÷', '¸', '°', '¨', '˙', 'ű', 'Ř', 'ř', '■', '\u{a0}',
];
const WIN: [char; 128] = [
    '€', '\u{81}', '‚', '\u{83}', '„', '…', '†', '‡', '\u{88}', '‰', 'Š', '‹', 'Ś', 'Ť', 'Ž', 'Ź',
    '\u{90}', '‘', '’', '“', '”', '•', '–', '—', '\u{98}', '™', 'š', '›', 'ś', 'ť', 'ž', 'ź',
    '\u{a0}', 'ˇ', '˘', 'Ł', '¤', 'Ą', '¦', '§', '¨', '©', 'Ş', '«', '¬', '\u{ad}', '®', 'Ż', '°',
    '±', '˛', 'ł', '´', 'µ', '¶', '·', '¸', 'ą', 'ş', '»', 'Ľ', '˝', 'ľ', 'ż', 'Ŕ', 'Á', 'Â', 'Ă',
    'Ä', 'Ĺ', 'Ć', 'Ç', 'Č', 'É', 'Ę', 'Ë', 'Ě', 'Í', 'Î', 'Ď', 'Đ', 'Ń', 'Ň', 'Ó', 'Ô', 'Ő', 'Ö',
    '×', 'Ř', 'Ů', 'Ú', 'Ű', 'Ü', 'Ý', 'Ţ', 'ß', 'ŕ', 'á', 'â', 'ă', 'ä', 'ĺ', 'ć', 'ç', 'č', 'é',
    'ę', 'ë', 'ě', 'í', 'î', 'ď', 'đ', 'ń', 'ň', 'ó', 'ô', 'ő', 'ö', '÷', 'ř', 'ů', 'ú', 'ű', 'ü',
    'ý', 'ţ', '˙',
];
const ISO: [char; 128] = [
    '\u{80}', '\u{81}', '\u{82}', '\u{83}', '\u{84}', '\u{85}', '\u{86}', '\u{87}', '\u{88}',
    '\u{89}', '\u{8a}', '\u{8b}', '\u{8c}', '\u{8d}', '\u{8e}', '\u{8f}', '\u{90}', '\u{91}',
    '\u{92}', '\u{93}', '\u{94}', '\u{95}', '\u{96}', '\u{97}', '\u{98}', '\u{99}', '\u{9a}',
    '\u{9b}', '\u{9c}', '\u{9d}', '\u{9e}', '\u{9f}', '\u{a0}', 'Ą', '˘', 'Ł', '¤', 'Ľ', 'Ś', '§',
    '¨', 'Š', 'Ş', 'Ť', 'Ź', '\u{ad}', 'Ž', 'Ż', '°', 'ą', '˛', 'ł', '´', 'ľ', 'ś', 'ˇ', '¸', 'š',
    'ş', 'ť', 'ź', '˝', 'ž', 'ż', 'Ŕ', 'Á', 'Â', 'Ă', 'Ä', 'Ĺ', 'Ć', 'Ç', 'Č', 'É', 'Ę', 'Ë', 'Ě',
    'Í', 'Î', 'Ď', 'Đ', 'Ń', 'Ň', 'Ó', 'Ô', 'Ő', 'Ö', '×', 'Ř', 'Ů', 'Ú', 'Ű', 'Ü', 'Ý', 'Ţ', 'ß',
    'ŕ', 'á', 'â', 'ă', 'ä', 'ĺ', 'ć', 'ç', 'č', 'é', 'ę', 'ë', 'ě', 'í', 'î', 'ď', 'đ', 'ń', 'ň',
    'ó', 'ô', 'ő', 'ö', '÷', 'ř', 'ů', 'ú', 'ű', 'ü', 'ý', 'ţ', '˙',
];

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Legacy {
    Windows,
    Iso,
    Dos,
    Mazovia,
}
impl Legacy {
    pub const ALL: [Self; 4] = [Self::Windows, Self::Iso, Self::Dos, Self::Mazovia];
    pub fn label(self) -> &'static str {
        match self {
            Self::Windows => "Windows-1250, środkowoeuropejskie",
            Self::Iso => "ISO-8859-2, Latin 2",
            Self::Dos => "DOS Latin 2, CP852",
            Self::Mazovia => "Mazovia, CP667",
        }
    }
    fn page(self) -> &'static [char; 128] {
        match self {
            Self::Windows => &WIN,
            Self::Iso => &ISO,
            Self::Dos => &DOS,
            Self::Mazovia => &MAZ,
        }
    }
    pub fn decode(self, bytes: &[u8]) -> String {
        let page = self.page();
        bytes
            .iter()
            .map(|&b| {
                if b < 128 {
                    b as char
                } else {
                    page[b as usize - 128]
                }
            })
            .collect()
    }
    pub fn encode(self, text: &str) -> Option<Vec<u8>> {
        let page = self.page();
        text.chars()
            .map(|c| {
                if c.is_ascii() {
                    Some(c as u8)
                } else {
                    page.iter().position(|&x| x == c).map(|i| 128 + i as u8)
                }
            })
            .collect()
    }
    // Score Polish letters in context. A tie favours Windows; byte-only
    // detection is inherently ambiguous. Never apply this to valid Unicode.
    pub fn detect(bytes: &[u8]) -> Self {
        let sample = &bytes[..bytes.len().min(131072)];
        let mut best = (i32::MIN, Self::Windows);
        for enc in Self::ALL {
            let page = enc.page();
            let mut score = 0;
            for (i, &b) in sample.iter().enumerate().filter(|(_, b)| **b >= 128) {
                let c = page[b as usize - 128];
                let word = i > 0 && sample[i - 1].is_ascii_alphabetic()
                    || sample.get(i + 1).is_some_and(u8::is_ascii_alphabetic);
                score += if "ąćęłńóśźżĄĆĘŁŃÓŚŹŻ".contains(c) {
                    if c.is_uppercase() && i > 0 && sample[i - 1].is_ascii_lowercase() {
                        -2
                    } else if word {
                        6
                    } else {
                        3
                    }
                } else if c.is_control() {
                    -10
                } else if "„”’‚–—…«»•€\u{a0}".contains(c) {
                    if word
                        && i > 0
                        && sample[i - 1].is_ascii_alphabetic()
                        && sample.get(i + 1).is_some_and(u8::is_ascii_alphabetic)
                    {
                        -4
                    } else {
                        1
                    }
                } else if c.is_alphabetic() {
                    -2
                } else {
                    -5
                };
            }
            if score > best.0 {
                best = (score, enc);
            }
        }
        best.1
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum Eol {
    Windows,
    Unix,
    Mac,
}
impl Eol {
    pub const ALL: [Self; 3] = [Self::Windows, Self::Unix, Self::Mac];
    pub fn label(self) -> &'static str {
        match self {
            Self::Windows => "Windows, CRLF",
            Self::Unix => "Linux i macOS, LF",
            Self::Mac => "klasyczny Mac, CR",
        }
    }
    pub fn text(self) -> &'static str {
        match self {
            Self::Windows => "\r\n",
            Self::Unix => "\n",
            Self::Mac => "\r",
        }
    }
    #[cfg(test)]
    pub fn scan(text: &str) -> Vec<Self> {
        let mut lines = Vec::new();
        let mut it = text.bytes().peekable();
        while let Some(b) = it.next() {
            match b {
                b'\r' if it.peek() == Some(&b'\n') => {
                    it.next();
                    lines.push(Self::Windows)
                }
                b'\r' => lines.push(Self::Mac),
                b'\n' => lines.push(Self::Unix),
                _ => {}
            }
        }
        lines
    }
    pub fn convert(text: &str, original: &[Self], fallback: Self) -> String {
        let mut out = String::with_capacity(text.len());
        let mut index = 0;
        let mut it = text.chars().peekable();
        while let Some(c) = it.next() {
            if c == '\r' || c == '\n' {
                if c == '\r' && it.peek() == Some(&'\n') {
                    it.next();
                }
                out.push_str(original.get(index).copied().unwrap_or(fallback).text());
                index += 1;
            } else {
                out.push(c)
            }
        }
        out
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn polish_reference_bytes_and_full_pages() {
        let text = "Zażółć gęślą jaźń ĄĆĘŁŃÓŚŹŻ";
        for (page, fixture) in Legacy::ALL.into_iter().zip([
            &[
                90, 97, 191, 243, 179, 230, 32, 103, 234, 156, 108, 185, 32, 106, 97, 159, 241, 32,
                165, 198, 202, 163, 209, 211, 140, 143, 175,
            ][..],
            &[
                90, 97, 191, 243, 179, 230, 32, 103, 234, 182, 108, 177, 32, 106, 97, 188, 241, 32,
                161, 198, 202, 163, 209, 211, 166, 172, 175,
            ][..],
            &[
                90, 97, 190, 162, 136, 134, 32, 103, 169, 152, 108, 165, 32, 106, 97, 171, 228, 32,
                164, 143, 168, 157, 227, 224, 151, 141, 189,
            ][..],
            &[
                90, 97, 167, 162, 146, 141, 32, 103, 145, 158, 108, 134, 32, 106, 97, 166, 164, 32,
                143, 149, 144, 156, 165, 163, 152, 160, 161,
            ][..],
        ]) {
            assert!(!page.label().is_empty());
            assert_eq!(page.decode(fixture), text);
            assert_eq!(page.encode(text).unwrap(), fixture);
            assert_eq!(Legacy::detect(fixture), page);
            let all = (0..=255).collect::<Vec<u8>>();
            assert_eq!(page.encode(&page.decode(&all)).unwrap(), all);
            assert_eq!(page.encode("🌍"), None);
        }
    }
    #[test]
    fn newline_sequence() {
        let s = "ą\r\nb\nc\rd\r";
        let lines = Eol::scan(s);
        for style in Eol::ALL {
            assert!(!style.label().is_empty());
            let out = Eol::convert(s, &[], style);
            assert_eq!(Eol::scan(&out), vec![style; 4]);
            assert_eq!(Eol::convert(&out, &lines, style), s);
        }
    }
}
