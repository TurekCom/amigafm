use encoding_rs::{Encoding, ISO_8859_2, REPLACEMENT, UTF_8, UTF_16BE, UTF_16LE, WINDOWS_1250};

const LOST: &str = "Części znaków nie udało się odczytać. W ich miejscu jest znak zastępczy.";

pub(super) struct Decoded {
    pub text: String,
    // What the reader has to know before trusting the letters.
    pub warning: Option<String>,
}

// `markup` honors the charset declared in HTML or XML. `shortened` allows the last
// character to be cut in half.
pub(super) fn decode(bytes: &[u8], markup: bool, shortened: bool) -> Decoded {
    if let Some((encoding, mark)) = Encoding::for_bom(bytes) {
        let mut bytes = &bytes[mark..];
        if shortened && encoding != UTF_8 {
            bytes = whole_utf16(bytes, encoding == UTF_16LE);
        }
        if encoding != UTF_8 {
            return with_encoding(bytes, encoding, None);
        }
        return utf8(bytes, shortened).unwrap_or_else(|| with_encoding(bytes, UTF_8, None));
    }
    let declared = markup.then(|| declared_encoding(bytes)).flatten();
    if declared.is_none_or(Encoding::is_ascii_compatible) && let Some(decoded) = utf8(bytes, shortened) {
        return decoded;
    }
    if let Some(encoding) = declared.filter(|&encoding| encoding != UTF_8) {
        return with_encoding(bytes, encoding, None);
    }
    let (valid, broken) = bytes.utf8_chunks().fold((0, 0), |(valid, broken), chunk| {
        (valid + chunk.valid().chars().filter(|c| !c.is_ascii()).count(), broken + usize::from(!chunk.invalid().is_empty()))
    });
    if valid > broken {
        return with_encoding(bytes, UTF_8, None);
    }
    let encoding = guess_polish(bytes);
    let reason = if declared.is_some() { "Plik podaje błędne kodowanie." } else { "Plik nie podaje swojego kodowania." };
    with_encoding(bytes, encoding, Some(format!(
        "{reason} Odczytano go jako {}. Część liter może być błędna.", encoding.name(),
    )))
}

fn finish(text: &str, lost: bool, mut warning: Option<String>) -> Decoded {
    if lost || text.contains('\0') {
        let warning = warning.get_or_insert_default();
        if !warning.is_empty() {
            warning.push(' ');
        }
        warning.push_str(LOST);
    }
    Decoded { text: text.replace('\0', "\u{fffd}"), warning }
}

fn with_encoding(bytes: &[u8], encoding: &'static Encoding, warning: Option<String>) -> Decoded {
    let (text, errors) = encoding.decode_without_bom_handling(bytes);
    // Bytes without a letter in a single-byte code page come out as control characters.
    let lost = errors || text.contains(|c: char| ('\u{80}'..='\u{9f}').contains(&c));
    finish(&text, lost, warning)
}

fn utf8(bytes: &[u8], shortened: bool) -> Option<Decoded> {
    let text = match std::str::from_utf8(bytes) {
        Ok(text) => text,
        Err(error) if shortened && error.error_len().is_none() => {
            std::str::from_utf8(&bytes[..error.valid_up_to()]).ok()?
        }
        Err(_) => return None,
    };
    Some(finish(text, false, None))
}

fn whole_utf16(bytes: &[u8], little: bool) -> &[u8] {
    let bytes = &bytes[..bytes.len() & !1];
    match bytes.last_chunk::<2>() {
        Some(&last) => {
            let unit = if little { u16::from_le_bytes(last) } else { u16::from_be_bytes(last) };
            if (0xd800..0xdc00).contains(&unit) { &bytes[..bytes.len() - 2] } else { bytes }
        }
        None => bytes,
    }
}

fn declared_encoding(bytes: &[u8]) -> Option<&'static Encoding> {
    let start = String::from_utf8_lossy(&bytes[..bytes.len().min(1024)]).to_ascii_lowercase();
    let value = |name: &str, text: &str| -> Option<&'static Encoding> {
        text.match_indices(name).find_map(|(at, _)| {
            let value = text[at + name.len()..].trim_start().strip_prefix('=')?
                .trim_start().trim_start_matches(['"', '\'']);
            let end = value.find(|c: char| !(c.is_ascii_alphanumeric() || "-_:.".contains(c))).unwrap_or(value.len());
            Encoding::for_label(value[..end].as_bytes())
        })
    };
    let xml = start.trim_start().strip_prefix("<?xml").and_then(|rest| rest.split("?>").next());
    let encoding = xml.and_then(|declaration| value("encoding", declaration)).or_else(|| value("charset", &start))?;
    // A readable declaration cannot be in UTF-16.
    Some(if [UTF_16LE, UTF_16BE].contains(&encoding) { UTF_8 } else { encoding }).filter(|&encoding| encoding != REPLACEMENT)
}

// The two Polish code pages differ in the letters ą, ś and ź only.
fn guess_polish(bytes: &[u8]) -> &'static Encoding {
    let (mut windows, mut iso) = (0, 0);
    for (at, byte) in bytes.iter().enumerate() {
        let beside_letter = [at.wrapping_sub(1), at + 1].iter()
            .any(|&near| bytes.get(near).is_some_and(u8::is_ascii_alphabetic));
        match byte {
            0x80..=0x9f => windows += 1,
            0xb9 | 0xa5 if beside_letter => windows += 1,
            0xb1 | 0xb6 | 0xbc | 0xa1 | 0xa6 | 0xac if beside_letter => iso += 1,
            _ => {}
        }
    }
    if iso > windows { ISO_8859_2 } else { WINDOWS_1250 }
}

#[cfg(test)]
mod tests {
    use super::*;

    const TEXT: &str = "Zażółć gęślą jaźń. Ślązak, Źródło, Ąlów i 5 – 6";

    fn encoded(encoding: &'static Encoding, text: &str) -> Vec<u8> {
        encoding.encode(text).0.into_owned()
    }

    #[test]
    fn unicode_is_read_without_a_warning_even_when_cut_in_half() {
        for (bytes, shortened) in [
            (TEXT.as_bytes().to_vec(), false),
            ([&[0xef, 0xbb, 0xbf], TEXT.as_bytes()].concat(), false),
            ([TEXT.as_bytes(), &"ą".as_bytes()[..1]].concat(), true),
            ([vec![0xff, 0xfe], TEXT.encode_utf16().flat_map(u16::to_le_bytes).collect()].concat(), false),
            ([vec![0xfe, 0xff], TEXT.encode_utf16().flat_map(u16::to_be_bytes).collect(), vec![0xd8, 0x3d, 0xde]].concat(), true),
        ] {
            let decoded = decode(&bytes, false, shortened);
            assert_eq!((decoded.text.as_str(), decoded.warning), (TEXT, None));
        }
        assert!(decode(b"abc\xc4", false, false).warning.is_some());
    }

    #[test]
    fn old_polish_text_is_guessed_and_said_to_be_a_guess() {
        let decoded = decode(&encoded(WINDOWS_1250, TEXT), false, false);
        assert_eq!(decoded.text, TEXT);
        assert!(decoded.warning.unwrap().contains("windows-1250"));
        let text = TEXT.replace('–', "-");
        let decoded = decode(&encoded(ISO_8859_2, &text), false, false);
        assert_eq!(decoded.text, text);
        let warning = decoded.warning.unwrap();
        assert!(warning.contains("ISO-8859-2") && !warning.contains(LOST));
    }

    #[test]
    fn declared_charset_is_certain_and_limited_to_markup() {
        let text = "<meta http-equiv=\"Content-Type\" content=\"text/html; charset = ISO-8859-2\">ąśź ± ą";
        let bytes = encoded(ISO_8859_2, &text.replace('±', "x"));
        let decoded = decode(&bytes, true, false);
        assert_eq!((decoded.text, decoded.warning), (text.replace('±', "x"), None));
        assert!(decode(&bytes, false, false).warning.is_some());
        let xml = "<?xml version='1.0' encoding='windows-1250'?><p>źdźbło</p>";
        let decoded = decode(&encoded(WINDOWS_1250, xml), true, false);
        assert_eq!((decoded.text.as_str(), decoded.warning), (xml, None));
        // A wrong declaration does not spoil proper UTF-8, and a false UTF-8 one is not trusted.
        assert_eq!(decode(xml.as_bytes(), true, false).text, xml);
        let decoded = decode(&encoded(WINDOWS_1250, "<meta charset=utf-8>źdźbło"), true, false);
        assert!(decoded.text.ends_with("źdźbło") && decoded.warning.unwrap().starts_with("Plik podaje błędne kodowanie."));
    }

    #[test]
    fn lost_letters_are_always_reported() {
        // One damaged place does not turn the rest of a UTF-8 text into another encoding.
        let decoded = decode(&[TEXT.as_bytes(), b"\xff", TEXT.as_bytes()].concat(), false, false);
        assert_eq!(decoded.text, format!("{TEXT}\u{fffd}{TEXT}"));
        assert_eq!(decoded.warning.as_deref(), Some(LOST));
        assert!(decode(b"\xb9\x81x", false, false).warning.unwrap().ends_with(LOST));
        assert_eq!(decode(b"a\0b", false, false).text, "a\u{fffd}b");
    }
}
