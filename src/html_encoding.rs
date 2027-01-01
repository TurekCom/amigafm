//! Decode declared HTML encodings before text conversion. Only consider
//! actual metadata near the start. Never guess a legacy code page.
use encoding_rs::{Encoding, UTF_8, UTF_16BE, UTF_16LE};
use html5ever::tokenizer::{
    BufferQueue, TagKind, Token, TokenSink, TokenSinkResult, Tokenizer, states::RawKind,
};
#[cfg(test)]
use std::borrow::Cow;
use std::cell::Cell;

#[derive(Default)]
struct Header {
    found: Cell<Option<&'static Encoding>>,
    ended: Cell<bool>,
    templates: Cell<usize>,
}

fn parameter(content: &str) -> Option<&str> {
    content.split(';').find_map(|part| {
        let (key, value) = part.split_once('=')?;
        key.trim()
            .eq_ignore_ascii_case("charset")
            .then(|| value.trim().trim_matches(['\'', '"']))
    })
}

impl TokenSink for Header {
    type Handle = ();
    fn process_token(&self, token: Token, _: u64) -> TokenSinkResult<()> {
        use TokenSinkResult::{Continue, RawData};
        if self.ended.get() || self.found.get().is_some() {
            return Continue;
        }
        let Token::TagToken(tag) = token else {
            return Continue;
        };
        let name: &str = tag.name.as_ref();
        if name == "template" {
            let count = self.templates.get();
            self.templates.set(if tag.kind == TagKind::StartTag {
                count + 1
            } else {
                count.saturating_sub(1)
            });
            return Continue;
        }
        if self.templates.get() != 0 {
            return Continue;
        }
        if tag.kind == TagKind::EndTag {
            if name == "head" {
                self.ended.set(true);
            }
            return Continue;
        }
        match name {
            "script" => return RawData(RawKind::ScriptData),
            "style" | "noscript" => return RawData(RawKind::Rawtext),
            "title" => return RawData(RawKind::Rcdata),
            "html" | "head" | "link" | "base" => {}
            "meta" => {
                let attr = |key: &str| {
                    tag.attrs
                        .iter()
                        .find(|a| &*a.name.local == key)
                        .map(|a| &*a.value)
                };
                let label = attr("charset").or_else(|| {
                    if !attr("http-equiv")?
                        .trim()
                        .eq_ignore_ascii_case("content-type")
                    {
                        return None;
                    }
                    parameter(attr("content")?)
                });
                if let Some(enc) =
                    label.and_then(|s| Encoding::for_label_no_replacement(s.as_bytes()))
                {
                    // HTML byte-order marks are the reliable UTF-16 indicator.
                    self.found.set(Some(if enc == UTF_16LE || enc == UTF_16BE {
                        UTF_8
                    } else {
                        enc
                    }));
                }
            }
            _ => self.ended.set(true),
        }
        Continue
    }
}

pub(crate) fn declared(bytes: &[u8]) -> Option<&'static Encoding> {
    let input = BufferQueue::default();
    let prefix = &bytes[..bytes.len().min(4096)];
    input.push_back(String::from_utf8_lossy(prefix).into_owned().into());
    let tok = Tokenizer::new(Header::default(), Default::default());
    drop(tok.feed(&input));
    tok.end();
    tok.sink.found.get()
}

#[cfg(test)]
pub(super) fn decode_html(bytes: &[u8]) -> Option<Cow<'_, str>> {
    let (encoding, skip) =
        Encoding::for_bom(bytes).unwrap_or_else(|| (declared(bytes).unwrap_or(UTF_8), 0));
    encoding.decode_without_bom_handling_and_without_replacement(&bytes[skip..])
}

#[cfg(test)]
mod tests {
    use super::*;
    use encoding_rs::{ISO_8859_2, WINDOWS_1250};
    #[test]
    fn amiga_legacy_html_real_declarations_only() {
        for enc in [WINDOWS_1250, ISO_8859_2] {
            for tag in [
                format!("<META charset = '{}'>", enc.name()),
                format!(
                    "<meta content='text/html; charset = {}' HTTP-EQUIV=Content-Type>",
                    enc.name()
                ),
            ] {
                let s = format!(
                    "<!doctype html><head><!-- <meta charset=utf-8> --><script>\"<meta charset=utf-8>\"</script><title>Łódź</title>{tag}</head><p>Zażółć gęślą jaźń.</p>"
                );
                let (raw, _, bad) = enc.encode(&s);
                assert!(!bad);
                assert_eq!(decode_html(&raw).as_deref(), Some(s.as_str()));
            }
        }
        let fake = "<body><meta charset=windows-1250>Żółć";
        assert_eq!(decode_html(fake.as_bytes()).as_deref(), Some(fake));
        assert_eq!(
            decode_html("\u{feff}<meta charset=windows-1250>Łódź".as_bytes()).unwrap(),
            "<meta charset=windows-1250>Łódź"
        );
        assert!(decode_html(b"<meta charset=utf-8>\xff").is_none());
        for be in [true, false] {
            let s = "<meta charset=utf-8>Łódź 😀";
            let raw = "\u{feff}"
                .encode_utf16()
                .chain(s.encode_utf16())
                .flat_map(|u| if be { u.to_be_bytes() } else { u.to_le_bytes() })
                .collect::<Vec<_>>();
            assert_eq!(decode_html(&raw).as_deref(), Some(s));
        }
    }
}
