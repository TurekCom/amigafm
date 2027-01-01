//! Convert only parser-confirmed formulas. Do not execute document macros,
//! carry definitions between formulas, or put raw source in the HTML.
use math_core::{LatexToMathML, MathCoreConfig, MathDisplay};
pub(crate) fn convert(tex: &str, block: bool, next: Option<char>) -> Option<String> {
    if tex.trim().is_empty()
        || tex.len() > 8192
        || (!block && (tex.trim() != tex || next.is_some_and(|c| c.is_ascii_digit())))
    {
        return None;
    }
    let mut depth = 0usize;
    for c in tex.chars() {
        match c {
            '{' => depth += 1,
            '}' => depth = depth.saturating_sub(1),
            _ => {}
        }
        if depth > 64 {
            return None;
        }
    }
    if tex.matches('\\').count() > 256 {
        return None;
    }
    let config = MathCoreConfig {
        xml_namespace: true,
        annotation: true,
        ..Default::default()
    };
    let engine = LatexToMathML::new(config, Vec::new()).ok()?;
    let display = if block {
        MathDisplay::Block
    } else {
        MathDisplay::Inline
    };
    let out = engine.convert_with_local_state(tex, display).ok()?.mathml;
    if ["<script", "<style", "<iframe", " href=", " src=", " xlink:"]
        .iter()
        .any(|bad| out.contains(bad))
    {
        return None;
    }
    Some(out)
}
#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn safe_formulas() {
        let fraction = convert(r"\frac{1}{2}", true, None).unwrap();
        assert!(fraction.contains("<mfrac>") && fraction.contains("application/x-tex"));
        assert!(convert("10-", false, Some('2')).is_none());
        assert!(convert(" ", false, None).is_none());
        assert!(convert(r"\niedozwolony", false, None).is_none());
        let unsafe_input = r"\text{</annotation><script>alert(1)</script>}";
        assert!(
            !convert(unsafe_input, false, None)
                .unwrap_or_default()
                .contains("<script>")
        );
    }
}
