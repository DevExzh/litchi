//! Structure checks for Excel number format codes supplied by an editor.

use super::NumberFormat;

impl NumberFormat {
    /// Whether a code fits a BIFF8 Format record and has well-formed
    /// sections, character operands, quoted literals and bracket directives.
    ///
    /// This checks the structure for authoring. It does not evaluate the code
    /// or validate the availability of a locale on the receiving computer.
    #[must_use]
    pub fn is_valid_code(code: &str) -> bool {
        if code.is_empty() || code.encode_utf16().count() > 255 || code.contains('\0') {
            return false;
        }
        let mut chars = code.chars();
        let mut sections = 1;
        while let Some(c) = chars.next() {
            match c {
                '"' => {
                    if !chars.by_ref().any(|ch| ch == '"') {
                        return false;
                    }
                },
                '\\' | '*' | '_' => {
                    if chars.next().is_none() {
                        return false;
                    }
                },
                '[' => {
                    let Some((token, rest)) = chars.as_str().split_once(']') else {
                        return false;
                    };
                    if !directive(token) {
                        return false;
                    }
                    chars = rest.chars();
                },
                ']' => return false,
                ';' => {
                    sections += 1;
                    if sections > 4 {
                        return false;
                    }
                },
                _ => {},
            }
        }
        true
    }
}

fn directive(token: &str) -> bool {
    if token.is_empty() || token.contains(['[', '"', ';']) {
        return false;
    }
    for op in ["<=", ">=", "<>", "<", ">", "="] {
        if let Some(limit) = token.strip_prefix(op) {
            return limit.trim().parse::<f64>().is_ok_and(f64::is_finite);
        }
    }
    // Currency and locale selectors can contain non-ASCII currency names.
    if let Some(currency) = token.strip_prefix('$') {
        return !currency.is_empty();
    }
    let token = token.to_ascii_lowercase();
    if let Some(n) = token.strip_prefix("color") {
        return n.trim().parse::<u8>().is_ok_and(|n| (1..=56).contains(&n));
    }
    matches!(
        token.as_str(),
        "h" | "hh"
            | "m"
            | "mm"
            | "s"
            | "ss"
            | "black"
            | "blue"
            | "cyan"
            | "green"
            | "magenta"
            | "red"
            | "white"
            | "yellow"
            | "dbnum1"
            | "dbnum2"
            | "dbnum3"
            | "dbnum4"
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn section_separators_and_directives_are_context_sensitive() {
        for id in 0..=81 {
            if let Some(code) = litchi_sheet::number_format::builtin(id) {
                assert!(NumberFormat::is_valid_code(code), "{id} {code}");
            }
        }
        for code in [
            r#"0";[foo]";[Red](0);0;@"#,
            r"0\;0;0;0;@",
            "[Color 56][>=1.25]0.00",
            "[$-F800]dddd",
            "[DBNum1]0",
            "[hh]:mm:ss",
        ] {
            assert!(NumberFormat::is_valid_code(code), "{code}");
        }
        for code in [
            "[foo]",
            "[Red",
            "[[Red]]",
            "]",
            "[Color57]0",
            "[>=]0",
            "0;0;0;0;0",
            "0\\",
            "0_",
            "0*",
            "0\"km",
        ] {
            assert!(!NumberFormat::is_valid_code(code), "{code}");
        }
    }
}
