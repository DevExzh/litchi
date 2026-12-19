//! Literal parsing for formula expressions.

use litchi_core::sheet::CellValue;

/// Try to parse a literal formula expression into a `CellValue`.
///
/// Supported forms:
/// - String literals: "text" (with "" as escaped quote)
/// - Boolean literals: TRUE / FALSE (case-insensitive)
/// - Excel error constants such as `#N/A`
/// - Finite numbers, including percentages such as `12.5%`
pub fn parse_literal(s: &str) -> Option<CellValue> {
    let trimmed = s.trim();
    if trimmed.is_empty() {
        return None;
    }

    if let Some(text) = parse_string_literal(trimmed) {
        return Some(CellValue::String(text));
    }

    if trimmed.starts_with('#')
        && let Some(error) = litchi_sheet::formula::ErrorValue::from_text(trimmed)
    {
        return Some(CellValue::Error(error.text().into()));
    }

    if trimmed.eq_ignore_ascii_case("TRUE") {
        return Some(CellValue::Bool(true));
    }
    if trimmed.eq_ignore_ascii_case("FALSE") {
        return Some(CellValue::Bool(false));
    }

    if let Some(num) = parse_number_literal(trimmed) {
        return Some(num);
    }

    None
}

fn parse_string_literal(s: &str) -> Option<String> {
    let bytes = s.as_bytes();
    if bytes.len() < 2 || bytes.first() != Some(&b'"') || bytes.last() != Some(&b'"') {
        return None;
    }

    let inner = &s[1..s.len() - 1];
    if inner.is_empty() {
        return Some(String::new());
    }

    let mut out = String::new();
    let mut chars = inner.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '"' {
            if chars.peek() == Some(&'"') {
                // Escaped quote "" -> '"'.
                out.push('"');
                chars.next();
            } else {
                // Lone quote inside string – treat as is.
                out.push(ch);
            }
        } else {
            out.push(ch);
        }
    }

    Some(out)
}

fn parse_number_literal(s: &str) -> Option<CellValue> {
    // First try integer parsing.
    if let Ok(int_val) = s.parse::<i64>() {
        return Some(CellValue::Int(int_val));
    }

    let percent = s.strip_suffix('%');
    let number = percent.unwrap_or(s).parse::<f64>().ok()?;
    // Names like INF and NaN can refer to defined names in Excel.
    if !number.is_finite() {
        return None;
    }
    Some(CellValue::Float(if percent.is_some() {
        number / 100.0
    } else {
        number
    }))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn numeric_percentages_and_quoted_percent_signs_are_distinct() {
        assert_eq!(parse_literal("12.5%"), Some(CellValue::Float(0.125)));
        assert_eq!(parse_literal("-100%"), Some(CellValue::Float(-1.0)));
        assert_eq!(
            parse_literal(r#""100%""#),
            Some(CellValue::String("100%".into()))
        );
        for name in ["%", "Sales%", "NaN", "INF", "1e999"] {
            assert_eq!(parse_literal(name), None);
        }
    }
}
