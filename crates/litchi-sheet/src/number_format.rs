//! Render stored spreadsheet values using Excel's en-US number-format syntax.
//! Section selection and date conversion are independent of the process locale.
use std::fmt::{self, Write};

use litchi_core::sheet::CellValue;

mod date;
pub(crate) use date::calendar;
#[doc(hidden)]
pub use date::serial;
#[doc(hidden)]
pub mod iso;
mod numeric;
#[doc(hidden)]
pub mod wire;

/// The en-US code of a built-in number-format identifier, as Excel en-US
/// displays it (identifier 14 is `m/d/yyyy`, not the `mm-dd-yy` listed in
/// ECMA-376 Part 1 §18.8.30). A workbook's explicit format record takes
/// precedence over this default.
#[must_use]
pub fn builtin(id: u32) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 | 59 => "0",
        2 | 60 => "0.00",
        3 | 61 => "#,##0",
        4 | 62 => "#,##0.00",
        5 | 63 => r##""$"#,##0_);("$"#,##0)"##,
        6 | 64 => r##""$"#,##0_);[Red]("$"#,##0)"##,
        7 | 65 => r##""$"#,##0.00_);("$"#,##0.00)"##,
        8 | 66 => r##""$"#,##0.00_);[Red]("$"#,##0.00)"##,
        9 | 67 => "0%",
        10 | 68 => "0.00%",
        11 => "0.00E+00",
        12 | 69 => "# ?/?",
        13 | 70 => "# ??/??",
        14 | 27..=31 | 36 | 50..=58 | 71 | 72 => "m/d/yyyy",
        15 | 73 => "d-mmm-yy",
        16 | 74 => "d-mmm",
        17 | 75 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 | 76 => "h:mm",
        21 | 32..=35 | 77 => "h:mm:ss",
        22 | 78 => "m/d/yyyy h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        41 => r#"_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)"#,
        42 => r#"_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)"#,
        43 => r#"_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)"#,
        44 => r#"_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)"#,
        45 | 79 => "mm:ss",
        46 | 80 => "[h]:mm:ss",
        47 | 81 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

/// The display text of a cell under an Excel number-format code. Errors
/// retain their literal spelling and formulas use their stored cache. Empty
/// cells and absent caches display as empty strings. Colors and fill-to-width
/// directives have no visible representation in plain text.
///
/// The result implements [`fmt::Display`] so a caller can stream it into a
/// bounded sink, including when a text section repeats a long cell value.
#[must_use]
pub fn display<'a>(value: &'a CellValue, code: &'a str, date_1904: bool) -> impl fmt::Display + 'a {
    Display {
        value,
        code,
        date_1904,
    }
}

struct Display<'a> {
    value: &'a CellValue,
    code: &'a str,
    date_1904: bool,
}

impl fmt::Display for Display<'_> {
    fn fmt(&self, out: &mut fmt::Formatter<'_>) -> fmt::Result {
        let mut value = self.value;
        while let CellValue::Formula { cached_value, .. } = value {
            let Some(cache) = cached_value else {
                return Ok(());
            };
            value = cache;
        }
        let general = self.code.is_empty() || self.code.eq_ignore_ascii_case("General");
        let number = match value {
            CellValue::Int(n) if general => return numeric::general(out, *n as f64),
            CellValue::Int(n) => *n as f64,
            CellValue::Float(n) | CellValue::DateTime(n) => *n,
            CellValue::Bool(b) => return out.write_str(if *b { "TRUE" } else { "FALSE" }),
            CellValue::Error(e) => return out.write_str(e),
            CellValue::String(text) => {
                if general || self.code == "@" {
                    return out.write_str(text);
                }
                let sections = sections(self.code);
                let section = match sections.as_slice() {
                    [_, _, _, section] => *section,
                    [section] if section.contains('@') => section,
                    _ => return out.write_str(text),
                };
                let tokens = tokenize(section);
                if sections.len() != 4 && !tokens.contains(&Token::Symbol('@')) {
                    return out.write_str(text);
                }
                for token in tokens {
                    match token {
                        Token::Symbol('@') => out.write_str(text)?,
                        _ => token.literal(out)?,
                    }
                }
                return Ok(());
            },
            CellValue::Empty | CellValue::Formula { .. } => return Ok(()),
        };
        if general || !number.is_finite() {
            return numeric::general(out, number);
        }
        let sections = sections(self.code);
        let Some((section, magnitude)) = select(&sections, number) else {
            return out.write_str("###");
        };
        if section.eq_ignore_ascii_case("General") || section == "@" {
            return numeric::general(out, number);
        }
        let tokens = tokenize(section);
        if tokens.iter().any(Token::is_date) {
            return date::write(out, &tokens, magnitude, self.date_1904);
        }
        numeric::write(out, &tokens, magnitude)
    }
}

fn sections(code: &str) -> Vec<&str> {
    let mut result = Vec::with_capacity(4);
    let mut start = 0;
    let mut chars = code.char_indices();
    while let Some((index, c)) = chars.next() {
        match c {
            '\\' | '_' | '*' => {
                chars.next();
            },
            '"' | '[' => {
                let end = if c == '[' { ']' } else { '"' };
                chars.by_ref().find(|(_, c)| *c == end);
            },
            ';' if result.len() < 3 => {
                result.push(&code[start..index]);
                start = index + 1;
            },
            _ => {},
        }
    }
    result.push(&code[start..]);
    result
}

fn condition(mut section: &str) -> Option<(&'static str, f64)> {
    while let Some(rest) = section.strip_prefix('[') {
        let (directive, after) = rest.split_once(']')?;
        for op in ["<=", ">=", "<>", "<", ">", "="] {
            if let Some(limit) = directive.strip_prefix(op) {
                return Some((op, limit.trim_matches(' ').parse().ok()?));
            }
        }
        section = after;
    }
    None
}

fn satisfies(number: f64, (op, limit): (&str, f64)) -> bool {
    match op {
        "<=" => number <= limit,
        ">=" => number >= limit,
        "<>" => number != limit,
        "<" => number < limit,
        ">" => number > limit,
        _ => number == limit,
    }
}

fn select<'a>(sections: &[&'a str], number: f64) -> Option<(&'a str, f64)> {
    let first = condition(sections[0]);
    let second = sections.get(1).and_then(|s| condition(s));
    let index = if first.is_some() || second.is_some() {
        let positive = if sections.len() >= 3 {
            number > 0.0
        } else {
            number >= 0.0
        };
        if first.map_or(positive, |c| satisfies(number, c)) {
            0
        } else if sections.len() == 1 {
            return Some(("General", number));
        } else if second.map_or(sections.len() == 2 || number < 0.0, |c| {
            satisfies(number, c)
        }) {
            1
        } else if sections.len() >= 3 {
            2
        } else {
            return None;
        }
    } else if number < 0.0 && sections.len() >= 2 {
        1
    } else if number == 0.0 && sections.len() >= 3 {
        2
    } else {
        0
    };
    // A negative section supplies its own sign (often parentheses). A
    // condition that selects both signs still needs an automatic minus.
    let magnitude = if index != 0 || matches!(first, Some(("<" | "<=", 0.0))) {
        number.abs()
    } else {
        number
    };
    Some((sections[index], magnitude))
}

#[derive(Clone, Copy, PartialEq)]
enum Token<'a> {
    Literal(&'a str),
    Symbol(char),
    Date(char, usize),
    Elapsed(char, usize),
    Period(&'a str),
    General,
}

impl Token<'_> {
    fn is_date(&self) -> bool {
        matches!(self, Self::Date(..) | Self::Elapsed(..) | Self::Period(_))
    }

    fn literal(self, out: &mut impl Write) -> fmt::Result {
        match self {
            Self::Literal(text) | Self::Period(text) => out.write_str(text),
            Self::Symbol(c) => out.write_char(c),
            Self::General => out.write_str("General"),
            Self::Date(c, n) | Self::Elapsed(c, n) => {
                for _ in 0..n {
                    out.write_char(c)?;
                }
                Ok(())
            },
        }
    }

    fn digit(self) -> bool {
        matches!(self, Self::Symbol('0' | '#' | '?'))
    }
}

fn tokenize(mut rest: &str) -> Vec<Token<'_>> {
    let mut tokens = Vec::new();
    while !rest.is_empty() {
        if let Some(word) = ["AM/PM", "A/P", "General"].iter().find_map(|word| {
            rest.get(..word.len())
                .filter(|s| s.eq_ignore_ascii_case(word))
        }) {
            tokens.push(if word.len() == 7 {
                Token::General
            } else if word.eq_ignore_ascii_case("AM/PM") {
                // The full day period is uppercase even for "am/pm".
                // Short "a/p" keeps the case of the format code.
                Token::Period("AM/PM")
            } else {
                Token::Period(word)
            });
            rest = &rest[word.len()..];
            continue;
        }
        let c = rest.chars().next().unwrap_or_default();
        rest = &rest[c.len_utf8()..];
        let token = match c {
            '"' => {
                let (text, tail) = rest.split_once('"').unwrap_or((rest, ""));
                rest = tail;
                Token::Literal(text)
            },
            '\\' | '_' | '*' => {
                let len = rest.chars().next().map_or(0, char::len_utf8);
                let (text, tail) = rest.split_at(len);
                rest = tail;
                if c == '*' {
                    continue;
                }
                Token::Literal(if c == '_' { " " } else { text })
            },
            '[' => {
                let (tag, tail) = rest.split_once(']').unwrap_or((rest, ""));
                rest = tail;
                let lower = tag.as_bytes().first().map(u8::to_ascii_lowercase);
                if let Some(unit @ (b'h' | b'm' | b's')) = lower
                    && tag.bytes().all(|c| c.eq_ignore_ascii_case(&unit))
                {
                    Token::Elapsed(char::from(unit), tag.len().min(2))
                } else if let Some(currency) = tag.strip_prefix('$') {
                    Token::Literal(currency.split('-').next().unwrap_or(""))
                } else {
                    continue;
                }
            },
            _ if matches!(c.to_ascii_lowercase(), 'y' | 'm' | 'd' | 'h' | 's') => {
                let count = rest
                    .bytes()
                    .take_while(|byte| byte.eq_ignore_ascii_case(&(c as u8)))
                    .count();
                rest = &rest[count..];
                Token::Date(c.to_ascii_lowercase(), count + 1)
            },
            _ => Token::Symbol(c),
        };
        tokens.push(token);
    }
    tokens
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn en_us_number_formats() {
        for (n, code, expected) in [
            (1234567.875, "#,##0.00", "1,234,567.88"),
            (0.1234, "0.0%", "12.3%"),
            (-15.4, r#"$0.00;[Red]($0.00)"#, "($15.40)"),
            (0.0, "0;-0;\"none\"", "none"),
            (1.25, "# ?/?", "1 1/4"),
            (2.625, "# ?/8", "2 5/8"),
            (0.125, "?/?", "1/8"),
            (1.25, "# ??/??", "1  1/4 "),
            (1.0, "# ?/?", "1    "),
            (5.0, "??0", "  5"),
            (5.5, "0.0?", "5.5 "),
            (0.5, "?/??", "1/2 "),
            (-3.0, "[<0](0);0", "(3)"),
            (-3.0, "[<5]0;0", "-3"),
            (4.0, "[<0]0", "4"),
            (-0.2, "0", "0"),
            (1.99999, "h:mm", "23:59"),
            (38608.45208333333, "h:mm", "10:51"),
            (0.0, "yyyy-mm-dd", "1900-01-00"),
            (0.0, "m/d/yyyy", "1/0/1900"),
            (0.5, "m/d/yyyy h:mm", "1/0/1900 12:00"),
            (0.12345, "m", "1"),
            (0.0, "dddd", "Saturday"),
            (1.0, "yyyy-mm-dd", "1900-01-01"),
            (366.0, "yyyy-mm-dd", "1900-12-31"),
            (12345.0, "0.00E+00", "1.23E+04"),
            (0.0123, "##0.0E+0", "12.3E-3"),
            (12345678.0, "#,##0,,", "12"),
            (19.0, "[Red][>=10]\"high;\"0;0", "high;19"),
            (5.0, "[>=10]0;[<=2]0;\"middle\"", "middle"),
            (1.0, "[< 10]#\" Wow\"", "1 Wow"),
            (10.0, "[<      10]#\" Wow\"", "10"),
            (-10.0, "[< -10]#\" Wow\"", "-10"),
            (0.0, ";;;", ""),
            (1.5, "[$€-407]0.00", "€1.50"),
            (3.0, "00000", "00003"),
            (60.0, "yyyy-mm-dd", "1900-02-29"),
            (1.0, "dddd", "Sunday"),
            (59.0, "ddd", "Tue"),
            (60.0, "dddd", "Wednesday"),
            (61.0, "dddd", "Thursday"),
            (44561.0, "dddd", "Friday"),
            (
                44561.5,
                "ddd, mmmm d, yyyy h:mm AM/PM",
                "Fri, December 31, 2021 12:00 PM",
            ),
            (1.5, "[h]:mm:ss", "36:00:00"),
            (1.25, "h:mm am/pm", "6:00 AM"),
            (1.75, "h:mm am/pm", "6:00 PM"),
            (1.75, "h:mm a/p", "6:00 p"),
            (1.000011574, "mm:ss.000", "00:01.000"),
            (5.0, "0.##", "5."),
            (5.0, "#.##", "5."),
            (0.0, "#.##", "."),
            (5.25, "0.##", "5.25"),
            (1.0, "0.##E+00", "1.E+00"),
        ] {
            assert_eq!(
                display(&CellValue::Float(n), code, false).to_string(),
                expected,
                "{n} {code}"
            );
        }
        for (id, n, expected) in [
            (14, 44561.75, "12/31/2021"),
            (15, 44561.75, "31-Dec-21"),
            (16, 44561.75, "31-Dec"),
            (17, 44561.75, "Dec-21"),
            (18, 44561.75, "6:00 PM"),
            (19, 44561.75, "6:00:00 PM"),
            (20, 44561.75, "18:00"),
            (21, 44561.75, "18:00:00"),
            (22, 44561.75, "12/31/2021 18:00"),
            (37, -1234.0, "(1,234)"),
            (39, 1234.5, "1,234.50"),
            (45, 0.0625, "30:00"),
            (46, 1.0625, "25:30:00"),
            (47, 0.00104166666, "01:30.0"),
            (48, 12345.0, "12.3E+3"),
        ] {
            let code = builtin(id).expect("a built-in format");
            assert_eq!(
                display(&CellValue::Float(n), code, false).to_string(),
                expected,
                "{id} {code}"
            );
        }
        assert_eq!(
            display(&CellValue::Float(0.0), "yyyy-mm-dd", true).to_string(),
            "1904-01-01"
        );
        for (value, code, expected) in [
            (
                CellValue::Int(1_234_567_890_123_456),
                "General",
                "1.23457E+15",
            ),
            (
                CellValue::Float(1_234_567_890_123_456.0),
                "General",
                "1.23457E+15",
            ),
            (CellValue::Int(12_345_678_901), "General", "12345678901"),
            (CellValue::Int(123_456_789_012), "General", "1.23457E+11"),
            (CellValue::Float(999_999_999_999.7), "General", "1E+12"),
            (CellValue::Int(-42), "General", "-42"),
            (CellValue::Float(1.234_567_89e-10), "General", "1.23457E-10"),
            (CellValue::Float(0.1 + 0.2), "General", "0.3"),
            (
                CellValue::Float(123_456_789_012_345_000.0),
                "0",
                "123456789012345000",
            ),
            (
                CellValue::Float(123_456_789_012_345_678.0),
                "0",
                "123456789012346000",
            ),
            (
                CellValue::Float(2f64.powi(60)),
                "#,##0",
                "1,152,921,504,606,850,000",
            ),
            (
                CellValue::Int(123_456_789_012_345_678),
                "#,##0",
                "123,456,789,012,346,000",
            ),
            (
                CellValue::Float(1_234_567.123_456_789),
                "0.000000000",
                "1234567.123456790",
            ),
            (CellValue::Float(1e20), "0.00", "100000000000000000000.00"),
            (CellValue::Float(123_456_789.0), "0", "123456789"),
        ] {
            assert_eq!(
                display(&value, code, false).to_string(),
                expected,
                "{value:?} {code}"
            );
        }
        assert_eq!(
            display(&CellValue::String("A".into()), r#"0;0;0;"x;"@\;@"#, false).to_string(),
            "x;A;A"
        );
    }
}
