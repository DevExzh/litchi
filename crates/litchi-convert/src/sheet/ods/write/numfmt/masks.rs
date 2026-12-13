//! Whole-code recognition for ordinary ODS exports. An unknown token,
//! second numeric pattern or unsupported section cancels the translation
//! before any output is appended.

use super::{Kind, Section, push_text, section};
use std::fmt::Write as _;
use std::iter::Peekable;
use std::str::Chars;

type Input<'a> = Peekable<Chars<'a>>;

pub(super) fn parse(code: &str) -> Option<Section> {
    // A semicolon can select another section even when escaped in an
    // Excel literal. Leave its handling to the original serializer.
    if code.len() > 255 || code.contains(';') || code.contains("\"\"\"") {
        return None;
    }
    let mut style = section();
    if code == "AM/PM" {
        style.kind = Kind::Time;
        style.parts.push_str("<number:am-pm/>");
    } else if let Some(rest) = code
        .strip_prefix("[ss].")
        .or_else(|| code.strip_prefix("[s]."))
    {
        if !(1..=3).contains(&rest.len()) || !rest.bytes().all(|c| c == b'0') {
            return None;
        }
        style.elapsed = true;
        style.date_part(
            's',
            if code.starts_with("[ss]") { 2 } else { 1 },
            true,
            rest.len(),
        );
    } else if code == "0 ?/?" {
        style.parts.push_str(r#"<number:fraction number:min-integer-digits="1" number:min-numerator-digits="1" number:min-denominator-digits="1" number:max-denominator-value="9"/>"#);
    } else {
        numeric(code, &mut style)?;
    }
    Some(style)
}

/// Quotes and backslashes make literal characters, including % and /.
/// Spacing operators, unclosed literals and section breaks are not consumed.
fn literal(input: &mut Input<'_>) -> Option<String> {
    let mut result = String::new();
    loop {
        match input.peek()? {
            '"' => {
                input.next();
                loop {
                    match input.next()? {
                        '"' => break,
                        c => result.push(c),
                    }
                }
            },
            '\\' => {
                input.next();
                result.push(input.next()?);
            },
            ' ' | '-' | '+' | '(' | ')' | ':' => result.push(input.next()?),
            _ => break,
        }
        if input.peek().is_none() {
            break;
        }
    }
    // Calc re-parses quotes in embedded-text as delimiters, moving digits
    // across the separator. Apply the same literal alphabet to all three
    // positions so a quote cannot slip through a prefix or suffix either.
    result
        .chars()
        .all(|c| {
            (c.is_ascii_graphic() && c != '"')
                || matches!(
                    c,
                    ' ' | '£' | '¥' | '°' | '²' | 'µ' | '·' | '‒' | '—' | '‰' | '€' | '▲'
                )
        })
        .then_some(result)
}

fn text(style: &mut Section, literal: &str) {
    if !literal.is_empty() {
        style.parts.push_str("<number:text>");
        push_text(&mut style.parts, literal);
        style.parts.push_str("</number:text>");
    }
}

#[derive(Default)]
struct Digits {
    count: usize,
    required: usize,
    separators: Vec<(usize, String)>,
}

impl Digits {
    /// Optional integer digits may precede the padding zeros. Optional
    /// decimal places may follow the required fractional digits.
    fn read(input: &mut Input<'_>, fraction: bool) -> Option<Self> {
        let mut digits = Self::default();
        loop {
            match input.next()? {
                '#' if fraction || digits.required == 0 => {},
                '0' if !fraction || digits.required == digits.count => digits.required += 1,
                _ => return None,
            }
            digits.count += 1;
            if input.peek().is_none() {
                break;
            }
            let mut next = input.clone();
            let separator = literal(&mut next)?;
            if !matches!(next.peek(), Some('0' | '#')) {
                break;
            }
            if !separator.is_empty() {
                digits.separators.push((digits.count, separator));
            }
            *input = next;
        }
        Some(digits)
    }

    fn append(&self, out: &mut String, fraction: bool) {
        // ODF counts integer positions from the right. The decimal point
        // occupies the first negative position on the fractional side.
        for (before, separator) in self.separators.iter().rev() {
            let pos = if fraction {
                -1 - (*before as i64)
            } else {
                (self.count - before) as i64
            };
            let _ = write!(out, r#"<number:embedded-text number:position="{pos}">"#);
            push_text(out, separator);
            out.push_str("</number:embedded-text>");
        }
    }
}

enum Prefix {
    Text,
    Currency,
    LocaleDollar,
}

enum Field {
    Decimal,
    Percentage,
    Scientific,
}

/// Allow only whole numeric grammars exercised by the Calc differential
/// in tools/odf_format_cases.py. Digits::read enforces #*0+ on the left
/// and 0*#* on the right, allowing literal separators between digits.
fn admitted_kind(
    prefix: Prefix,
    field: &Field,
    integer: &Digits,
    fraction: &Digits,
) -> Option<Kind> {
    if !(1..=16).contains(&integer.count)
        || integer.required == 0
        || integer.separators.len() > 3
        || fraction.count > 15
        || fraction.separators.len() > 2
    {
        return None;
    }
    match (prefix, field) {
        // Literal-decorated identifiers and decimals, e.g. #00-00-0000
        // and 00"-"00.00"-"00.
        (Prefix::Text, Field::Decimal) => Some(Kind::Number),
        // A single trailing scale operator, e.g. 00" "00% or €0.0%.
        (Prefix::Text | Prefix::Currency, Field::Percentage) => Some(Kind::Percentage),
        // Calc imports the percent in [$$-409]0.0% as literal text.
        (Prefix::LocaleDollar, Field::Percentage) => Some(Kind::Number),
        // One mantissa digit, fixed decimals and E+00, e.g. $0.00E+00.
        (Prefix::Text | Prefix::Currency, Field::Scientific)
            if integer.count == 1
                && (1..=3).contains(&fraction.count)
                && fraction.required == fraction.count
                && fraction.separators.is_empty() =>
        {
            Some(Kind::Number)
        },
        _ => None,
    }
}

fn numeric(code: &str, style: &mut Section) -> Option<()> {
    let mut input = code.chars().peekable();
    let (prefix_kind, prefix) = if let Some(rest) = code.strip_prefix("[$$-409]") {
        input = rest.chars().peekable();
        (Prefix::LocaleDollar, "$".to_string())
    } else if let Some(c) = input.next_if(|c| matches!(c, '$' | '€')) {
        (Prefix::Currency, c.to_string())
    } else {
        (Prefix::Text, literal(&mut input)?)
    };
    let integer = Digits::read(&mut input, false)?;
    let fraction = if input.next_if_eq(&'.').is_some() {
        Digits::read(&mut input, true)?
    } else {
        Digits::default()
    };
    let field = if input.next_if_eq(&'E').is_some() {
        input.next_if_eq(&'+')?;
        input.next_if_eq(&'0')?;
        input.next_if_eq(&'0')?;
        Field::Scientific
    } else if input.next_if_eq(&'%').is_some() {
        Field::Percentage
    } else {
        Field::Decimal
    };
    let mut suffix = if input.peek().is_some() {
        literal(&mut input)?
    } else {
        String::new()
    };
    // A percent between placeholders is not a suffix. In particular,
    // counting every percent as another scale factor changes the result.
    if input.next().is_some() {
        return None;
    }
    style.kind = admitted_kind(prefix_kind, &field, &integer, &fraction)?;
    if matches!(field, Field::Percentage) {
        suffix.insert(0, '%');
    }
    text(style, &prefix);
    if matches!(field, Field::Scientific) {
        style.decimal(&format!("0.{}E+00", "0".repeat(fraction.count)));
    } else {
        let _ = write!(
            style.parts,
            r#"<number:number number:min-integer-digits="{}" number:decimal-places="{}" number:min-decimal-places="{}""#,
            integer.required, fraction.count, fraction.required
        );
        if integer.separators.is_empty() && fraction.separators.is_empty() {
            style.parts.push_str("/>");
        } else {
            style.parts.push('>');
            fraction.append(&mut style.parts, true);
            integer.append(&mut style.parts, false);
            style.parts.push_str("</number:number>");
        }
    }
    text(style, &suffix);
    Some(())
}
