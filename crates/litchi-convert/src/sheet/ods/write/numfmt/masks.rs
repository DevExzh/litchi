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
    if code.len() > 255 || code.contains(';') {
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
    Some(result)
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

fn numeric(code: &str, style: &mut Section) -> Option<()> {
    let mut input = code.chars().peekable();
    let locale_currency = code.starts_with("[$$-409]");
    let mut currency = false;
    let prefix = if locale_currency {
        input = code.strip_prefix("[$$-409]")?.chars().peekable();
        "$".to_string()
    } else if let Some(c) = input.next_if(|c| matches!(c, '$' | '€')) {
        currency = true;
        c.to_string()
    } else {
        literal(&mut input)?
    };
    let integer = Digits::read(&mut input, false)?;
    if integer.required == 0 {
        return None;
    }
    let fraction = if input.next_if_eq(&'.').is_some() {
        Digits::read(&mut input, true)?
    } else {
        Digits::default()
    };
    if fraction.count > 15 {
        return None;
    }
    let scientific = input.next_if_eq(&'E').is_some();
    if scientific {
        input.next_if_eq(&'+')?;
        input.next_if_eq(&'0')?;
        input.next_if_eq(&'0')?;
        if integer.count != 1
            || fraction.count != fraction.required
            || !fraction.separators.is_empty()
        {
            return None;
        }
    }
    let percent = input.next_if_eq(&'%').is_some();
    if scientific && percent || locale_currency && !percent || currency && !(percent || scientific)
    {
        return None;
    }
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
    if percent {
        suffix.insert(0, '%');
        // Calc imports a bracketed currency token with a literal percent.
        if !locale_currency {
            style.kind = Kind::Percentage;
        }
    }
    text(style, &prefix);
    if scientific {
        let mut pattern = String::from("0");
        if fraction.count > 0 {
            pattern.push('.');
            pattern.extend(std::iter::repeat_n('0', fraction.count));
        }
        pattern.push_str("E+00");
        style.decimal(&pattern);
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
