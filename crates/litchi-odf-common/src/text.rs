//! Inline text in OpenDocument paragraphs.

use crate::namespace::TEXTNS;
use litchi_core::{Error, Result, xml::escape_xml};
use quick_xml::{
    XmlVersion,
    encoding::Decoder,
    events::BytesStart,
    name::{Namespace, NamespaceResolver, ResolveResult},
};
use std::num::IntErrorKind;

/// Append a counted `text:s`, `text:tab` or `text:line-break`, after checking
/// the caller's expansion budget.
///
/// # Errors
/// Returns an error if the control exceeds the remaining budget.
pub fn push_control(out: &mut String, ch: char, count: usize, budget: &mut usize) -> Result<()> {
    *budget = budget.checked_sub(count).ok_or_else(|| {
        Error::InvalidFormat("ODF text control exceeds the expansion limit".into())
    })?;
    match count {
        1 => out.push(ch),
        2..=32 if ch == ' ' => out.push_str(&"                                "[..count]),
        _ => out.extend(std::iter::repeat_n(ch, count)),
    }
    Ok(())
}

/// Read the count on a resolved `text:s` element.
///
/// # Errors
/// Returns an error on an invalid XML attribute or integer.
pub fn space_count(
    element: &BytesStart<'_>,
    resolver: &NamespaceResolver,
    decoder: Decoder,
) -> Result<usize> {
    // With just the standard qualified attribute the prefix has already
    // been resolved for the element itself. References and other spellings
    // still go through the XML decoder.
    let attrs = element.attributes_raw();
    if attrs.is_empty() {
        return Ok(1);
    }
    if element.name().as_ref() == b"text:s"
        && let Some(digits) = attrs
            .strip_prefix(b" text:c=\"")
            .and_then(|s| s.strip_suffix(b"\""))
        && let Ok(value) = std::str::from_utf8(digits)
        && let Ok(n) = value.parse()
    {
        return Ok(n);
    }
    for raw in element.attributes() {
        let attr = raw
            .map_err(|error| Error::InvalidFormat(format!("invalid text:s attribute: {error}")))?;
        let (ns, local) = resolver.resolve_attribute(attr.key);
        if ns == ResolveResult::Bound(Namespace(TEXTNS.as_bytes())) && local.as_ref() == b"c" {
            let value = attr
                .decoded_and_normalized_value(XmlVersion::Explicit1_0, decoder)
                .map_err(|error| Error::XmlError(error.to_string()))?;
            return parse_count(&value);
        }
    }
    Ok(1)
}

/// Parse a decoded `text:c` value. A count above `usize::MAX` saturates, so
/// that the caller's expansion budget refuses it.
///
/// # Errors
/// Returns an error if the count is not a nonnegative integer.
pub fn parse_count(value: &str) -> Result<usize> {
    match value.trim_ascii().parse() {
        Ok(count) => Ok(count),
        Err(error) if *error.kind() == IntErrorKind::PosOverflow => Ok(usize::MAX),
        Err(_) => Err(Error::InvalidFormat("invalid text:s count".into())),
    }
}

/// Whether the space at byte `at` can be literal in compact paragraph XML.
#[must_use]
pub fn literal_space(text: &str, at: usize) -> bool {
    let bytes = text.as_bytes();
    at > 0
        && at < bytes.len().saturating_sub(1)
        && !(matches!(bytes[at - 1], b'\t' | b'\r' | b'\n')
            && matches!(bytes[at + 1], b'\t' | b'\r' | b'\n'))
}

/// Encode slide paragraph content, with carriage returns as manual breaks.
#[must_use]
pub fn encode_text_content(text: &str) -> String {
    encode(text, "<text:line-break/>")
}

/// Encode spreadsheet or annotation text, preserving literal carriage returns.
#[must_use]
pub fn inline(text: &str) -> String {
    encode(text, "&#13;")
}

pub(crate) enum Piece<'a> {
    Text(&'a str),
    Space(usize),
    Tab,
    Break,
    Return,
}

pub(crate) fn pieces(text: &str) -> impl Iterator<Item = Piece<'_>> {
    let mut start = 0;
    let mut chars = text.char_indices().peekable();
    let mut next = None;
    std::iter::from_fn(move || {
        if let Some(piece) = next.take() {
            return Some(piece);
        }
        while let Some((at, ch)) = chars.next() {
            let piece = match ch {
                ' ' => {
                    let mut count = 1usize;
                    while chars.next_if(|&(_, c)| c == ' ').is_some() {
                        count += 1;
                    }
                    if count == 1 && literal_space(text, at) {
                        continue;
                    }
                    Piece::Space(count)
                },
                '\t' => Piece::Tab,
                '\n' => Piece::Break,
                '\r' => Piece::Return,
                _ => continue,
            };
            let plain = &text[start..at];
            start = chars.peek().map_or(text.len(), |&(i, _)| i);
            if !plain.is_empty() {
                next = Some(piece);
                return Some(Piece::Text(plain));
            }
            return Some(piece);
        }
        let tail = &text[start..];
        start = text.len();
        (!tail.is_empty()).then_some(Piece::Text(tail))
    })
}

fn encode(text: &str, cr: &str) -> String {
    use std::fmt::Write as _;
    let mut output = String::with_capacity(text.len());
    for piece in pieces(text) {
        match piece {
            Piece::Text(plain) => output.push_str(&escape_xml(plain)),
            Piece::Space(1) => output.push_str("<text:s/>"),
            Piece::Space(count) => {
                let _ = write!(output, r#"<text:s text:c="{count}"/>"#);
            },
            Piece::Tab => output.push_str("<text:tab/>"),
            Piece::Break => output.push_str("<text:line-break/>"),
            Piece::Return => output.push_str(cr),
        }
    }
    output
}
