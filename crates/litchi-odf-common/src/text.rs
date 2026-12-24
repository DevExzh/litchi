//! Inline text in OpenDocument paragraphs.

use crate::namespace::TEXTNS;
use litchi_core::{Error, Result, xml::escape_xml};
use quick_xml::{
    XmlVersion,
    encoding::Decoder,
    events::BytesStart,
    name::{Namespace, NamespaceResolver, ResolveResult},
};

/// XML whitespace state shared by all the runs in a paragraph.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Whitespace {
    /// No text has been seen since the paragraph started.
    #[default]
    Start,
    /// The last character belongs to the paragraph even at its end.
    Content,
    /// A raw space must be discarded if this is the end of the paragraph.
    Trailing,
    /// Spreadsheet cells keep raw white space: Calc writes the space at the
    /// end of a line, or inside a span, as plain characters and shows it.
    Literal,
}

impl Whitespace {
    /// Append raw character data. Only XML whitespace collapses, so a
    /// non-breaking space remains part of the surrounding word.
    pub fn push(&mut self, out: &mut String, value: &str) {
        if value.is_empty() {
            return;
        }
        if *self == Self::Literal {
            // XML input normalization: CRLF and CR are one LF.
            let mut lines = value.split('\r');
            out.push_str(lines.next().unwrap_or_default());
            for line in lines {
                out.push('\n');
                out.push_str(line.strip_prefix('\n').unwrap_or(line));
            }
            return;
        }
        let initial = out.len();
        let mut start = 0;
        let bytes = value.as_bytes();
        for (at, &byte) in bytes.iter().enumerate() {
            if byte > b' ' {
                continue;
            }
            let collapse = if at == 0 {
                *self != Self::Content
            } else {
                bytes[at - 1] <= b' '
            };
            if !collapse && byte == b' ' {
                continue;
            }
            out.push_str(&value[start..at]);
            if !collapse {
                out.push(' ');
            }
            start = at + 1;
        }
        out.push_str(&value[start..]);
        if bytes[bytes.len() - 1] > b' ' {
            *self = Self::Content;
        } else if out.len() > initial {
            *self = Self::Trailing;
        }
    }

    /// Append a counted control, after checking the caller's expansion budget.
    ///
    /// # Errors
    /// Returns an error if the control exceeds the remaining budget.
    pub fn explicit(
        &mut self,
        out: &mut String,
        ch: char,
        count: usize,
        budget: &mut usize,
    ) -> Result<()> {
        *budget = budget.checked_sub(count).ok_or_else(|| {
            Error::InvalidFormat("ODF text control exceeds the expansion limit".into())
        })?;
        match count {
            0 => return Ok(()),
            1 => out.push(ch),
            2..=32 if ch == ' ' => out.push_str(&"                                "[..count]),
            _ => out.extend(std::iter::repeat_n(ch, count)),
        }
        self.mark();
        Ok(())
    }

    /// Discard a final raw space and reset at a paragraph boundary.
    pub fn finish(&mut self, out: &mut String) {
        if *self == Self::Trailing {
            out.pop();
        }
        if *self != Self::Literal {
            *self = Self::Start;
        }
    }

    /// Record text that was appended without [`Self::push`].
    pub fn mark(&mut self) {
        if *self != Self::Literal {
            *self = Self::Content;
        }
    }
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

/// Parse a decoded `text:c` value.
///
/// # Errors
/// Returns an error if the count is not a nonnegative integer.
pub fn parse_count(value: &str) -> Result<usize> {
    value
        .trim_ascii()
        .parse()
        .map_err(|_| Error::InvalidFormat("invalid text:s count".into()))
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
