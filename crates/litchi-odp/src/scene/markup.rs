//! Text encoding and start-tag rewriting for scene splices.

use litchi_core::xml::is_xml_char;
use litchi_core::{Error, Result};
pub(super) use litchi_odf_common::drawing::style::{StartTag, escape_attribute};
use std::ops::Range;

/// Source locations retained for fields and link tooltips.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum WrappedInline {
    Field {
        range: Range<usize>,
        content: Range<usize>,
    },
    Link {
        title: Option<Range<usize>>,
        outer: bool,
    },
}

/// Inline ODF content for one paragraph's text.
pub(super) struct Encoded {
    /// The escaped content.
    pub(super) markup: String,
    /// Whether the content is character data only (no `text:s`,
    /// `text:tab` or `text:line-break`).
    pub(super) plain: bool,
}

fn invalid(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}

/// Encode `text` as paragraph content that projects back to exactly
/// `text` under the slide parser's whitespace rules: a space run becomes a
/// literal space plus `text:s` where collapsing would drop it, `\t` is
/// `text:tab` and `\n` (or `\r\n`) is `text:line-break`.
pub(super) fn encode(prefix: &str, text: &str) -> Result<Encoded> {
    let mut markup = String::with_capacity(text.len() + 8);
    let mut plain = true;
    let characters: Vec<char> = text.chars().collect();
    let mut index = 0;
    // Whether the projection's last character is whitespace (or nothing),
    // so a literal space here would be collapsed away.
    let mut after_space = true;
    while index < characters.len() {
        let character = characters[index];
        if !is_xml_char(character) {
            return Err(invalid(format!(
                "ODP text cannot contain the control character U+{:04X}",
                u32::from(character)
            )));
        }
        match character {
            ' ' => {
                let mut count = 0;
                while index < characters.len() && characters[index] == ' ' {
                    count += 1;
                    index += 1;
                }
                let at_end = index == characters.len();
                let literal = !after_space && !at_end;
                if literal {
                    markup.push(' ');
                    count -= 1;
                }
                if count > 0 {
                    plain = false;
                    if count == 1 {
                        markup.push_str(&format!("<{prefix}:s/>"));
                    } else {
                        markup.push_str(&format!("<{prefix}:s {prefix}:c=\"{count}\"/>"));
                    }
                }
                after_space = true;
                continue;
            },
            '\t' => {
                plain = false;
                markup.push_str(&format!("<{prefix}:tab/>"));
                after_space = true;
            },
            '\r' if characters.get(index + 1) == Some(&'\n') => {},
            '\n' | '\r' => {
                plain = false;
                markup.push_str(&format!("<{prefix}:line-break/>"));
                after_space = true;
            },
            character if character.is_whitespace() => {
                // Other white space (no-break space and the like) is kept
                // as written; the projection treats it as a collapsible
                // space, as the slide parser does.
                markup.push(character);
                after_space = true;
            },
            '&' => {
                markup.push_str("&amp;");
                after_space = false;
            },
            '<' => {
                markup.push_str("&lt;");
                after_space = false;
            },
            '>' => {
                markup.push_str("&gt;");
                after_space = false;
            },
            character => {
                markup.push(character);
                after_space = false;
            },
        }
        index += 1;
    }
    Ok(Encoded { markup, plain })
}

/// The open-tag form of a start tag, rewritten only when it was
/// self-closing.
pub(super) fn open_tag(raw: &str) -> Result<String> {
    if raw.ends_with("/>") {
        Ok(StartTag::parse(raw)?.write(&[], false, false))
    } else {
        Ok(raw.to_owned())
    }
}

/// A copy of a start tag for a new sibling: open form, identities dropped.
pub(super) fn template(raw: &str) -> Result<String> {
    Ok(StartTag::parse(raw)?.write(&[], false, true))
}

/// An XML text token may occupy at most 4 MiB in an authored fragment.
/// Bound the escaped text (at most five bytes per input byte) and keep a
/// long label in the same paragraph with adjacent, unstyled spans.
pub(super) fn append_text(out: &mut String, prefix: &str, mut line: &str) -> Result<()> {
    const CHUNK: usize = 4 * 1024 * 1024 / 5;
    while line.len() > CHUNK {
        let (piece, rest) = line.split_at(line.floor_char_boundary(CHUNK));
        out.push_str(&format!("<{prefix}:span>"));
        out.push_str(&encode(prefix, piece)?.markup);
        out.push_str(&format!("</{prefix}:span>"));
        line = rest;
    }
    out.push_str(&encode(prefix, line)?.markup);
    Ok(())
}
