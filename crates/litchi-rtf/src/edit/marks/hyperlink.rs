//! The operand boundaries in a simple HYPERLINK instruction. Retain the
//! original argument order, quoting, separators and all unedited bytes.

use std::ops::Range;

use super::{Error, Group, Source, Splice};
use crate::field::{Field, HyperlinkField};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::edit) enum Operand {
    Url,
    Anchor,
    Frame,
    Tip,
}

impl Operand {
    fn switch(self) -> &'static str {
        match self {
            Self::Url => "",
            Self::Anchor => r"\\l",
            Self::Frame => r"\\t",
            Self::Tip => r"\\o",
        }
    }

    fn value<'a>(self, link: &'a HyperlinkField<'_>) -> Option<&'a str> {
        match self {
            Self::Url => link.external_target(),
            Self::Anchor => link.bookmark(),
            Self::Frame => link.target_frame(),
            Self::Tip => link.screen_tip(),
        }
    }
}

const OPERANDS: [Operand; 4] = [Operand::Url, Operand::Anchor, Operand::Frame, Operand::Tip];

pub(super) fn verify(before: &Field<'_>, after: &Field<'_>, edits: &[(Operand, String)]) -> bool {
    let (Some(left), Some(right)) = (before.hyperlink(), after.hyperlink()) else {
        return false;
    };
    left.owner() == right.owner()
        && left.coordinates() == right.coordinates()
        && left.opens_in_new_window() == right.opens_in_new_window()
        && left.unknown_switches() == right.unknown_switches()
        && OPERANDS.into_iter().all(|operand| {
            // Only an explicitly empty replacement clears a switch.
            let expected = match edits.iter().find(|(key, _)| *key == operand) {
                Some((_, value)) => (!value.is_empty()).then_some(value.as_str()),
                None => operand.value(&left),
            };
            expected == operand.value(&right)
        })
}

fn unsupported() -> Error {
    Error::unsupported_source(
        "RTF hyperlink edits require the address first, lowercase switches and any screen tip last",
    )
}

struct Words<'a> {
    rest: &'a str,
    end: usize,
}

impl<'a> Words<'a> {
    fn next(&mut self) -> Result<Option<(&'a str, Range<usize>)>, Error> {
        let rest = self.rest.trim_ascii_start();
        if rest.is_empty() {
            return Ok(None);
        }
        let start = self.end - rest.len();
        let len = if let Some(quoted) = rest.strip_prefix('"') {
            quoted.find('"').ok_or_else(unsupported)? + 2
        } else {
            rest.find(|ch: char| ch.is_ascii_whitespace())
                .unwrap_or(rest.len())
        };
        let (word, remaining) = rest.split_at(len);
        if !remaining.is_empty() && !remaining.starts_with(|ch: char| ch.is_ascii_whitespace()) {
            return Err(unsupported());
        }
        self.rest = remaining;
        Ok(Some((word, start..start + len)))
    }
}

struct Argument {
    operand: Operand,
    start: usize,
    value: Range<usize>,
}

pub(super) fn splices(
    source: &Source<'_>,
    inst: &Group,
    edits: &[(Operand, String)],
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    let range = super::inline::simple_instruction(source, inst)?;
    let raw = source.input.get(range.clone()).ok_or_else(unsupported)?;
    // Writer can treat a tab and the rest of the instruction as part
    // of the address. Terminal padding is handled separately below.
    if raw.trim_ascii_end().contains('\t') {
        return Err(Error::unsupported_source(
            "a literal tab in an RTF hyperlink makes the target ambiguous",
        ));
    }
    // Delimiter spaces between two control words are optional. Consume
    // only the leading skip controls, leaving their original bytes in place.
    let mut start = range.start;
    let first = source.spans.partition_point(|span| span.end <= start);
    for (token, span) in source.tokens.iter().zip(&source.spans).skip(first) {
        if span.end > range.end {
            break;
        }
        match token {
            super::Token::Control(super::ControlWord::UnicodeSkip(_)) => start = span.end,
            super::Token::Text(text) if text.trim_ascii().is_empty() => {},
            _ => break,
        }
    }
    let mut words = Words {
        rest: source.input.get(start..range.end).ok_or_else(unsupported)?,
        end: range.end,
    };
    let (keyword, head) = words.next()?.ok_or_else(unsupported)?;
    if !keyword.eq_ignore_ascii_case("HYPERLINK") {
        return Err(unsupported());
    }
    let mut args = Vec::new();
    let mut last = head.end;
    let mut before_tip = None;
    while let Some((word, span)) = words.next()? {
        let prior = last;
        last = span.end;
        // Readers can interpret an uppercase switch's operand as a
        // destination, or consume everything following a tip as tip text.
        if before_tip.is_some() {
            return Err(unsupported());
        }
        if word == r"\\n" {
            continue;
        }
        let (operand, value) = if word.starts_with(r"\\") {
            let operand = OPERANDS
                .into_iter()
                .find(|op| word == op.switch())
                .ok_or_else(unsupported)?;
            let (_, value) = words.next()?.ok_or_else(unsupported)?;
            if operand == Operand::Tip {
                before_tip = Some(prior);
            }
            last = value.end;
            (operand, value)
        } else if prior == head.end {
            (Operand::Url, span.clone())
        } else {
            return Err(unsupported());
        };
        args.push(Argument {
            operand,
            start: span.start,
            value,
        });
    }
    let padded_with_tab = raw.contains('\t');
    if padded_with_tab && before_tip.is_none() {
        return Err(Error::unsupported_source(
            "a tab after the RTF address makes the hyperlink target ambiguous",
        ));
    }
    for (operand, replacement) in edits {
        let arg = args.iter().find(|arg| arg.operand == *operand);
        if replacement.is_empty() {
            if let Some(arg) = arg {
                out.push(Splice {
                    // Clearing a padded tip must not leave a literal tab
                    // next to the address or another switch.
                    range: arg.start..if padded_with_tab && *operand == Operand::Tip {
                        range.end
                    } else {
                        arg.value.end
                    },
                    bytes: String::new(),
                });
            }
            continue;
        }
        let (range, prefix) = if *operand == Operand::Tip && last < range.end {
            // Writer requires the closing quote to end the instruction.
            // Keep padding before the switch, never inside its operand.
            let padding = source.input.get(last..range.end).ok_or_else(unsupported)?;
            if let Some(arg) = arg {
                let switch = source
                    .input
                    .get(arg.start..arg.value.start)
                    .ok_or_else(unsupported)?;
                // A literal tab cannot safely move next to the address.
                let padding = padding.replace('\t', " ");
                (arg.start..range.end, format!("{padding}{switch}"))
            } else {
                (range.end..range.end, format!(" {} ", operand.switch()))
            }
        } else if let Some(arg) = arg {
            (arg.value.clone(), String::new())
        } else if *operand == Operand::Url {
            (head.end..head.end, " ".to_owned())
        } else {
            // A screen tip may consume the rest of the instruction in
            // another reader. Insert new switches before an existing tip.
            let at = before_tip.unwrap_or(last);
            (at..at, format!(" {} ", operand.switch()))
        };
        let skip = if replacement.is_ascii() {
            1
        } else {
            source.unicode_skip_at(range.start)?
        };
        let escaped = super::escape_with_skip(replacement, skip);
        out.push(Splice {
            range,
            bytes: format!("{prefix}\"{escaped}\""),
        });
    }
    Ok(())
}
