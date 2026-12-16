//! The operand boundaries in a simple HYPERLINK instruction. Retain the
//! original argument order, quoting, separators and all unedited bytes.

use std::ops::Range;

use super::{ControlWord, Error, Group, Source, Splice, Token};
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
    source: &'a Source<'a>,
    rest: &'a str,
    end: usize,
}

impl<'a> Words<'a> {
    /// A Unicode skip control has no field-code characters. Only consume
    /// actual lexer tokens, never a literal escaped backslash or fallback.
    fn skip_end(&self, offset: usize) -> Option<usize> {
        let index = self
            .source
            .spans
            .partition_point(|span| span.start < offset);
        let span = self.source.spans.get(index)?;
        (span.start == offset
            && span.end <= self.end
            && matches!(
                self.source.tokens.get(index),
                Some(Token::Control(ControlWord::UnicodeSkip(_)))
            )
            && !self.source.fallbacks.skips(offset))
        .then_some(span.end)
    }

    // A control can touch the end of an unquoted word. Its optional
    // delimiter belongs to the control. A following separator or the
    // end of the instruction makes it an operand boundary.
    fn bare_len(&self, text: &str) -> usize {
        let len = text
            .find(|ch: char| ch.is_ascii_whitespace())
            .unwrap_or(text.len());
        for (index, _) in text.split_at(len).0.match_indices(r"\uc") {
            let Some(mut end) = self.skip_end(self.end - text.len() + index) else {
                continue;
            };
            while let Some(next) = self.skip_end(end) {
                end = next;
            }
            if self.source.input.get(end..self.end).is_some_and(|tail| {
                tail.is_empty() || tail.starts_with(|ch: char| ch.is_ascii_whitespace())
            }) {
                return index;
            }
        }
        len
    }

    /// Separate literal padding from skip controls and their delimiters.
    /// Writer consumes padding after the closing quote as tip text.
    fn trailer(&self, mut offset: usize) -> Result<(String, String), Error> {
        let mut padding = String::new();
        let mut controls = String::new();
        while offset < self.end {
            let tail = self
                .source
                .input
                .get(offset..self.end)
                .ok_or_else(unsupported)?;
            let space = tail.len() - tail.trim_ascii_start().len();
            if space != 0 {
                padding.push_str(tail.split_at(space).0);
                offset += space;
            } else {
                let end = self.skip_end(offset).ok_or_else(unsupported)?;
                controls.push_str(self.source.input.get(offset..end).ok_or_else(unsupported)?);
                offset = end;
            }
        }
        Ok((padding, controls))
    }

    fn next(&mut self) -> Result<Option<(&'a str, Range<usize>)>, Error> {
        let mut rest = self.rest.trim_ascii_start();
        while rest.starts_with(r"\uc")
            && let Some(end) = self.skip_end(self.end - rest.len())
        {
            rest = self
                .source
                .input
                .get(end..self.end)
                .ok_or_else(unsupported)?
                .trim_ascii_start();
        }
        if rest.is_empty() {
            return Ok(None);
        }
        let start = self.end - rest.len();
        let len = if let Some(quoted) = rest.strip_prefix('"') {
            quoted.find('"').ok_or_else(unsupported)? + 2
        } else {
            self.bare_len(rest)
        };
        let (word, remaining) = rest.split_at(len);
        if !remaining.is_empty()
            && !remaining.starts_with(|ch: char| ch.is_ascii_whitespace())
            && self.skip_end(start + len).is_none()
        {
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
    let mut words = Words {
        source,
        rest: raw,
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
                // Removing a switch must not reset the skip count inherited
                // by a later operand. Retain the separator if it sets one.
                let separator = source
                    .input
                    .get(arg.start + operand.switch().len()..arg.value.start)
                    .ok_or_else(unsupported)?;
                let mut retained = if separator.contains(r"\uc") {
                    separator.to_owned()
                } else {
                    String::new()
                };
                out.push(Splice {
                    // Clearing a padded tip must not leave a literal tab
                    // next to the address or another switch.
                    range: arg.start..if padded_with_tab && *operand == Operand::Tip {
                        retained.push_str(&words.trailer(last)?.1);
                        range.end
                    } else {
                        arg.value.end
                    },
                    bytes: retained,
                });
            }
            continue;
        }
        let (range, prefix) = if *operand == Operand::Tip && last < range.end {
            if let Some(arg) = arg {
                let (padding, controls) = words.trailer(last)?;
                if !padding.is_empty() {
                    // Move only whitespace. The original controls must stay
                    // after the value, outside the scope of the new text.
                    out.push(Splice {
                        range: arg.start..arg.start,
                        bytes: padding.replace('\t', " "),
                    });
                    out.push(Splice {
                        range: last..range.end,
                        bytes: controls,
                    });
                }
                (arg.value.clone(), String::new())
            } else {
                // Physical line breaks disappear from the instruction.
                // An unterminated skip count consumes the first space as
                // its RTF delimiter, before the field sees a separator.
                let (padding, controls) = words.trailer(last)?;
                let needs_delimiter = controls.ends_with(|c: char| c.is_ascii_digit());
                let separated = padding.bytes().any(|b| !matches!(b, b'\r' | b'\n'));
                let gap = if needs_delimiter && !separated {
                    "  "
                } else {
                    " "
                };
                (range.end..range.end, format!("{gap}{} ", operand.switch()))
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
            source.unicode_skip_at(arg.map_or(range.start, |a| a.value.start))?
        };
        let escaped = super::escape_with_skip(replacement, skip);
        out.push(Splice {
            range,
            bytes: format!("{prefix}\"{escaped}\""),
        });
    }
    Ok(())
}
