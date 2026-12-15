//! Byte windows consumed by the story parser after Unicode escapes.
//! Keep these out of control discovery and guard the gaps inside a window
//! against insertions that would become fallback characters themselves.

use std::ops::Range;

use super::{ControlWord, Error, Splice, Token};

#[derive(Default)]
pub(super) struct Fallbacks(Vec<Sequence>);

struct Sequence {
    /// First \u control in the run. The fallback begins after the last.
    start: usize,
    fallback: Range<usize>,
    /// Decoded bytes of ordinary text sharing the final fallback token.
    tail: usize,
    /// A skipped control or binary token can still be active in a
    /// restricted destination. Never erase one as literal fallback text.
    has_control: bool,
}

impl Fallbacks {
    pub(super) fn collect(input: &[u8], tokens: &[Token<'_>], spans: &[Range<usize>]) -> Self {
        let mut windows = Vec::new();
        let mut scopes = Vec::new();
        let mut skip = 1usize;
        let mut iter = tokens.iter().zip(spans).peekable();
        while let Some((token, span)) = iter.next() {
            match token {
                Token::OpenBrace => scopes.push(skip),
                Token::CloseBrace => skip = scopes.pop().unwrap_or(1),
                Token::Control(ControlWord::UnicodeSkip(n)) => skip = (*n).max(0) as usize,
                Token::Control(ControlWord::Unicode(_)) if skip != 0 => {
                    // Consecutive code units owe their fallbacks together.
                    // A surrogate pair separated by fallback consumes two
                    // separate windows, even though it produces one scalar.
                    let mut start = span.end;
                    let mut owed = skip;
                    while let Some((Token::Control(ControlWord::Unicode(_)), next)) = iter.peek() {
                        start = next.end;
                        owed = owed.saturating_add(skip);
                        iter.next();
                    }
                    let mut end = start;
                    let mut tail = 0;
                    let mut has_control = false;
                    while owed != 0 {
                        let Some((next, extent)) = iter.peek() else {
                            break;
                        };
                        match next {
                            Token::OpenBrace
                            | Token::CloseBrace
                            | Token::Control(ControlWord::Unicode(_)) => {
                                // The boundary terminates the window. Inserting
                                // a control immediately before it is unsafe.
                                end = extent.start.saturating_add(1);
                                break;
                            },
                            Token::Control(_) | Token::Binary(_) => {
                                has_control = true;
                                owed -= 1;
                            },
                            Token::Text(text) => {
                                // A token may contain ordinary text after the
                                // fallback. Single escaped characters occupy
                                // their whole source token.
                                let count = owed;
                                let mut chars = text.chars();
                                while owed != 0 && chars.next().is_some() {
                                    owed -= 1;
                                }
                                if !chars.as_str().is_empty() {
                                    tail = chars.as_str().len();
                                    // The lexer combines consecutive hex escapes
                                    // into one text token, one scalar per byte.
                                    let raw = input.get((*extent).clone()).unwrap_or_default();
                                    end = if raw.starts_with(br"\'") {
                                        extent.start + count.saturating_mul(4).min(raw.len())
                                    } else {
                                        extent.end.saturating_sub(tail)
                                    };
                                    break;
                                }
                            },
                        }
                        end = extent.end;
                        iter.next();
                    }
                    if end > start {
                        windows.push(Sequence {
                            start: span.start,
                            fallback: start..end,
                            tail,
                            has_control,
                        });
                    }
                },
                _ => {},
            }
        }
        Self(windows)
    }

    fn sequences_at_or_after(&self, offset: usize) -> &[Sequence] {
        let first = self.0.partition_point(|seq| seq.fallback.end <= offset);
        self.0.split_at(first).1
    }

    pub(super) fn skips(&self, offset: usize) -> bool {
        self.sequences_at_or_after(offset)
            .first()
            .is_some_and(|seq| seq.fallback.contains(&offset))
    }

    pub(super) fn visible_text<'a>(&self, span: &Range<usize>, text: &'a str) -> &'a str {
        match self.sequences_at_or_after(span.start).first() {
            Some(seq) if seq.fallback.contains(&span.start) => {
                if span.end > seq.fallback.end {
                    text.get(text.len().saturating_sub(seq.tail)..)
                        .unwrap_or_default()
                } else {
                    ""
                }
            },
            _ => text,
        }
    }

    pub(super) fn guard(&self, splices: &[Splice]) -> Result<(), Error> {
        for splice in splices {
            let range = &splice.range;
            if range.is_empty() && splice.bytes.is_empty() {
                continue;
            }
            for seq in self.sequences_at_or_after(range.start) {
                if seq.start >= range.end {
                    break;
                }
                // A replacement can own several complete Unicode runs. Both
                // endpoints must be outside every escape and its fallback.
                if range.start > seq.start || range.end < seq.fallback.end || seq.has_control {
                    return Err(Error::unsupported_source(
                        "RTF edit splits a Unicode sequence or removes a fallback control",
                    ));
                }
            }
        }
        Ok(())
    }
}

impl super::Source<'_> {
    /// The number of fallback characters to emit in an existing operand.
    pub(super) fn unicode_skip_at(&self, at: usize) -> Result<usize, Error> {
        let mut scopes = Vec::new();
        let mut skip = 1usize;
        for (token, span) in self.tokens.iter().zip(&self.spans) {
            if span.start >= at {
                break;
            }
            match token {
                Token::OpenBrace => scopes.push(skip),
                Token::CloseBrace => skip = scopes.pop().unwrap_or(1),
                Token::Control(ControlWord::UnicodeSkip(n))
                    if !self.fallbacks.skips(span.start) =>
                {
                    skip = (*n).max(0) as usize;
                },
                _ => {},
            }
        }
        if skip > 32 {
            return Err(Error::unsupported_source(
                "Unicode fallback count is too large to author an RTF hyperlink",
            ));
        }
        Ok(skip)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn replacement_must_cover_every_intersected_run() {
        let windows = Fallbacks(vec![
            Sequence {
                start: 2,
                fallback: 7..9,
                tail: 0,
                has_control: false,
            },
            Sequence {
                start: 9,
                fallback: 14..16,
                tail: 0,
                has_control: false,
            },
        ]);
        for (range, allowed) in [
            (0..16, true),
            (2..9, true),
            (9..16, true),
            (7..9, false),
            (7..7, false),
            (2..7, false),
            (2..15, false),
            (8..16, false),
            (9..9, true),
        ] {
            let splice = Splice {
                range: range.clone(),
                bytes: "new".into(),
            };
            assert_eq!(windows.guard(&[splice]).is_ok(), allowed, "{range:?}");
        }
    }
}
