//! Byte windows consumed by the story parser after Unicode escapes.
//! Keep these out of control discovery and guard the gaps inside a window
//! against insertions that would become fallback characters themselves.

use std::ops::Range;

use super::{ControlWord, Error, Splice, Token};

#[derive(Default)]
pub(super) struct Fallbacks(Vec<Range<usize>>);

impl Fallbacks {
    pub(super) fn collect(tokens: &[Token<'_>], spans: &[Range<usize>]) -> Self {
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
                            Token::Control(_) | Token::Binary(_) => owed -= 1,
                            Token::Text(text) => {
                                // A token may contain ordinary text after the
                                // fallback. Single escaped characters occupy
                                // their whole source token.
                                let mut chars = text.chars();
                                while owed != 0 && chars.next().is_some() {
                                    owed -= 1;
                                }
                                if !chars.as_str().is_empty() {
                                    end = extent.end.saturating_sub(chars.as_str().len());
                                    break;
                                }
                            },
                        }
                        end = extent.end;
                        iter.next();
                    }
                    if end > start {
                        windows.push(start..end);
                    }
                },
                _ => {},
            }
        }
        Self(windows)
    }

    fn at_or_after(&self, offset: usize) -> Option<&Range<usize>> {
        self.0
            .get(self.0.partition_point(|span| span.end <= offset))
    }

    pub(super) fn skips(&self, offset: usize) -> bool {
        self.at_or_after(offset)
            .is_some_and(|span| span.start <= offset)
    }

    pub(super) fn guard(&self, splices: &[Splice]) -> Result<(), Error> {
        for splice in splices {
            let range = &splice.range;
            if let Some(window) = self.at_or_after(range.start)
                && (range.end > window.start
                    || (range.is_empty()
                        && !splice.bytes.is_empty()
                        && range.start == window.start))
            {
                return Err(Error::unsupported_source(
                    "RTF edit intersects a Unicode fallback",
                ));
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
