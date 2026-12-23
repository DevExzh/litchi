//! Select a control insertion point shared by the text and its paragraph mark.
//! A mark in its own run group still belongs to the surrounding paragraph.

use super::{ControlWord as C, Error, Token, control_name, opens_destination, sets_state};
use std::ops::Range;

#[derive(Default, Clone, Copy)]
pub(super) struct Active {
    pub unsafe_reset: bool,
    pub aligned: bool,
}

impl Active {
    fn update(&mut self, raw: &[u8]) {
        match control_name(raw) {
            b"pard" => *self = Self::default(),
            b"ql" | b"qr" | b"qc" | b"qj" => self.aligned = true,
            b"qd" | b"qt" | b"qk" | b"qnatural" | b"hyphpar" | b"level" | b"collapsed" | b"spv"
            | b"subdocument" => self.unsafe_reset = true,
            _ => {},
        }
    }
}

pub(super) struct Scope {
    pub at: usize,
    pub close: Option<usize>,
    pub active: Active,
}

struct Lead {
    at: usize,
    reset: bool,
    text: bool,
}

/// State at the previous token, including groups spanning multiple paragraphs.
#[derive(Default)]
pub(super) struct History {
    active: Active,
    stack: Vec<Active>,
    offset: usize,
}
impl History {
    pub(super) fn locate(
        &mut self,
        bytes: &[u8],
        tokens: &[Token<'_>],
        spans: &[Range<usize>],
        range: Range<usize>,
    ) -> Result<Scope, Error> {
        let mut groups = Vec::new();
        let mut lead = Lead {
            at: range.start,
            reset: false,
            text: false,
        };
        let mut destination = 0usize;
        let mut mark = None;
        for (token, span) in tokens.iter().zip(spans).skip(self.offset) {
            if span.start >= range.end {
                break;
            }
            self.offset += 1;
            let raw = bytes.get(span.clone()).unwrap_or_default();
            match token {
                Token::OpenBrace => self.stack.push(self.active),
                Token::CloseBrace => self.active = self.stack.pop().unwrap_or_default(),
                Token::Control(word) if sets_state(raw) => {
                    self.active.update(raw);
                    self.active.unsafe_reset |= matches!(word, C::Unknown(..));
                },
                _ => {},
            }
            if span.start < range.start {
                continue;
            }
            if destination != 0 {
                match token {
                    Token::OpenBrace => destination += 1,
                    Token::CloseBrace => destination -= 1,
                    _ => {},
                }
                continue;
            }
            match token {
                Token::OpenBrace => {
                    let after = bytes.get(span.end..).unwrap_or_default();
                    if opens_destination(after)
                        || matches!(
                            control_name(after.trim_ascii_start()),
                            b"listtext" | b"pntext"
                        )
                    {
                        destination = 1;
                    } else {
                        groups.push(lead);
                        lead = Lead {
                            at: span.end,
                            reset: false,
                            text: false,
                        };
                    }
                },
                Token::CloseBrace => {
                    let text = lead.text;
                    lead = groups.pop().unwrap_or(Lead {
                        at: span.end,
                        reset: false,
                        text: false,
                    });
                    lead.text |= text;
                },
                Token::Control(C::Par) => {
                    mark = Some(span.end);
                    break;
                },
                Token::Control(_) if matches!(control_name(raw), b"sect" | b"sectd") => {
                    if !lead.text && groups.is_empty() {
                        lead.at = span.end;
                        continue;
                    }
                    return Err(Error::unsupported_source(
                        "RTF paragraph edit would cross a section break (\\sect or \\sectd)",
                    ));
                },
                Token::Control(word) if sets_state(raw) => {
                    if matches!(word, C::Pard) {
                        lead.reset = true;
                    }
                    if !lead.text {
                        lead.at = span.end;
                    }
                },
                Token::Text(s) if s.is_empty() => {},
                _ => lead.text = true,
            }
        }
        // Skip groups that close immediately after the mark unless they own
        // the entire paragraph or its reset. A group spanning several paragraphs needs an
        // inner scope, even when this mark is the first one in it.
        let mut close = mark.map(|_| range.end);
        if let Some(end) = mark {
            let rest = bytes.get(end..range.end).unwrap_or_default();
            let closings = rest.iter().filter(|&&b| b == b'}').count();
            for _ in 0..closings {
                if lead.reset || (lead.text && groups.iter().all(|g| !g.text)) {
                    close = None;
                    break;
                }
                let Some(parent) = groups.pop() else {
                    close = None;
                    break;
                };
                lead = parent;
            }
        }
        Ok(Scope {
            at: lead.at,
            close,
            active: self.active,
        })
    }
}
