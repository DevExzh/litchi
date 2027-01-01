//! Fields, drawings and equations have their own decoders. Follow their
//! formatting groups with the same run tracker as ordinary story text.
use super::super::group_end;
use super::{C, Parser, Role, Token};
use std::num::NonZeroU32;

#[derive(Clone, Copy)]
enum Content {
    Container,
    Instruction,
    Text,
}

#[derive(Default)]
struct Field {
    open: usize,
    depth: usize,
    owner: Option<NonZeroU32>,
    started: bool,
    shape: bool,
}

/// The end of a group without any control that starts or binds a change.
fn unmarked_group(tokens: &[Token<'_>], start: usize) -> Option<usize> {
    let mut depth = 0_usize;
    for (i, token) in tokens.iter().enumerate().skip(start) {
        match token {
            Token::OpenBrace => depth += 1,
            Token::CloseBrace => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return Some(i + 1);
                }
            },
            Token::Control(
                C::Revised(_)
                | C::Deleted(_)
                | C::MoveFromStart
                | C::MoveToStart
                | C::MoveFromEnd
                | C::MoveToEnd
                | C::Unknown("crauth" | "oldpprops", _),
            ) => return None,
            _ => {},
        }
    }
    None
}

impl Parser<'_> {
    pub(in super::super) fn embedded_changes(&mut self, start: usize) {
        let Some(tracking) = &mut self.text_provenance.tracking else {
            return;
        };
        if start < tracking.embedded_end
            || tracking.error.is_some()
            || !matches!(self.tokens.get(start), Some(Token::OpenBrace))
        {
            return;
        }
        let unmarked = self.states.last().is_some_and(|s| s.change.is_none());
        if unmarked && let Some(end) = unmarked_group(self.tokens, start) {
            tracking.embedded_end = end;
            return;
        }
        let first = tracking.changes.len();
        let saved = self.pos;
        let Some(state) = self.states.last_mut() else {
            return;
        };
        let owner = state.change.take();
        let mut skip = state.unicode_skip;
        let mut font = state.formatting.font_ref;
        let mut stack = Vec::new();
        let mut content = Content::Container;
        let mut fields: Vec<Field> = Vec::new();
        let mut primary = None;
        self.pos = start;
        // Word drops a simple empty equation, including its cached picture.
        // A fraction or another structure still has meaning with empty slots.
        let mut simple = matches!(self.nested_control_word(), Some(C::MathZoneInline));
        while let Some(token) = self.tokens.get(self.pos) {
            let at = self.pos;
            match token {
                Token::OpenBrace => {
                    let word = self.nested_control_word();
                    if simple && word.as_ref().and_then(Self::math_structure_kind).is_some() {
                        simple = false;
                    }
                    let starred = matches!(
                        self.tokens.get(at + 1),
                        Some(Token::Control(C::IgnorableDestination))
                    );
                    let next = match word {
                        Some(
                            C::Field | C::Shape(_) | C::ShapeInstance | C::LegacyDrawingObject,
                        ) => Content::Container,
                        Some(C::FieldInstruction) => Content::Instruction,
                        Some(
                            C::FieldResult
                            | C::ShapeText(_)
                            | C::LegacyTextBoxText
                            | C::MathZoneInline
                            | C::MathZoneDisplay,
                        ) => Content::Text,
                        Some(C::ShapeResult(_)) => {
                            self.pos = group_end(self.tokens, at);
                            if let Some(from) = primary {
                                self.mirror_text_box(from, at);
                            }
                            continue;
                        },
                        Some(
                            C::Picture | C::Object | C::MathZonePictureFallback | C::ShapeProperty,
                        ) => {
                            self.pos = group_end(self.tokens, at);
                            continue;
                        },
                        _ if starred => {
                            simple = false;
                            self.pos = group_end(self.tokens, at);
                            self.tracked_destination(at);
                            continue;
                        },
                        _ => content,
                    };
                    let shape = matches!(word, Some(C::Shape(_)));
                    if shape && fields.last().is_some_and(|f| f.shape) {
                        // Word retains the drawing on both decisions when the
                        // revision marks only the SHAPE field's result.
                        self.change_part(self.owner(), at..at + 1, Role::Drawing);
                    }
                    let Some(state) = self.states.last_mut() else {
                        break;
                    };
                    stack.push((content, state.change, skip, font, shape.then_some(primary)));
                    if shape {
                        primary = None;
                        state.change = None;
                    }
                    content = next;
                    if matches!(word, Some(C::Field)) {
                        fields.push(Field {
                            open: at,
                            depth: stack.len(),
                            ..Field::default()
                        });
                    }
                    if matches!(word, Some(C::FieldResult)) {
                        state.change = fields.last().and_then(|f| f.owner);
                    }
                    if matches!(word, Some(C::ShapeText(_))) {
                        primary = Some(at + 2);
                    }
                    self.pos += 1;
                },
                Token::CloseBrace => {
                    if fields.last().is_some_and(|f| f.depth == stack.len())
                        && let Some(Field {
                            open,
                            owner: Some(index),
                            ..
                        }) = fields.pop()
                    {
                        self.change_part(
                            Some(index.get() as usize - 1),
                            open..at + 1,
                            Role::Container,
                        );
                    }
                    let Some((previous, change, uc, f, saved_primary)) = stack.pop() else {
                        break;
                    };
                    if let Some(state) = self.states.last_mut() {
                        state.change = change;
                    }
                    if let Some(saved) = saved_primary {
                        primary = saved;
                    }
                    (content, skip, font) = (previous, uc, f);
                    self.pos += 1;
                    if stack.is_empty() {
                        break;
                    }
                },
                Token::Control(C::UnicodeSkip(n)) => {
                    skip = *n;
                    self.pos += 1;
                },
                Token::Control(C::FontNumber(n)) => {
                    font = (*n).try_into().unwrap_or(font);
                    self.pos += 1;
                },
                _ if matches!(content, Content::Container)
                    || matches!(content, Content::Instruction)
                        && fields.last().is_some_and(|f| f.started) =>
                {
                    self.pos += 1
                },
                Token::Text(_) | Token::Control(C::Unicode(_)) => {
                    if matches!(content, Content::Instruction) {
                        // Word tracks the field itself at its first instruction
                        // character. Its result repeats the same revision.
                        if !matches!(token, Token::Text(t) if t.trim_ascii().is_empty()) {
                            if let Some(field) = fields.last_mut() {
                                field.started = true;
                                field.owner = self.states.last().and_then(|s| s.change);
                                field.shape = matches!(token, Token::Text(t) if t.split_ascii_whitespace().next().is_some_and(|s| s.eq_ignore_ascii_case("SHAPE")));
                            }
                            content = Content::Container;
                        }
                        self.pos += 1;
                        continue;
                    }
                    if self.owner().is_none() {
                        simple &= matches!(token,Token::Text(t) if t.is_empty());
                        self.pos += 1;
                        continue;
                    }
                    if let Token::Text(text) = token
                        && text.is_ascii()
                    {
                        self.pos += 1;
                        self.story_text(at, self.pos, text);
                        continue;
                    }
                    let decoded = match token {
                        Token::Text(t) => {
                            self.pos += 1;
                            self.current_state()
                                .and_then(|state| {
                                    self.effective_text_encoding_for(font, state.encoding)
                                })
                                .and_then(|enc| self.decode_transport_text_with_encoding(t, enc))
                        },
                        Token::Control(C::Unicode(n)) => {
                            self.parse_destination_unicode(*n, skip.max(0))
                        },
                        _ => break,
                    };
                    match decoded {
                        Ok(text) => self.story_text(at, self.pos, &text),
                        Err(error) => {
                            if let Some(t) = &mut self.text_provenance.tracking {
                                t.error = Some(error);
                            }
                            break;
                        },
                    }
                },
                Token::Control(c) => {
                    if simple && self.owner().is_none() && super::control_symbol_text(c).is_some() {
                        simple = false;
                    }
                    if self.owner().is_some() && matches!(content, Content::Text) {
                        self.story_symbol();
                    }
                    self.pos += 1;
                    self.change_control(c);
                },
                Token::Binary(_) => self.pos += 1,
            }
        }
        if let Some(t) = &mut self.text_provenance.tracking {
            t.embedded_end = self.pos;
            for change in t.changes.iter_mut().skip(first) {
                change.embedded = true;
            }
            if simple
                && t.changes.len() == first + 1
                && t.changes.last().is_some_and(|c| !c.text.is_empty())
            {
                self.change_part(Some(first), start..self.pos, Role::Container);
            }
        }
        self.pos = saved;
        if let Some(state) = self.states.last_mut() {
            state.change = owner;
        }
    }

    // Word repeats the shape text in a legacy drawing. Map the exact source
    // offsets only when both stories agree apart from physical line wrapping.
    fn mirror_text_box(&mut self, first: usize, result: usize) {
        let Some(copy) = (result..self.pos).find(|&i| {
            matches!(
                self.tokens.get(i),
                Some(Token::Control(C::LegacyTextBoxText))
            )
        }) else {
            return;
        };
        let Some(source) = self.source.map(str::as_bytes) else {
            return;
        };
        let Some(a) = self.token_bytes(&(first..group_end(self.tokens, first.saturating_sub(2))))
        else {
            return;
        };
        let Some(b) = self.token_bytes(&(copy + 1..group_end(self.tokens, copy.saturating_sub(1))))
        else {
            return;
        };
        let Some(t) = &mut self.text_provenance.tracking else {
            return;
        };
        let mut left = a
            .clone()
            .filter(|&i| !matches!(source.get(i), Some(b'\r' | b'\n')));
        let mut right = b.filter(|&i| !matches!(source.get(i), Some(b'\r' | b'\n')));
        let equal = left
            .clone()
            .map(|i| source.get(i))
            .eq(right.clone().map(|i| source.get(i)));
        let first = t.parts.partition_point(|p| p.bytes.start < a.start);
        let count = t.parts.get(first..).map_or(0, |parts| {
            parts
                .iter()
                .take_while(|p| a.contains(&p.bytes.start))
                .count()
        });
        let parts = first..first + count;
        if !equal {
            for part in t.parts.get(parts).unwrap_or_default() {
                if let Some(c) = t.changes.get_mut(part.owner as usize) {
                    c.different_copy = true;
                }
            }
            return;
        }
        // A part can begin or end at a line break that the copy wraps
        // elsewhere, and a tracked field follows the parts inside it.
        let mut ends: Vec<_> = t
            .parts
            .get(parts.clone())
            .unwrap_or_default()
            .iter()
            .flat_map(|p| [p.bytes.start, p.bytes.end])
            .collect();
        ends.sort_unstable();
        ends.dedup();
        let mut pairs = left.by_ref().zip(right.by_ref()).peekable();
        let mut before = None;
        let copies: Vec<_> = ends
            .into_iter()
            .map(|end| {
                while let Some((_, r)) = pairs.next_if(|&(l, _)| l < end) {
                    before = Some(r + 1);
                }
                (end, pairs.peek().map(|&(_, r)| r), before)
            })
            .collect();
        let copy = |at: usize| {
            let i = copies.binary_search_by_key(&at, |c| c.0).ok()?;
            copies.get(i)
        };
        for i in parts {
            let Some(mut part) = t.parts.get(i).cloned() else {
                break;
            };
            let Some((start, end)) = copy(part.bytes.start)
                .and_then(|c| c.1)
                .zip(copy(part.bytes.end).and_then(|c| c.2))
                .filter(|(start, end)| start < end)
            else {
                continue;
            };
            part.bytes = start..end;
            t.parts.push(part);
        }
    }
}
