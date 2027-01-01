//! Source order across the body, tables and separate text stories.
//! Story readers already interpret their own fallback text and pictures.
//! Decode the object itself only on demand, outside those event streams.

use super::super::{ControlWord, Parser, Token, group_end};
use crate::lexer::Lexer;
use crate::model::provenance::object::{Location, Source, Story};
use crate::{EmbeddedObject, Package};

impl Parser<'_> {
    // Earlier readers accepted arbitrarily many opaque story objects.
    // Bound the new index without changing ordinary reads of those files.
    fn object_slot(&mut self) -> bool {
        let index = &mut self.text_provenance;
        if index.objects.len() >= super::super::MAX_OBJECTS {
            index.object_overflow = true;
            return false;
        }
        true
    }

    pub(in super::super) fn body_object(
        &mut self,
        start: usize,
        index: usize,
        before: (usize, usize),
    ) {
        if self.object_slot()
            && let Some(range) = self.token_bytes(&(start..self.pos))
        {
            self.text_provenance.objects.push(Source {
                range,
                copy: None,
                location: Location::Body {
                    index,
                    opaque: self.opaque_nodes.len() - before.0,
                    markers: self.unknown_syntax_markers - before.1,
                },
            });
        }
    }

    pub(in super::super) fn story_object(&mut self, start: usize) {
        if !matches!(
            self.tokens.get(start + 1),
            Some(Token::Control(ControlWord::Object))
        ) || self
            .text_provenance
            .objects
            .last()
            .is_some_and(|o| o.range.end > self.token_offset(start))
            || !self.object_slot()
        {
            return;
        }
        let Some(range) = self.token_bytes(&(start..group_end(self.tokens, start))) else {
            return;
        };
        let Some(state) = self.states.last() else {
            return;
        };
        let story = Story {
            encoding: state.encoding,
            skip: state.unicode_skip,
            bytes: range.clone(),
            decompressed: None,
            object: Default::default(),
        };
        self.text_provenance.objects.push(Source {
            range,
            copy: None,
            location: Location::Story(Box::new(story)),
        });
    }

    /// Word stores a text box twice. `first` and `fallback` are the object
    /// counts before the box and before its older copy. List each object once.
    pub(in super::super) fn pair_objects(&mut self, first: usize, fallback: usize) {
        let objects = &mut self.text_provenance.objects;
        if objects.len() == fallback || objects.len() - fallback != fallback - first {
            return;
        }
        let (boxed, copies) = objects.split_at_mut(fallback);
        for (object, copy) in boxed.iter_mut().skip(first).zip(copies) {
            object.copy = Some(std::mem::take(&mut copy.range));
        }
        objects.truncate(fallback);
    }

    /// Comments and generated labels have no object event. Keep the whole
    /// group separately so neither metadata nor previews become story text.
    pub(in super::super) fn take_story_object(&mut self, hidden: bool) -> crate::Result<bool> {
        if !matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(ControlWord::Object))
        ) {
            return Ok(false);
        }
        if matches!(self.tokens.get(self.pos+2),Some(Token::Text(t)) if !t.trim_ascii().is_empty())
        {
            return Err(crate::Error::MalformedDocument(
                "unexpected text after an RTF object control".into(),
            ));
        }
        self.mark_unknown_syntax()?;
        if !hidden {
            self.story_object(self.pos);
        }
        self.skip_group()?;
        Ok(true)
    }

    /// Enter just the result group of a field's object. Return the point
    /// at which to resume the enclosing field after reading the result.
    pub(in super::super) fn enter_object_result(
        &mut self,
    ) -> crate::Result<Option<(usize, usize)>> {
        let end = group_end(self.tokens, self.pos);
        self.mark_unknown_syntax()?;
        self.pos += 2;
        while self.pos < end {
            if matches!(self.tokens.get(self.pos), Some(Token::OpenBrace)) {
                let next = group_end(self.tokens, self.pos);
                if matches!(
                    self.tokens.get(self.pos + 1),
                    Some(Token::Control(ControlWord::Result))
                ) {
                    return Ok(Some((next, end)));
                }
                self.pos = next;
            } else {
                self.pos += 1;
            }
        }
        Ok(None)
    }

    /// Word marks both the object run and its preview. When keeping the
    /// object, clear matching marks in the result as well. Never inspect
    /// payloads or private destinations as revision controls.
    pub(in super::super) fn track_object(&mut self, start: usize, kind: crate::RevisionType) {
        use crate::review::changes::Role;
        use ControlWord as C;

        let Some(owner) = self.states.last().and_then(|s| s.change) else {
            return;
        };
        let owner = Some(owner.get() as usize - 1);
        let deleted = kind == crate::RevisionType::Deletion;
        let mut from = start;
        let mut i = start + 2;
        let mut result_end = 0;
        while i < self.pos {
            match self.tokens.get(i) {
                Some(Token::OpenBrace) => match self.tokens.get(i + 1) {
                    Some(Token::Control(C::Result)) if i >= result_end => {
                        result_end = group_end(self.tokens, i);
                    },
                    Some(Token::Control(C::IgnorableDestination | C::Picture | C::Object)) => {
                        i = group_end(self.tokens, i);
                        continue;
                    },
                    _ if i >= result_end => {
                        i = group_end(self.tokens, i);
                        continue;
                    },
                    _ => {},
                },
                Some(Token::Control(word)) if i < result_end => {
                    let mark = if deleted {
                        matches!(
                            word,
                            C::Deleted(_) | C::DeletedRevisionAuthor(_) | C::DeletedRevisionDate(_)
                        )
                    } else {
                        matches!(
                            word,
                            C::Revised(_) | C::RevisionAuthor(_) | C::RevisionDate(_)
                        )
                    };
                    if mark {
                        self.change_part(owner, from..i, Role::Text);
                        self.change_part(owner, i..i + 1, Role::Mark);
                        from = i + 1;
                    }
                },
                _ => {},
            }
            i += 1;
        }
        self.change_part(owner, from..self.pos, Role::Text);
        if let Some(t) = &mut self.text_provenance.tracking {
            t.last_object = start;
        }
    }

    pub(crate) fn read_story_object(
        package: &Package,
        story: &Story,
    ) -> crate::Result<EmbeddedObject<'static>> {
        let bytes = story
            .decompressed
            .as_deref()
            .or_else(|| package.source_bytes()?.get(story.bytes.clone()))
            .ok_or(crate::Error::UnexpectedEof)?;
        let arena = bumpalo::Bump::new();
        let input = crate::raw::Tree::decode_latin1_transport(bytes)?;
        let limits = package.source_limits();
        let mut lexer = Lexer::new_with_limits(&input, &arena, limits)
            .with_latin1_transport(bytes)
            .for_document(package.open_options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let mut parser = Parser::new_with_source(&tokens, &spans, &input, &arena, limits);
        let state = parser.current_state_mut()?;
        state.encoding = story.encoding;
        state.unicode_skip = story.skip;
        parser.pos = 1;
        parser.parse_object_destination(false)
    }
}
