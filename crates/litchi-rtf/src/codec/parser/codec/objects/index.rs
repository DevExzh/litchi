//! Source order across the body, tables and separate text stories.
//! Story readers already interpret their own fallback text and pictures.
//! Decode the object itself only on demand, outside those event streams.

use super::super::{ControlWord, Parser, Token, group_end};
use crate::lexer::Lexer;
use crate::model::provenance::object::{Location, Source, Story};
use crate::{EmbeddedObject, Package};

impl Parser<'_> {
    pub(in super::super) fn body_object(&mut self, start: usize, index: usize) {
        if let Some(range) = self.token_bytes(&(start..self.pos)) {
            self.text_provenance.objects.push(Source {
                range,
                location: Location::Body(index),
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
            location: Location::Story(Box::new(story)),
        });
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
