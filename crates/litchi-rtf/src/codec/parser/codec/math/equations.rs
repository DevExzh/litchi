//! Math destinations embedded in the document and in separate text stories.
use super::{ControlWord, Parser, Token, ceiling};
use crate::math::{Equation, ZoneSource};

impl Parser<'_> {
    pub(in super::super) fn is_story_math(&self) -> bool {
        matches!(
            self.tokens.get(self.pos + 1),
            Some(Token::Control(
                ControlWord::MathZoneInline | ControlWord::MathZoneDisplay
            ))
        )
    }

    /// A story has its own text offsets. Keep its equations out of the
    /// writer's body event stream, including those in a shape's text.
    pub(in super::super) fn parse_story_math(&mut self, offset: usize) -> crate::Result<()> {
        self.pos += 1;
        let display = matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(ControlWord::MathZoneDisplay))
        );
        self.read_equation(display, Some(offset))
    }

    pub(super) fn read_equation(
        &mut self,
        display: bool,
        story: Option<usize>,
    ) -> crate::Result<()> {
        let start = self.pos;
        let depth = self.states.len();
        let equations = &mut self.text_provenance.equations;
        ceiling::MATH_ZONE_COUNT.check(equations.len() + 1)?;
        equations.push(Equation::default());
        let zone = match self.decode_zone(display, story.unwrap_or(self.body_text_len)) {
            Ok(zone) => zone,
            Err(error) => {
                if !self.unrecognized_math(&error)
                    || super::super::group_has_protection(self.tokens, start.saturating_sub(1))
                {
                    return Err(error);
                }
                // Only the temporary formatting scopes and the run styles
                // can have changed. Discard both, keeping the whole group
                // inert, including its picture, at the original anchor.
                self.states.truncate(depth);
                self.pos = start;
                let offset = self.token_offset(start.saturating_sub(1));
                self.tolerance.record(
                    crate::leniency::DestinationDefect::UninterpretableDestination,
                    offset,
                );
                if let Some(entry) = self.text_provenance.equations.last_mut() {
                    entry.runs = Vec::new();
                }
                if story.is_some()
                    && self.current_state()?.destination == super::super::Destination::DocumentBody
                {
                    return self.preserve_unknown_destination_in(crate::opaque::Context::Drawing);
                }
                return self.preserve_unknown_destination();
            },
        };
        let source = if story.is_some() {
            ZoneSource::Story(Box::new(zone.into_owned()))
        } else {
            let index = self.math_zones.len();
            self.math_zones.push(zone);
            self.body_story_events
                .push(super::ParsedBodyStoryEvent::Resolved(
                    crate::BodyStoryEvent::MathZone(index),
                ));
            let state = self.current_state()?;
            if state.in_table || state.table_nesting_level >= 2 {
                ZoneSource::Cell(index)
            } else {
                ZoneSource::Body(index)
            }
        };
        if let Some(entry) = self.text_provenance.equations.last_mut() {
            entry.source = source;
        }
        Ok(())
    }

    /// Keep extensions as opaque syntax. Malformed known structures,
    /// protection controls and resource exhaustion remain errors.
    fn unrecognized_math(&self, error: &crate::Error) -> bool {
        match error {
            crate::Error::UnsupportedContent(_) => true,
            crate::Error::MalformedDocument(_) => match self.tokens.get(self.pos) {
                Some(Token::Control(ControlWord::Unknown(..))) => true,
                Some(Token::OpenBrace) => {
                    matches!(self.nested_control_word(), Some(ControlWord::Unknown(..)))
                },
                Some(Token::Control(ControlWord::IgnorableDestination)) => matches!(
                    self.tokens.get(self.pos + 1),
                    Some(Token::Control(ControlWord::Unknown(..)))
                ),
                _ => false,
            },
            _ => false,
        }
    }
}
