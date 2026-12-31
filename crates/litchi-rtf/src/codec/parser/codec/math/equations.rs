//! Math destinations embedded in the document and in separate text stories.
use super::{ControlWord, Parser, Token, ceiling};
use crate::math::{Equation, Place, Story, ZoneSource};

impl Parser<'_> {
    pub(super) fn is_math_marker(&self) -> bool {
        self.is_math_comment_marker()
            || matches!(
                self.nested_control_word(),
                Some(ControlWord::BookmarkStart | ControlWord::BookmarkEnd)
            )
    }

    fn is_math_comment_marker(&self) -> bool {
        matches!(
            self.tokens.get(self.pos..self.pos + 3),
            Some([
                Token::OpenBrace,
                Token::Control(ControlWord::IgnorableDestination),
                Token::Control(ControlWord::AnnotationRangeStart | ControlWord::AnnotationRangeEnd)
            ])
        )
    }

    pub(in super::super) fn is_story_math(&self) -> bool {
        matches!(
            self.nested_control_word(),
            Some(ControlWord::MathZoneInline | ControlWord::MathZoneDisplay)
        )
    }

    /// A story has its own text offsets. Keep its equations out of the
    /// writer's body event stream, including those in a shape's text.
    pub(in super::super) fn parse_story_math(
        &mut self,
        offset: usize,
        name: &'static str,
    ) -> crate::Result<()> {
        self.pos += 1;
        self.read_equation(Some((offset, name)))
    }

    pub(in super::super) fn scoped_math(
        &mut self,
        offset: usize,
        name: &'static str,
        deleted: bool,
    ) -> crate::Result<()> {
        let saved = self.current_state()?.revision_type;
        if deleted {
            self.current_state_mut()?.revision_type = Some(crate::RevisionType::Deletion);
        }
        self.parse_story_math(offset, name)?;
        self.current_state_mut()?.revision_type = saved;
        Ok(())
    }

    pub(super) fn read_equation(
        &mut self,
        story: Option<(usize, &'static str)>,
    ) -> crate::Result<()> {
        let start = self.pos;
        // A math group may contain destinations we intentionally skip,
        // including the fallback picture. Never hide protection in them.
        let end = super::super::group_end(self.tokens, start.saturating_sub(1));
        if super::super::group_has_protection(self.tokens, start, end) {
            return Err(crate::Error::MalformedDocument(
                "RTF protection controls cannot occur inside an equation".into(),
            ));
        }
        // A comment can start inside a math run and end outside the
        // equation. Resolve the markers even if the formula stays opaque.
        if story.is_none() {
            while self.pos < end {
                if self.is_math_comment_marker() {
                    self.pos += 1;
                    let first = matches!(
                        self.tokens.get(self.pos + 1),
                        Some(Token::Control(ControlWord::AnnotationRangeStart))
                    );
                    self.parse_annotation_range_marker(first)?;
                } else {
                    self.pos += 1;
                }
            }
            self.pos = start;
        }
        let state = self.current_state()?;
        let place = if let Some((_, name)) = story {
            Place::Story(name)
        } else if state.in_table || state.table_nesting_level >= 2 {
            Place::Cell(
                (
                    self.tables.len(),
                    self.current_table.as_ref().map_or(0, |t| t.row_count()),
                    self.current_row.as_ref().map_or(0, |r| r.cell_count()),
                ),
                state.table_nesting_level >= 2,
            )
        } else {
            Place::Body(self.body_paragraph_breaks)
        };
        // Body events use main-story positions, even for a cell. Capture
        // the local position before any later text or field is appended.
        let anchor = match place {
            Place::Cell((t, r, c), false) => Some((
                Story::Cell(t, r, c),
                self.current_cell_text.len(),
                self.current_cell_story_events.len(),
            )),
            Place::Story("note") => Some((
                Story::Note(self.notes.len()),
                self.current_note_buffer.len(),
                self.current_note_story_events.len(),
            )),
            Place::Story("header" | "footer") => {
                let section = self
                    .sections
                    .len()
                    .saturating_sub(usize::from(self.section_properties_active));
                let slot = self
                    .sections
                    .get(section)
                    .map_or(0, |s| s.headers_footers.len());
                Some((
                    Story::HeaderFooter(section, slot),
                    story.map_or(0, |v| v.0),
                    self.current_hf_story_events.len(),
                ))
            },
            _ => None,
        };
        let font = state.formatting.font_ref;
        let base_size = self.current_state()?.formatting.font_size.get();
        let depth = self.states.len();
        let range = self.token_offset(start.saturating_sub(1))
            ..self.token_offset(end.saturating_sub(1)) + 1;
        let equations = &mut self.text_provenance.equations;
        ceiling::MATH_ZONE_COUNT
            .check(equations.len() + self.text_provenance.deleted_equations + 1)?;
        equations.push(Equation {
            base_size,
            place,
            range,
            anchor,
            source: ZoneSource::Opaque,
            has_deletion: false,
            runs: Vec::new(),
        });
        if matches!(
            self.tokens.get(start),
            Some(Token::Control(ControlWord::IgnorableDestination))
        ) {
            self.pos += 1;
        }
        let display = matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(ControlWord::MathZoneDisplay))
        );
        let text_before = self.math_text_bytes;
        let zone = match self.decode_zone(display, story.map_or(self.body_text_len, |(at, _)| at)) {
            Ok(zone) => Some(zone),
            Err(
                crate::Error::MalformedDocument(_)
                | crate::Error::UnsupportedContent(_)
                | crate::Error::UnsupportedCodePage(_)
                | crate::Error::InvalidUnicode(_),
            ) => {
                // Only the temporary formatting scopes and the run styles
                // can have changed. Discard both, keeping the whole group
                // inert, including its picture, at the original anchor.
                self.math_text_bytes = text_before;
                self.states.truncate(depth);
                self.current_state_mut()?.formatting.font_ref = font;
                let offset = self.token_offset(start.saturating_sub(1));
                self.tolerance.record(
                    crate::leniency::DestinationDefect::UninterpretableDestination,
                    offset,
                );
                None
            },
            Err(error) => return Err(error),
        };
        // Deleted runs are retained in the source, never projected as current
        // math. Keep their physical destinations in the count limit.
        if self.current_state()?.revision_type == Some(crate::RevisionType::Deletion)
            || self.text_provenance.equations.last().is_some_and(|e| {
                // Unknown trailing controls cannot restore a deleted run.
                // If any unparsed content remains, keep the error visible.
                e.has_deletion
                    && e.runs.is_empty()
                    && (zone.is_some()
                        || self.tokens.get(self.pos..end).is_some_and(|tail| {
                            tail.iter().all(|t| {
                                matches!(
                                    t,
                                    Token::Control(ControlWord::Unknown(..)) | Token::CloseBrace
                                )
                            })
                        }))
            })
        {
            self.text_provenance.equations.pop();
            self.text_provenance.deleted_equations += 1;
            self.pos = start;
            return self.preserve_unknown_destination();
        }
        let Some(zone) = zone else {
            self.pos = start;
            if let Some(entry) = self.text_provenance.equations.last_mut() {
                entry.runs = Vec::new();
            }
            if story.is_some()
                && self.current_state()?.destination == super::super::Destination::DocumentBody
            {
                return self.preserve_unknown_destination_in(crate::opaque::Context::Drawing);
            }
            return self.preserve_unknown_destination();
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
}
