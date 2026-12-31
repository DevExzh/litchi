//! Keep the text of a story separate from picture data and table cells.

use super::table::Destination;
use super::{ControlWord as C, Parser, Token, control_symbol_text};
use crate::model::provenance::StoryRun;

// Keep one copy of the UTF-8 counting loop across header, footer and note parsing.
#[inline(never)]
pub(super) fn character_count(text: &str) -> usize {
    text.chars().count()
}

impl Parser<'_> {
    pub(in crate::codec::parser::codec) fn story_run(
        &mut self,
        origin: usize,
        chars: usize,
        line: bool,
    ) {
        let Some(range) = self.token_bytes(&(origin..self.pos)) else {
            return;
        };
        let previous = origin.checked_sub(1);
        let delimiter = previous.is_some_and(|i| {
            matches!(self.tokens.get(i), Some(Token::Control(_)))
                && self.token_spans.and_then(|s| s.get(i)).is_some_and(|s| {
                    s.end == range.start
                        && self
                            .source
                            .and_then(|b| b.as_bytes().get(s.clone()))
                            .is_some_and(|word| {
                                word.get(1).is_some_and(u8::is_ascii_alphabetic)
                                    && !word.ends_with(b" ")
                            })
                })
        });
        let hidden = self.current_state().is_ok_and(|s| s.formatting.hidden);
        let tracked = self
            .current_state()
            .is_ok_and(|s| s.revision_type.is_some());
        let runs = &mut self.text_provenance.story_runs;
        if !line
            && let Some(last) = runs.last_mut()
            && !last.line
            && last.range.end == range.start
            && last.hidden == hidden
            && last.tracked == tracked
        {
            last.range.end = range.end;
            last.chars += chars;
        } else {
            runs.push(StoryRun {
                range,
                chars,
                delimiter,
                hidden,
                tracked,
                line,
                before_table: false,
            });
        }
    }

    pub(super) fn note_run(&mut self, origin: usize, before: usize) -> crate::Result<()> {
        // A nested group records its own tokens, including any nested pictures.
        if self.current_note_buffer.len() == before
            || matches!(self.tokens.get(origin), Some(Token::OpenBrace))
        {
            return Ok(());
        }
        let line = matches!(
            self.tokens.get(origin),
            Some(Token::Control(C::Par | C::Line))
        );
        let text = self.current_note_buffer.get(before..).unwrap_or_default();
        let text =
            std::str::from_utf8(text).map_err(|e| crate::Error::InvalidUnicode(e.to_string()))?;
        if let Some((i, paragraphs)) = self.text_provenance.note_paragraphs.last_mut()
            && *i == self.notes.len()
        {
            paragraphs.push_str(text);
        }
        if self.text_provenance.search.is_some() {
            let source = self.token_bytes(&(origin..self.pos));
            if let (Some(index), Some(source)) = (&mut self.text_provenance.search, source) {
                index.push(
                    self.tokens,
                    origin..self.pos,
                    source,
                    text,
                    crate::edit::TextLocation::Drawing,
                );
            }
        }
        self.story_run(origin, character_count(text), line);
        Ok(())
    }

    pub(super) fn story_picture(&mut self) -> crate::Result<bool> {
        let mut start = self.pos + 1;
        if matches!(
            self.tokens.get(start),
            Some(Token::Control(C::IgnorableDestination))
        ) {
            start += 1;
        }
        if !matches!(
            self.tokens.get(start),
            Some(Token::Control(
                C::Picture | C::ShapePicture(_) | C::NonShapePicture(_)
            ))
        ) {
            return Ok(false);
        }
        // The isolated story document reads the picture when it is requested.
        self.text_provenance.story_pictures += 1;
        self.text_provenance.flattened_story_paragraphs = true;
        self.skip_group()?;
        Ok(true)
    }

    pub(super) fn story_cell_text(
        &mut self,
        first: &mut Option<super::Formatting>,
        destination: Destination<'_>,
    ) -> crate::Result<bool> {
        if matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(C::Revised(true) | C::Deleted(true)))
        ) && !self.current_state()?.in_table
            && let Some(span) = self.token_spans.and_then(|s| s.get(self.pos))
        {
            // Word still tracks text nested inside a revision even when the
            // inner group clears the flag. Keep a zero-width insertion point
            // outside the revision for a fully tracked paragraph.
            let tokens = if matches!(destination, Destination::Header(..)) {
                &mut self.current_hf_text_tokens
            } else {
                &mut self.current_note_text_tokens
            };
            tokens.get_or_insert(self.pos..self.pos + 1);
            self.text_provenance.story_runs.push(StoryRun {
                range: span.start..span.start,
                chars: 0,
                tracked: true,
                hidden: self.current_state()?.formatting.hidden,
                delimiter: false,
                line: false,
                before_table: false,
            });
        }
        // Without this mark Word puts the preceding text in the first cell.
        if matches!(
            self.tokens.get(self.pos),
            Some(Token::Control(C::TableRowDefaults))
        ) {
            self.text_provenance.story_rows += 1;
            if let Some(last) = self.text_provenance.story_runs.last_mut()
                && last.line
                && (self
                    .current_hf_paragraph_sources
                    .last()
                    .is_some_and(|s| s.terminator == Some(last.range.start))
                    || self.current_hf_type.is_none() && self.current_note_buffer.ends_with(b"\n"))
            {
                last.before_table = true;
            }
        }
        if self.current_row.is_none()
            || !self.current_state()?.in_table
            || self
                .text_provenance
                .table_starts
                .last()
                .is_none_or(|table| table.body.is_some())
        {
            return Ok(false);
        }
        // Cell text remains in the flattened note used by text export. The
        // isolated story owns the editable cells and the outer grid does not.
        let origin = self.pos;
        let decoded;
        let text = match self.tokens.get(self.pos) {
            Some(Token::Text(_) | Token::Control(C::Unicode(_))) => {
                decoded = self.parse_story_text_run()?;
                decoded.as_str()
            },
            Some(Token::Control(c)) => {
                let value = match c {
                    C::Par | C::Line => "\n",
                    C::Tab => "\t",
                    _ => {
                        let Some(value) = control_symbol_text(c) else {
                            return Ok(false);
                        };
                        value
                    },
                };
                self.pos += 1;
                value
            },
            _ => return Ok(false),
        };
        if self.text_provenance.search.is_some() {
            self.search_text(origin, text, crate::edit::TextLocation::Drawing);
        }
        let formatted = !text.is_empty() && text != "\n";
        match destination {
            Destination::Header(cells, buffer, pending) => {
                if formatted {
                    self.text_provenance.mixed_story_formatting |= super::observe_story_formatting(
                        first,
                        self.current_state()?.formatting,
                        &self.mixed_story_baselines,
                        self.token_offset(self.pos),
                    );
                }
                self.current_hf_story_offset += usize::from(*pending) + text.len();
                *pending = false;
                cells.append(self.current_hf_paragraph_sources.len(), buffer, text);
            },
            Destination::Note(fonts) => {
                if formatted {
                    self.note_format(first, fonts)?;
                }
                let index = self.notes.len();
                let notes = &mut self.text_provenance.note_paragraphs;
                if notes.last().is_none_or(|(i, _)| *i != index) {
                    let prefix = std::str::from_utf8(&self.current_note_buffer)
                        .map_err(|e| crate::Error::InvalidUnicode(e.to_string()))?;
                    notes.push((index, prefix.to_owned()));
                }
                super::ceiling::NOTE_TEXT_BYTES
                    .check(self.current_note_buffer.len().saturating_add(text.len()))?;
                self.current_note_buffer.extend_from_slice(text.as_bytes());
            },
        }
        Ok(true)
    }
}
