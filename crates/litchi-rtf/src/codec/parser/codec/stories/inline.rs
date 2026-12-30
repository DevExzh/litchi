//! Keep the text of a story separate from picture data and table cells.

use super::{ControlWord as C, Parser, Token, control_symbol_text};
use crate::model::provenance::StoryRun;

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
        let runs = &mut self.text_provenance.story_runs;
        if !line
            && let Some(last) = runs.last_mut()
            && !last.line
            && last.range.end == range.start
            && last.hidden == hidden
        {
            last.range.end = range.end;
            last.chars += chars;
        } else {
            runs.push(StoryRun {
                range,
                chars,
                delimiter,
                hidden,
                line,
                before_table: false,
            });
        }
    }

    pub(super) fn note_run(&mut self, origin: usize, before: usize) {
        // A nested group records its own tokens, including any nested pictures.
        if self.current_note_buffer.len() == before
            || matches!(self.tokens.get(origin), Some(Token::OpenBrace))
        {
            return;
        }
        let line = matches!(
            self.tokens.get(origin),
            Some(Token::Control(C::Par | C::Line))
        );
        let text = self.current_note_buffer.get(before..).unwrap_or_default();
        self.story_run(
            origin,
            std::str::from_utf8(text).map_or(0, |s| s.chars().count()),
            line,
        );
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

    pub(super) fn story_cell_text(&mut self) -> crate::Result<bool> {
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
        let level = self.current_state()?.table_nesting_level;
        self.text_origin = self.pos;
        let text = match self.tokens.get(self.pos) {
            Some(Token::Text(_) | Token::Control(C::Unicode(_))) => {
                let text = self.parse_story_text_run()?;
                self.append_table_text(text.as_bytes(), level)?;
                return Ok(true);
            },
            Some(Token::Control(C::Par)) => {
                self.record_table_paragraph_break(level)?;
                "\n"
            },
            Some(Token::Control(C::Line)) => "\n",
            Some(Token::Control(C::Tab)) => "\t",
            Some(Token::Control(c)) => {
                let Some(text) = control_symbol_text(c) else {
                    return Ok(false);
                };
                text
            },
            _ => return Ok(false),
        };
        self.pos += 1;
        self.append_table_text(text.as_bytes(), level)?;
        Ok(true)
    }
}
