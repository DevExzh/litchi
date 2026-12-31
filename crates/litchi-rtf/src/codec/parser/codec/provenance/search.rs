//! Record the exact source of each searchable destination while decoding it.

use super::super::{ControlWord as C, Parser, Token};
use crate::model::provenance::search::{Capture, Span, TextLocation};
use std::ops::Range;

impl Parser<'_> {
    pub(crate) fn with_search(mut self, enabled: bool) -> Self {
        if enabled {
            self.text_provenance.search = Some(Box::default());
        }
        self
    }

    pub(in crate::codec::parser::codec) fn search_start(&mut self) -> usize {
        self.text_provenance.search.as_mut().map_or(0, |s| {
            s.group += 1;
            s.spans.len()
        })
    }

    pub(in crate::codec::parser::codec) fn search_owner(
        &mut self,
        first: usize,
        owner: TextLocation,
    ) {
        if let Some(search) = &mut self.text_provenance.search {
            for span in search.spans.iter_mut().skip(first) {
                span.location = owner;
            }
            search.group += 1;
        }
    }

    // A shape result can contain the same text in a legacy text box. Bind
    // the copies inside this shape only, before returning to its parent.
    pub(in crate::codec::parser::codec) fn search_result(&mut self, first: usize, result: usize) {
        let Some(index) = &mut self.text_provenance.search else {
            return;
        };
        let Some(copy) = index.spans.get(result) else {
            return;
        };
        let Some(primary) = index.spans.get(first..result) else {
            return;
        };
        let start = primary.first().map_or(copy.text.start, |s| s.text.start);
        let end = copy.text.start;
        let mut fallback = index.spans.iter().skip(result).peekable();
        for source in primary {
            let offset = source.text.start - start;
            while fallback.peek().is_some_and(|s| s.text.start - end < offset) {
                fallback.next();
            }
            let range = fallback.peek().filter(|s| {
                s.text.start - end == offset
                    && index.text.get(s.text.clone()) == index.text.get(source.text.clone())
            });
            index
                .copies
                .push((source.source.start, range.map(|s| s.source.clone())));
        }
        index.spans.truncate(result);
        index.text.truncate(end);
    }

    pub(in crate::codec::parser::codec) fn search_cell(
        &mut self,
        level: u8,
        text: &[u8],
    ) -> crate::Result<()> {
        if self.current_state()?.revision_type == Some(crate::RevisionType::Deletion) {
            return Ok(());
        }
        let key = self.search_cell_key();
        let position = (level == 1).then(|| {
            (
                self.current_cell_paragraphs.len(),
                self.text_provenance.grid_mut().current_run(),
            )
        });
        let text =
            std::str::from_utf8(text).map_err(|_| super::super::parser_classification_error())?;
        self.search_text(self.text_origin, text, TextLocation::Cell(key, position));
        Ok(())
    }

    pub(in crate::codec::parser::codec) fn search_cell_key(&self) -> (usize, usize, usize) {
        (
            self.tables.len(),
            self.current_table.as_ref().map_or(0, |t| t.row_count()),
            self.current_row.as_ref().map_or(0, |r| r.cell_count()),
        )
    }

    pub(in crate::codec::parser::codec) fn search_text(
        &mut self,
        origin: usize,
        text: &str,
        location: TextLocation,
    ) {
        if text.is_empty()
            || self.text_provenance.search.is_none()
            || !self.field_drawing_captures.is_empty()
        {
            return;
        }
        let Some(source) = self.token_bytes(&(origin..self.pos)) else {
            return;
        };
        let Some(search) = &mut self.text_provenance.search else {
            return;
        };
        search.push(self.tokens, origin..self.pos, source, text, location);
    }
}

impl Capture {
    pub(in crate::codec::parser::codec) fn push(
        &mut self,
        tokens: &[Token<'_>],
        span: Range<usize>,
        source: Range<usize>,
        text: &str,
        location: TextLocation,
    ) {
        // Drawing text and story cells need the same revision boundaries as
        // ordinary text even when the model stores them as plain strings.
        for token in tokens.get(self.next..span.start).unwrap_or_default() {
            match token {
                Token::OpenBrace => self.groups.push((self.deleted, self.revised)),
                Token::CloseBrace => {
                    (self.deleted, self.revised) = self.groups.pop().unwrap_or_default()
                },
                Token::Control(C::Deleted(value)) => self.deleted = *value,
                Token::Control(C::Revised(value)) => self.revised = *value,
                Token::Control(
                    C::Par
                    | C::Line
                    | C::TableCell
                    | C::TableRow
                    | C::NestedTableCell(_)
                    | C::TableNestingLevel(_)
                    | C::Field
                    | C::Picture
                    | C::Object
                    | C::Shape(_)
                    | C::ShapeText(_)
                    | C::LegacyTextBoxText,
                ) => self.group += 1,
                _ => {},
            }
        }
        self.next = span.end;
        if text == "\n" || self.deleted {
            self.group += 1;
            return;
        }
        let start = self.text.len();
        self.text.push_str(text);
        self.spans.push(Span {
            source,
            text: start..self.text.len(),
            group: self.group,
            revised: self.revised,
            location,
        });
    }
}
