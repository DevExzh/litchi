//! Source provenance capture for destination text stories.

mod search;

use std::ops::Range;

use super::Parser;
use crate::lexer::{ControlWord, Token};
use crate::model::provenance::StorySource;

/// Extend an optional token range so it covers `origin..end`.
pub(super) fn extend(range: &mut Option<Range<usize>>, origin: usize, end: usize) {
    let start = origin.min(end);
    match range {
        Some(current) => {
            current.start = current.start.min(start);
            current.end = current.end.max(end);
        },
        None => *range = Some(start..end),
    }
}

impl Parser<'_> {
    /// Translate a token range into the source byte range it covers.
    pub(super) fn token_bytes(&self, tokens: &Range<usize>) -> Option<Range<usize>> {
        if tokens.start >= tokens.end {
            return None;
        }
        let spans = self.token_spans?;
        let first = spans.get(tokens.start)?;
        let last = spans.get(tokens.end.checked_sub(1)?)?;
        (first.start <= last.end).then_some(first.start..last.end)
    }

    /// Source byte offset where the token at `index` begins.
    fn token_start(&self, index: usize) -> Option<usize> {
        self.token_spans?.get(index).map(|span| span.start)
    }

    /// Record that the text appended to the active top-level table cell came
    /// from the tokens dispatched since [`Parser::text_origin`].
    pub(super) fn observe_cell_text(&mut self) {
        extend(
            &mut self.current_cell_text_tokens,
            self.text_origin,
            self.pos,
        );
    }

    /// Record the source of the top-level cell about to be added to the row.
    pub(super) fn record_cell_source(&mut self, table: usize, row: usize, cell: usize) {
        let text = self
            .current_cell_text_tokens
            .take()
            .and_then(|tokens| self.token_bytes(&tokens));
        // `\cell` and `\row` are dispatched after the parser advanced past
        // them; the implicit cell finalized by other boundaries has no
        // trustworthy terminator.
        let terminator = self.pos.checked_sub(1).and_then(|index| {
            matches!(
                self.tokens.get(index),
                Some(Token::Control(
                    ControlWord::TableCell | ControlWord::TableRow
                ))
            )
            .then(|| self.token_start(index))
            .flatten()
        });
        if self.cell_edits {
            self.cell_boundary(Edge::Mark);
        }
        self.text_provenance
            .push_cell((table, row, cell), StorySource { text, terminator });
    }

    /// Record that header/footer paragraph text came from `origin..pos`.
    pub(super) fn observe_header_footer_text(&mut self, origin: usize, chars: usize, text: &str) {
        if self.text_provenance.search.is_some() {
            self.search_text(origin, text, crate::edit::TextLocation::Drawing);
        }
        self.story_run(origin, chars, false);
        extend(&mut self.current_hf_text_tokens, origin, self.pos);
    }

    /// Close the active header/footer paragraph's provenance; `terminator`
    /// is the token index of the paragraph mark or closing brace.
    pub(super) fn close_header_footer_paragraph_source(&mut self, terminator: Option<usize>) {
        let text = self
            .current_hf_text_tokens
            .take()
            .and_then(|tokens| self.token_bytes(&tokens));
        let terminator = terminator.and_then(|index| self.token_start(index));
        self.current_hf_paragraph_sources
            .push(StorySource { text, terminator });
    }

    /// Publish the active header/footer story's paragraph provenance under
    /// its final section and story position.
    pub(super) fn record_header_footer_sources(
        &mut self,
        section: usize,
        story: usize,
        paragraphs: usize,
    ) {
        let mut sources = std::mem::take(&mut self.current_hf_paragraph_sources);
        sources.resize(paragraphs, StorySource::default());
        for (paragraph, source) in sources.into_iter().enumerate() {
            self.text_provenance
                .push_header_footer_paragraph((section, story, paragraph), source);
        }
        self.current_hf_text_tokens = None;
    }

    /// Record that note body text came from `origin..pos`.
    pub(super) fn observe_note_text(&mut self, origin: usize) {
        if !self.text_provenance.flattened_story_paragraphs
            && self
                .current_state()
                .is_ok_and(|s| s.paragraph != Default::default())
        {
            self.text_provenance.flattened_story_paragraphs = true;
        }
        extend(&mut self.current_note_text_tokens, origin, self.pos);
    }

    /// Record the source of the note about to be appended; `terminator` is
    /// the token index of the note's closing brace.
    pub(super) fn record_note_source(&mut self, index: usize, terminator: Option<usize>) {
        let text = self
            .current_note_text_tokens
            .take()
            .and_then(|tokens| self.token_bytes(&tokens));
        let terminator = terminator.and_then(|index| self.token_start(index));
        self.text_provenance
            .push_note(index, StorySource { text, terminator });
    }

    /// Record the source of the annotation about to be appended.
    pub(super) fn record_annotation_source(
        &mut self,
        index: usize,
        text_tokens: Option<Range<usize>>,
        terminator: Option<usize>,
    ) {
        // A scoped Unicode escape at either edge belongs to the text. The
        // text collector sees the scalar before it consumes the closing brace.
        use crate::lexer::{ControlWord, Token};
        let text = text_tokens.and_then(|mut tokens| {
            let first = tokens.start.saturating_sub(2);
            if matches!(
                self.tokens.get(first..=tokens.start),
                Some([
                    Token::OpenBrace,
                    Token::Control(ControlWord::UnicodeSkip(_)),
                    Token::Control(ControlWord::Unicode(_))
                ])
            ) {
                tokens.start = first;
            }
            if matches!(self.tokens.get(tokens.end), Some(Token::CloseBrace))
                && let Some(slice) = self.tokens.get(tokens.clone())
                && let Some(open) = slice
                    .iter()
                    .rposition(|t| matches!(t, Token::OpenBrace | Token::CloseBrace))
                && matches!(
                    slice.get(open..),
                    Some([
                        Token::OpenBrace,
                        Token::Control(ControlWord::UnicodeSkip(_)),
                        Token::Control(ControlWord::Unicode(_)),
                        ..
                    ])
                )
            {
                tokens.end += 1;
            }
            self.token_bytes(&tokens)
        });
        let terminator = terminator.and_then(|index| self.token_start(index));
        self.text_provenance
            .push_annotation(index, StorySource { text, terminator });
    }
}

impl Parser<'_> {
    // Text and cell marks leave the parser state as it was. Between other
    // tokens the formats have to be compared again.
    fn known(&self, last: Option<(usize, u32)>) -> Option<u32> {
        let (at, id) = last?;
        self.tokens
            .get(at..self.pos)?
            .iter()
            .all(|t| matches!(t, Token::Text(_) | Token::Control(ControlWord::TableCell)))
            .then_some(id)
    }

    pub(super) fn record_cell_run(&mut self, text: &[u8]) {
        let Some(state) = self.states.last() else {
            return;
        };
        if state.revision_type == Some(crate::RevisionType::Deletion) {
            return;
        }
        // Body text buffers tabs together with the surrounding literal
        // text. Unicode sequences and group boundaries split the runs.
        let next = matches!(
            self.tokens.get(self.text_origin),
            Some(Token::Text(_) | Token::Control(ControlWord::Tab))
        )
        .then_some(self.pos);
        let known = self
            .text_provenance
            .grid
            .as_deref()
            .and_then(|g| self.known(g.last_character));
        self.text_provenance.grid_mut().run(
            &state.formatting,
            self.current_cell_text.len(),
            text,
            self.text_origin,
            next,
            known,
            self.pos,
        );
    }

    pub(super) fn record_cell_mark(&mut self) -> crate::Result<crate::table::CellParagraphFormat> {
        let state = self.states.last().ok_or_else(|| {
            crate::Error::ParserError("missing parser state at an RTF cell mark".into())
        })?;
        let known = self
            .text_provenance
            .grid
            .as_deref()
            .and_then(|g| self.known(g.last_layout));
        Ok(self
            .text_provenance
            .grid_mut()
            .paragraph(&state.paragraph, self.pos, known))
    }
}

pub(super) enum Edge {
    Start,
    Mark,
    Close,
}

impl Parser<'_> {
    pub(crate) fn with_provenance(mut self, options: crate::read::OpenOptions) -> Self {
        self.cell_edits = options.cell_edits;
        if options.search {
            self.text_provenance.search = Some(Box::default());
        }
        if options.story_pictures {
            self.text_provenance.placements = Some(Box::default());
        }
        self
    }

    pub(super) fn cell_boundary(&mut self, edge: Edge) {
        let Some(state) = self.states.last() else {
            return;
        };
        let known = self.text_provenance.grid.as_deref().map_or([None; 3], |g| {
            // Advance the state cursor even over empty cells. Rechecking
            // their whole prefix for a character format would be quadratic.
            if let Some(id) = self.known(g.last_state) {
                [None, None, Some(id)]
            } else {
                [
                    self.known(g.last_character),
                    self.known(g.last_layout),
                    None,
                ]
            }
        });
        let grid = self.text_provenance.grid_mut();
        let slot = grid.state(
            &state.paragraph,
            &state.formatting,
            state.unicode_skip,
            state.in_table,
            self.pos,
            known,
        );
        let depth = self.states.len();
        match edge {
            Edge::Start => grid.start(self.pos, depth, slot),
            Edge::Mark => grid.mark(self.pos, depth, slot),
            Edge::Close => grid.close(self.pos, depth, slot),
        }
    }
}

impl Parser<'_> {
    #[inline]
    pub(super) fn apply_content_state(&mut self, control: &ControlWord<'_>) -> crate::Result<()> {
        if !self.cell_edits {
            self.pos += 1;
            return self.apply_control_word(control);
        }
        // A cell inherits the state after its row definition or
        // the previous cell. Some producers give only a trailing
        // definition and enter table mode before the first row.
        if matches!(control, ControlWord::InTable)
            && self
                .text_provenance
                .grid
                .as_deref()
                .is_none_or(|g| !g.has_start())
        {
            self.cell_boundary(Edge::Start);
        }
        self.pos += 1;
        self.apply_control_word(control)?;
        if matches!(control, ControlWord::CellX(_) | ControlWord::TableRow)
            && !matches!(
                self.tokens.get(self.pos),
                Some(Token::Control(ControlWord::CellX(_)))
            )
            && self.current_state()?.destination == super::Destination::DocumentBody
        {
            self.cell_boundary(Edge::Start);
        }
        Ok(())
    }
}
