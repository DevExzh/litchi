//! Text behind a section break. Word ends a paragraph with the break, while
//! ordinary paragraph ranges join it with the text of the next section.

use super::{Edit, Error, Position, Result, SourceSpan, Story, target_story};

impl Edit {
    /// Leave the section breaks at the start of a body span out of it and
    /// return their number.
    pub(super) fn skip_section_breaks(&self, span: &mut SourceSpan) -> Result<usize> {
        if target_story(span.target) != Story::Main || !span.text.starts_with('\u{c}') {
            return Ok(0);
        }
        let at = self
            .editor
            .after_section_breaks(span.start_cp, span.end_cp)
            .map_err(Error::Invalid)?;
        let breaks = (at - span.start_cp) as usize;
        span.text.drain(..breaks);
        span.start_cp = at;
        Ok(breaks)
    }

    /// Exchange two paragraphs. Each takes the section of the other.
    pub(crate) fn swap_paragraphs(&mut self, first: Position, second: Position) -> Result<()> {
        let (start, end) = self.body_paragraph_range(second)?;
        let opens_section = self
            .editor
            .after_section_breaks(start, end)
            .map_err(Error::Invalid)?
            != start;
        self.move_paragraph_to(second, first, true)?;
        self.move_paragraph_to(Position::new(first.get() + 1), second, opens_section)
    }
}
