//! Formatting of text within a table cell, footnote or endnote.

use super::{DeferredOpenState, Edit, Error, Result, body_text};

#[allow(private_bounds)]
impl<S: DeferredOpenState> Edit<'_, S> {
    /// Stage direct formatting on a cell or note run from the current document.
    /// Use the main story for a cell. Reference marks must be left out.
    /// Undo restores the exact package snapshot.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for stale text, tracked or special characters,
    /// shared physical ranges or a value that cannot be encoded.
    pub fn stage_story_character(
        &mut self,
        story: body_text::Story,
        run: &crate::Run,
        value: body_text::CharacterValue<'_>,
    ) -> Result<()> {
        self.inner_mut()?
            .stage_story_character(story, run, value)
            .map_err(Error::from)
    }
}
