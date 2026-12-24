//! Exact-snapshot edits of a cell's or note's text, excluding marks.
use super::{
    CharacterValue, Edit, Error, Refusal, Result, character_edit_error, has_structural_content,
};
use crate::body_text::Story;

impl Edit {
    pub(crate) fn stage_story_character(
        &mut self,
        story: Story,
        run: &crate::Run,
        value: CharacterValue<'_>,
    ) -> Result<()> {
        const INVALID: Error = Error::Refused(Refusal::FormattingDependency);
        let range = run.cp_range().ok_or(INVALID)?;
        let (start, end) = (range.start(), range.end());
        let (first, limit) = self
            .editor
            .story_range(story.character_count_slot())
            .map_err(Error::Invalid)?;
        if start < first
            || end > limit
            || start >= end
            || !match story {
                Story::Main => self
                    .editor
                    .is_in_table_at_cp(start)
                    .map_err(Error::Invalid)?,
                Story::Footnote | Story::Endnote => true,
                _ => false,
            }
        {
            return Err(INVALID);
        }
        let text = run.text().map_err(Error::Invalid)?;
        if has_structural_content(text)
            || self
                .editor
                .decode_text_range(start, end)
                .map_err(Error::Invalid)?
                != text
            || !self
                .editor
                .can_format_story_run(start, end, limit)
                .map_err(Error::Invalid)?
        {
            return Err(INVALID);
        }
        if self
            .editor
            .revisions()
            .map_err(Error::Invalid)?
            .iter()
            .any(|r| r.start_cp < end && start < r.end_cp)
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        let mut fragment = self.character_value_fragment(value)?;
        let ops = value.property().opcodes();
        if matches!(value, CharacterValue::Color(None)) {
            fragment.extend(ops[0].to_le_bytes());
            fragment.push(0);
        }
        if self
            .editor
            .uniform_character_sprms(start, end, ops)
            .map_err(Error::Invalid)?
            .as_deref()
            == Some(&fragment)
        {
            return Ok(());
        }
        self.ensure_operation_capacity()?;
        self.editor
            .stage_character_sprms(start, end, ops, &fragment, true)
            .map_err(character_edit_error)?;
        self.auxiliary_changed = true;
        self.auxiliary_operations += 1;
        Ok(())
    }
}
