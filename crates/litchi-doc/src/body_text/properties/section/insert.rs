//! Consecutive section breaks share one insertion at the end of the main story.

use super::{Edit, Error, Origin, Position, Refusal, Result, SectionValue, encode_layout, notes};
use crate::tracked_revision::{RevisionEditor, Splices, StorySlot, StoryText};

/// Pending section breaks, published as one main-story edit.
///
/// Each break ends a section with its own layout. The final layout and its
/// linked headers are the source for every insertion.
pub struct SectionBreaks<'a> {
    edit: &'a mut Edit,
    original: Vec<u8>,
    start: u32,
    count: usize,
    layouts: Vec<Option<Vec<u8>>>,
}

impl Edit {
    pub(crate) fn section_breaks(&mut self) -> Result<SectionBreaks<'_>> {
        self.ensure_operation_capacity()?;
        let mut sections = self.editor.sections().map_err(Error::Invalid)?;
        let count = sections.len();
        let (start, _, original) = sections
            .pop()
            .ok_or(Error::Refused(Refusal::SectionNotFound))?;
        Ok(SectionBreaks {
            edit: self,
            original,
            start,
            count,
            layouts: Vec::new(),
        })
    }

    pub(crate) fn split_section(&mut self, cp: u32, values: &[SectionValue]) -> Result<Position> {
        let mut breaks = self.section_breaks()?;
        if cp < breaks.start
            || breaks
                .edit
                .editor
                .is_inside_field(StorySlot::Main, cp)
                .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        let at = breaks.stage(values, 1)?;
        breaks.write(Some(cp))?;
        Ok(at)
    }

    pub(crate) fn append_section(&mut self, values: &[SectionValue]) -> Result<Position> {
        let mut breaks = self.section_breaks()?;
        let at = breaks.append(values)?;
        breaks.finish()?;
        Ok(at)
    }
}

impl SectionBreaks<'_> {
    /// Stage a break and return the position of the section it ends.
    ///
    /// # Errors
    /// Refuses invalid layout, changes to document-wide note settings and
    /// insertions over the text limit. A failed call leaves the group unchanged.
    pub fn append(&mut self, values: &[SectionValue]) -> Result<Position> {
        self.stage(values, 2)
    }

    fn stage(&mut self, values: &[SectionValue], units: usize) -> Result<Position> {
        let editor = &self.edit.editor;
        let count = self.count + self.layouts.len();
        self.edit
            .ensure_replacement_capacity(2 * self.layouts.len() + units)?;
        let origin = Origin::Inserted {
            document_notes: editor.document_wide_notes().map_err(Error::Invalid)?,
        };
        let after = encode_layout(&self.original, values, origin)?;
        notes::update(editor, count + 1, &self.original, values, None)?;
        self.layouts.push(after);
        Ok(Position::new(count - 1))
    }

    /// Insert the staged breaks and publish their section and header tables.
    ///
    /// # Errors
    /// Refuses tracked or unsupported story dependencies and invalid tables.
    pub fn finish(self) -> Result<()> {
        self.write(None)
    }

    fn write(self, paragraph_mark: Option<u32>) -> Result<()> {
        let Some((last, prefix)) = self.layouts.split_last() else {
            return Ok(());
        };
        let edit = self.edit;
        let (end, mut text) = if let Some(cp) = paragraph_mark {
            edit.refuse_tracked(cp, cp + 1)?;
            (
                cp,
                StoryText::section_mark(&edit.editor, cp).map_err(Error::Invalid)?,
            )
        } else {
            let end = edit.editor.main_story_cp_len();
            edit.refuse_tracked(end.saturating_sub(1), end)?;
            (end, StoryText::section_break().map_err(Error::Invalid)?)
        };
        let mut work = Splices::default();
        let (bounds, exists) = edit.header_bounds(self.count + self.layouts.len())?;
        if exists {
            // Empty slots link each following section to the original stories.
            RevisionEditor::put_story_bounds(&mut work, StorySlot::Header, bounds);
        }
        let mut candidate = edit.editor.clone();
        for _ in prefix {
            text.push_section_break().map_err(Error::Invalid)?;
        }
        candidate
            .splice_story(&mut work, StorySlot::Main, 0, (end, end), &text)
            .map_err(Error::Invalid)?;
        // The splice checked that the inserted CP range fits. Each mark
        // and its following empty paragraph occupy one CP apiece.
        let mut cp = end;
        for layout in prefix {
            candidate
                .split_section_at(cp + 1, layout.as_deref())
                .map_err(Error::Invalid)?;
            cp += 2;
        }
        if paragraph_mark.is_some() {
            candidate
                .split_section_at(end + 1, last.as_deref())
                .map_err(Error::Invalid)?;
        } else {
            candidate
                .sync_document_character_mark()
                .map_err(Error::Invalid)?;
            candidate
                .split_final_section(last.as_deref())
                .map_err(Error::Invalid)?;
        }
        edit.adopt_stories(
            candidate,
            work,
            text.len().map_err(Error::Invalid)? as usize,
        )
    }
}
