//! Remove an inline object in the CP space of its own story.
use super::{Edit, Error, Refusal, Result, Splices, StorySlot, StoryText, anchored};
use crate::parts::fields::{FieldStory, FieldStoryTable};

impl Edit {
    pub(crate) fn remove_story_object(
        &mut self,
        story: FieldStory,
        cp: u32,
        id: u32,
    ) -> Result<()> {
        let slot = match story {
            FieldStory::Main => return self.remove_object(cp, id),
            FieldStory::Header => StorySlot::Header,
            FieldStory::Footnote => StorySlot::Footnote,
            FieldStory::Endnote => StorySlot::Endnote,
            FieldStory::Comment => StorySlot::Comment,
            _ => return Err(Error::Refused(Refusal::TargetNotFound)),
        };
        let editor = &self.editor;
        let (origin, limit) = editor.story_range(slot as usize).map_err(Error::Invalid)?;
        let bytes = editor
            .table_slice(slot.fields())
            .map_err(Error::Invalid)?
            .ok_or(Error::Refused(Refusal::FieldNotFound))?;
        let table =
            FieldStoryTable::parse_plcf(story, limit - origin, bytes).map_err(Error::Invalid)?;
        let field = table
            .fields()
            .iter()
            .find(|f| f.start_cp == cp)
            .ok_or(Error::Refused(Refusal::FieldNotFound))?;
        let bounds = editor.story_bounds(slot).map_err(Error::Invalid)?;
        let next = bounds.partition_point(|&b| b <= cp);
        let Some(separator) = field.separator_cp else {
            return Err(Error::Refused(Refusal::ComplexField));
        };
        if field.nesting_depth != 0
            || field.end_cp >= limit - origin
            || next == 0
            || bounds.get(next).is_none_or(|&end| field.end_cp >= end)
        {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        let start = origin + cp;
        let end = origin + field.end_cp;
        let preview = self.object_preview(start, origin + separator, end, id)?;
        // splice_checked permits the object's own picture. No other mark,
        // paragraph boundary or drawing can be consumed along with it.
        let units = editor.main_units(start, end + 1).map_err(Error::Invalid)?;
        let mut candidate = editor.clone();
        if preview.is_some() {
            candidate
                .move_separator_points(start, origin + separator)
                .map_err(Error::Invalid)?;
        }
        if units.first() != Some(&0x13)
            || units.last() != Some(&0x15)
            || units[(separator - cp) as usize] != 0x14
            || candidate.has_interior_anchor(start, end + 1)
            || (start..=end).zip(units).any(|(at, u)| match u {
                1 => Some(at) != preview,
                2 | 5 | 7 | 8 | 13 => true,
                _ => false,
            })
        {
            return Err(Error::Refused(Refusal::AnchoredContent));
        }
        self.ensure_operation_capacity()?;
        self.refuse_tracked(start, end + 1)?;
        if editor
            .story_revisions(start, end + 1, true)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        if let Some(cp) = preview {
            let offset = editor.picture_location_at_cp(cp).map_err(Error::Invalid)?;
            candidate
                .release_picture_block(offset)
                .map_err(Error::Invalid)?;
        }
        if editor.object_references(id).map_err(Error::Invalid)? == 1 {
            editor
                .remove_storage_from(&mut candidate, id)
                .map_err(Error::Invalid)?;
        }
        let mut work = Splices::default();
        candidate
            .splice_checked(
                &mut work,
                slot,
                next - 1,
                (start, end + 1),
                &StoryText::default(),
            )
            .map_err(anchored)?;
        self.adopt_stories(candidate, work, 0)
    }
}
