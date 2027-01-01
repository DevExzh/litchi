//! Change all copies in the staged header story as one operation.
use super::{Edit, Error, Refusal, Result, Splices, StorySlot, anchored};
use crate::parts::spa::{FIB_INDEX_PLC_SPA_HDR, parse_plcf_spa};
use crate::shape::{FIB_INDEX_DGG_INFO, WatermarkUpdate};

impl Edit {
    pub(crate) fn change_watermarks(&mut self, update: Option<&WatermarkUpdate>) -> Result<()> {
        self.ensure_operation_capacity()?;
        let table = |index| {
            self.editor
                .table_slice(index)
                .map_err(Error::Invalid)?
                .ok_or(Error::Refused(Refusal::AnchoredContent))
        };
        let anchors = parse_plcf_spa(table(FIB_INDEX_PLC_SPA_HDR)?).map_err(Error::Invalid)?;
        let bounds = self
            .editor
            .story_bounds(StorySlot::Header)
            .map_err(Error::Invalid)?;
        let marks = crate::tracked_revision::header_watermarks(
            table(FIB_INDEX_DGG_INFO)?,
            &anchors,
            &|cp| {
                let part = bounds.partition_point(|&b| b <= cp).saturating_sub(1);
                part >= super::SEPARATORS
                    && part + 2 < bounds.len()
                    && matches!(part % super::SECTION_STORIES, 0 | 1 | 4)
            },
        )
        .map_err(anchored)?;
        if marks.is_empty() {
            return Err(Error::Refused(Refusal::AnchoredContent));
        }
        if let Some(update) = update {
            let units = validate(update, marks.iter().any(|m| m.text.is_none()))?;
            let added = units.saturating_mul(marks.len());
            self.ensure_replacement_capacity(added)?;
            if !self
                .editor
                .update_watermarks(&marks, update)
                .map_err(anchored)?
            {
                return Ok(());
            }
            self.replacement_units = self.replacement_units.saturating_add(added);
            self.auxiliary_operations += 1;
            self.auxiliary_changed = true;
            return Ok(());
        }
        let (base, limit) = self
            .editor
            .story_range(StorySlot::Header as usize)
            .map_err(Error::Invalid)?;
        for mark in &marks {
            let at = base
                .checked_add(mark.anchor.cp)
                .filter(|&at| at < limit)
                .ok_or(Error::Refused(Refusal::AnchoredContent))?;
            self.refuse_erasure(at, at + 1)?;
        }
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        candidate
            .remove_watermarks(&mut work, &marks)
            .map_err(anchored)?;
        self.adopt_stories(candidate, work, 0)
    }
}

fn validate(update: &WatermarkUpdate, picture: bool) -> Result<usize> {
    let mut units = 0;
    for (value, limit) in [
        (&update.text, WatermarkUpdate::MAX_TEXT_UNITS),
        (&update.font, WatermarkUpdate::MAX_FONT_UNITS),
    ] {
        let Some(v) = value else { continue };
        let count = v.encode_utf16().count();
        if count > limit || v.trim().is_empty() || v.chars().any(char::is_control) {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        units += count;
    }
    if update
        .rotation
        .is_some_and(|n| !(0..360 << 16).contains(&n))
        || update.opacity.is_some_and(|n| !(0..=65536).contains(&n))
        || [update.size, update.width, update.height]
            .iter()
            .flatten()
            .any(|&n| n <= 0)
        || (units != 0
            || update.color.is_some()
            || update.opacity.is_some()
            || update.size.is_some())
            && picture
    {
        return Err(Error::Refused(Refusal::InvalidProperty));
    }
    Ok(units)
}

impl Edit {
    pub(crate) fn add_watermark(&mut self, mark: &WatermarkUpdate) -> Result<()> {
        use crate::tracked_revision::RevisionEditor;
        self.ensure_operation_capacity()?;
        self.refuse_tracked(0, 0)?;
        if mark.text.is_none() {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let units = validate(mark, false)?;
        let sections = self.editor.sections().map_err(Error::Invalid)?.len().max(1);
        let (bounds, exists) = self.header_bounds(sections)?;
        let slots: Vec<_> = (super::SEPARATORS..bounds.len() - 2)
            .filter(|&i| {
                matches!(i % super::SECTION_STORIES, 0 | 1 | 4)
                    && (i < super::SEPARATORS + super::SECTION_STORIES || bounds[i] < bounds[i + 1])
            })
            .collect();
        let added = (units + 3).saturating_mul(slots.len());
        self.ensure_replacement_capacity(added)?;
        let mut work = Splices::default();
        let mut candidate = self.editor.clone();
        let n = bounds.len();
        RevisionEditor::put_story_bounds(&mut work, StorySlot::Header, bounds);
        if !exists {
            candidate
                .create_story(&mut work, StorySlot::Header, n)
                .map_err(anchored)?;
        }
        candidate
            .insert_watermark(&mut work, &slots, mark)
            .map_err(anchored)?;
        self.adopt_stories(candidate, work, added)
    }
}
