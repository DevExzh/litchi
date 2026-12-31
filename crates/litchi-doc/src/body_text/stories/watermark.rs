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
                    && marks.iter().any(|m| m.text.is_none())
            {
                return Err(Error::Refused(Refusal::InvalidProperty));
            }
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
