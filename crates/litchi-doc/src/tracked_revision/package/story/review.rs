//! Keep the original pieces when only a revision mark changes.
use super::super::{
    Result, Revision, RevisionEditor, RevisionKind, replace_revision_sprms, split_transform_chpx,
};
use crate::body_text::RevisionDisposition;

impl RevisionEditor {
    // A physical formatting change would reach every logical copy of
    // shared text, even one in a different story.
    pub(crate) fn distinct_text_pieces(&self) -> Result<bool> {
        let mut spans = self.fc_intervals(0, self.pieces.last().map_or(0, |p| p.end))?;
        spans.sort_unstable();
        Ok(spans.windows(2).all(|w| w[0].1 <= w[1].0))
    }

    pub(crate) fn referenced_note(&self, cp: u32) -> Option<(super::StorySlot, usize)> {
        use super::StorySlot;
        let mut found = None;
        for slot in [StorySlot::Footnote, StorySlot::Endnote] {
            let Some(table) = self
                .cp_tables
                .iter()
                .find(|t| Some(t.index) == slot.references())
            else {
                continue;
            };
            let (_, refs) = table.cps.split_last()?;
            let index = refs.partition_point(|&pos| pos < cp);
            if refs.get(index) == Some(&cp)
                && (found.replace((slot, index)).is_some() || refs.get(index + 1) == Some(&cp))
            {
                return None;
            }
        }
        found
    }

    pub(crate) fn review_mark(
        &mut self,
        rev: &Revision,
        action: RevisionDisposition,
    ) -> Result<()> {
        match rev.kind {
            RevisionKind::Insertion
            | RevisionKind::Deletion
            | RevisionKind::MoveFrom
            | RevisionKind::MoveTo => self.clear_text_mark(rev.start_cp, rev.end_cp, rev.kind),
            _ if action == RevisionDisposition::Reject => self.reject_formatting_revision(rev),
            _ => self.mutate_mark(rev.start_cp, rev.end_cp, rev.kind, None),
        }
    }

    pub(crate) fn clear_text_mark(
        &mut self,
        start: u32,
        end: u32,
        kind: RevisionKind,
    ) -> Result<()> {
        let intervals = self.fc_intervals(start, end)?;
        split_transform_chpx(&mut self.chpx, &intervals, self.chpx_dirty, &|grp| {
            replace_revision_sprms(grp, kind, None)
        })?;
        self.chpx_dirty = true;
        Ok(())
    }
}
