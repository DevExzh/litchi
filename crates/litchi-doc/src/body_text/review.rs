//! Review a selection in the original document CP space. Check each mark
//! against the staged pieces before changing it. Later stories go first so
//! shortening one never moves a pending target.
use super::{
    Edit, Error, Refusal, Result, Revision, RevisionDisposition, RevisionKind,
    has_structural_content, stories::anchored,
};
use crate::tracked_revision::{RevisionEditor, Splices, StorySlot, StoryText};

use RevisionDisposition::{Accept, Reject};
use RevisionKind::{Deletion, Insertion, MoveFrom, MoveTo};

fn erases(action: RevisionDisposition, kind: RevisionKind) -> bool {
    matches!((action, kind), (Accept, Deletion) | (Reject, Insertion))
}

// Both inventories are in document order. Track the furthest earlier end
// so a long overlapping change cannot hide behind a shorter one.
fn check(
    mut selected: &[Revision],
    inventory: &[Revision],
    action: RevisionDisposition,
) -> Result<()> {
    let mut end = 0;
    for (i, rev) in inventory.iter().enumerate() {
        let Some((target, rest)) = selected.split_first() else {
            return Ok(());
        };
        if rev.start_cp == target.start_cp
            && rev.end_cp == target.end_cp
            && rev.kind == target.kind
            && rev.author_index == target.author_index
        {
            if matches!((action, rev.kind), (Accept, MoveFrom) | (Reject, MoveTo)) {
                return Err(Error::Refused(Refusal::DestructiveRevisionDisposition {
                    kind: rev.kind,
                }));
            }
            if erases(action, rev.kind)
                && (end > rev.start_cp
                    || inventory
                        .get(i + 1)
                        .is_some_and(|r| r.start_cp < rev.end_cp))
            {
                return Err(Error::Refused(Refusal::TrackedText));
            }
            selected = rest;
        }
        end = end.max(rev.end_cp);
    }
    if selected.is_empty() {
        Ok(())
    } else {
        Err(Error::Refused(Refusal::TargetNotFound))
    }
}

impl Edit {
    pub(crate) fn dispose_revision_ranges(
        &mut self,
        mut selected: &[Revision],
        action: RevisionDisposition,
    ) -> Result<()> {
        if selected.is_empty() {
            return Err(Error::Refused(Refusal::TargetNotFound));
        }
        let count = selected.len();
        self.ensure_operations(count)?;
        if !self.editor.distinct_text_pieces().map_err(Error::Invalid)? {
            return Err(Error::Refused(Refusal::FormattingDependency));
        }
        let mut candidate = self.editor.clone();
        let mut splices = Splices::default();
        let mut shortened = false;
        for slot in [
            StorySlot::HeaderTextbox,
            StorySlot::Textbox,
            StorySlot::Endnote,
            StorySlot::Comment,
            StorySlot::Header,
            StorySlot::Footnote,
            StorySlot::Main,
        ] {
            let (start, end) = self
                .editor
                .story_range(slot as usize)
                .map_err(Error::Invalid)?;
            let first = selected.partition_point(|r| r.start_cp < start);
            let (earlier, here) = selected.split_at(first);
            selected = earlier;
            if here.is_empty() {
                continue;
            }
            let inventory = self
                .editor
                .revisions_in(start..end)
                .map_err(Error::Invalid)?;
            let bounds = self.editor.story_bounds(slot).map_err(Error::Invalid)?;
            check(here, &inventory, action)?;
            for rev in here.iter().rev() {
                if !erases(action, rev.kind) {
                    candidate.review_mark(rev, action).map_err(Error::Invalid)?;
                    continue;
                }
                let part = bounds.partition_point(|&cp| cp <= rev.start_cp - start);
                let limit = if slot == StorySlot::Main {
                    end
                } else {
                    let Some(&limit) = bounds.get(part).filter(|_| part != 0) else {
                        return Err(Error::Refused(Refusal::TargetNotFound));
                    };
                    start
                        .checked_add(limit)
                        .filter(|&cp| cp >= rev.end_cp && cp <= end)
                        .ok_or(Error::Refused(Refusal::StructuralContent))?
                };
                candidate.erase_revision(&mut splices, slot, part.saturating_sub(1), limit, rev)?;
                shortened = true;
            }
        }
        if shortened {
            candidate
                .finish_splices(splices)
                .map_err(super::character_edit_error)?;
        } else {
            candidate.commit().map_err(Error::Invalid)?;
        }
        self.editor = candidate;
        self.clear_index();
        self.auxiliary_operations += count;
        self.auxiliary_changed = true;
        Ok(())
    }
}

impl RevisionEditor {
    fn erase_revision(
        &mut self,
        work: &mut Splices,
        slot: StorySlot,
        part: usize,
        limit: u32,
        rev: &Revision,
    ) -> Result<()> {
        let text = self.revision_text(rev).map_err(Error::Invalid)?;
        if slot == StorySlot::Main && text == "\u{2}" {
            let (notes, index) = self
                .referenced_note(rev.start_cp)
                .ok_or(Error::Refused(Refusal::StructuralContent))?;
            return self
                .remove_note_text(work, notes, index, rev.start_cp)
                .map_err(anchored);
        }
        let mut end = rev.end_cp;
        // Keep the final paragraph mark. Headers and footers have one
        // further mark delimiting their PlcfHdd entry.
        let text = if end == limit - u32::from(slot == StorySlot::Header) && text.ends_with('\r') {
            end -= 1;
            self.clear_text_mark(end, rev.end_cp, rev.kind)
                .map_err(Error::Invalid)?;
            &text[..text.len() - 1]
        } else {
            &text
        };
        if has_structural_content(text) {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        if rev.start_cp < end {
            self.splice_story(work, slot, part, (rev.start_cp, end), &StoryText::default())
                .map_err(anchored)?;
        }
        Ok(())
    }
}
