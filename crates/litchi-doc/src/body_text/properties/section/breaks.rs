//! Move or remove a section ending without moving the surrounding body text.

use super::{Edit, Error, Origin, Position, Refusal, Result, encode_layout};
use crate::body_text::stories::anchored;
use crate::tracked_revision::{RevisionEditor, Splices, StorySlot, StoryText};

impl Edit {
    pub(crate) fn change_section_break(
        &mut self,
        section: Position,
        gap: Option<u32>,
    ) -> Result<()> {
        let from = section.get();
        let sections = self.editor.sections().map_err(Error::Invalid)?;
        if from >= sections.len().saturating_sub(1) {
            return Err(Error::Refused(Refusal::SectionNotFound));
        }
        let (_, end, layout) = &sections[from];
        let at = end.saturating_sub(1);
        let main = self.editor.main_story_cp_len();
        if *end >= main
            || self
                .editor
                .decode_text_range(at, *end)
                .map_err(Error::Invalid)?
                != "\u{c}"
        {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        // Use the same admission check for a tracked SEPX as for a layout edit.
        encode_layout(layout, &[], Origin::Existing)?;
        self.ensure_operation_capacity()?;
        self.refuse_tracked(at, *end)?;
        let destination = if let Some(gap) = gap {
            if gap > main
                || gap != 0
                    && gap != main
                    && !sections.iter().any(|s| s.0 == gap)
                    && !matches!(
                        self.editor.decode_text_range(gap - 1, gap).as_deref(),
                        Ok("\r" | "\u{7}")
                    )
            {
                return Err(Error::Refused(Refusal::ParagraphNotFound));
            }
            let cp = gap.min(main - 1);
            if cp == at || cp == *end {
                return Ok(());
            }
            // A break can precede the first cell, but cannot split a table.
            if cp != 0
                && self.editor.is_in_table_at_cp(cp).map_err(Error::Invalid)?
                && self
                    .editor
                    .is_in_table_at_cp(cp - 1)
                    .map_err(Error::Invalid)?
            {
                return Err(Error::Refused(Refusal::TableBoundary));
            }
            if self
                .editor
                .is_inside_field(StorySlot::Main, cp)
                .map_err(Error::Invalid)?
            {
                return Err(Error::Refused(Refusal::ComplexField));
            }
            self.refuse_tracked(cp, cp + 1)?;
            let index = sections.partition_point(|s| s.1 <= cp) - usize::from(cp > at);
            Some((index, cp - u32::from(cp > at)))
        } else {
            None
        };
        let mut work = Splices::default();
        let mut candidate = self.editor.clone();
        let to = destination.map(|(index, _)| index);
        let mut added = usize::from(to.is_some());
        if to != Some(from) {
            added += self.relink_headers(&mut candidate, &mut work, sections.len(), from, to)?;
        }
        self.ensure_replacement_capacity(added)?;
        candidate
            .splice_story(
                &mut work,
                StorySlot::Main,
                0,
                (at, *end),
                &StoryText::default(),
            )
            .map_err(anchored)?;
        if let Some((_, cp)) = destination {
            let mark = StoryText::section_mark(&self.editor, at).map_err(Error::Invalid)?;
            candidate
                .splice_story(&mut work, StorySlot::Main, 0, (cp, cp), &mark)
                .map_err(anchored)?;
        }
        candidate
            .relocate_section(from, destination.map(|(i, cp)| (i, cp + 1)))
            .map_err(Error::Invalid)?;
        self.adopt_stories(candidate, work, added)
    }

    /// Preserve the effective story of each kind. A zero-length slot links
    /// to the preceding section. Only materialize a link when its new
    /// predecessor has a different story.
    fn relink_headers(
        &self,
        candidate: &mut RevisionEditor,
        work: &mut Splices,
        count: usize,
        from: usize,
        to: Option<usize>,
    ) -> Result<usize> {
        let (old, exists) = self.header_bounds(count)?;
        if !exists {
            return Ok(0);
        }
        let slot = StorySlot::Header;
        let (origin, _) = self
            .editor
            .story_range(slot as usize)
            .map_err(Error::Invalid)?;
        // PlcfHdd has six separator slots, then six stories per section.
        let mut effective = [None; 6];
        let mut sources = Vec::with_capacity(count);
        for section in 0..count {
            for (kind, owner) in effective.iter_mut().enumerate() {
                let part = 6 + 6 * section + kind;
                if old[part] != old[part + 1] {
                    *owner = Some(part);
                }
            }
            sources.push(effective);
        }
        let moved = sources.remove(from);
        if let Some(index) = to {
            sources.insert(index, moved);
        }

        let mut bounds = old[..=6].to_vec();
        let mut previous = [None; 6];
        let mut cursor = old[6];
        let mut end = cursor;
        let mut added = 0;
        let mut changes = Vec::new();
        for (i, group) in sources.into_iter().enumerate() {
            for (kind, owner) in group.into_iter().enumerate() {
                if owner != previous[kind] {
                    let range = owner.map(|p| (old[p], old[p + 1]));
                    let length = if let Some((a, b)) = range
                        && a >= cursor
                        && Some(i) != to
                    {
                        // Keep the original pieces and their formatting in place.
                        if cursor != a {
                            changes.push((cursor, a, StoryText::default()));
                        }
                        cursor = b;
                        b - a
                    } else {
                        let text = if let Some((a, b)) = range {
                            self.refuse_tracked(origin + a, origin + b)?;
                            self.editor
                                .capture_story(origin + a, origin + b)
                                .map_err(anchored)?
                        } else {
                            // A formerly blank section must not acquire a header.
                            let mut blank = StoryText::default();
                            for _ in 0..2 {
                                blank.paragraph(&[], &[0, 0]).map_err(Error::Invalid)?;
                            }
                            blank
                        };
                        let length = text.len().map_err(Error::Invalid)?;
                        added += length as usize;
                        changes.push((cursor, cursor, text));
                        length
                    };
                    end = end
                        .checked_add(length)
                        .ok_or(Error::Refused(Refusal::StructuralContent))?;
                    previous[kind] = owner;
                }
                bounds.push(end);
            }
        }
        let last = old[6 + count * 6];
        if cursor != last {
            changes.push((cursor, last, StoryText::default()));
        }
        for &bound in &old[6 + count * 6 + 1..] {
            bounds.push(
                end.checked_add(bound - last)
                    .ok_or(Error::Refused(Refusal::StructuralContent))?,
            );
        }
        self.ensure_replacement_capacity(added)?;
        // Splice backwards in original coordinates. Publish the remapped
        // bounds once, after the field and drawing tables have shifted.
        for (a, b, text) in changes.into_iter().rev() {
            let range = (origin + a, origin + b);
            self.refuse_tracked(range.0, range.1)?;
            candidate
                .splice_story(work, slot, old.len(), range, &text)
                .map_err(anchored)?;
        }
        RevisionEditor::put_story_bounds(work, slot, bounds);
        candidate.drop_empty_story(work, slot).map_err(anchored)?;
        Ok(added)
    }
}
