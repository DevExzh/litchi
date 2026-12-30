//! Reorder the records owned by complete main-story blocks. The ordinary
//! splice already shifted every position outside the cut. Inside a block,
//! use its original offset, including for a mark on the first character.
mod drawings;
use super::super::{PLCFANDREF, PLCFATNBKF, PLCFATNBKL, PLCFBKF, PLCFBKL, u16_at, u32_at};
use super::{
    CpTable, Result, RevisionEditor, Splices, StorySlot, StoryText, corrupted, put_fib_pair,
    put_u32,
};
use crate::CpRange;
use crate::parts::annotation_bookmarks;
use std::collections::HashMap;

struct Entry {
    index: usize,
    at: u32,
    duplicate: bool,
}

// Sort the same (CP, ordinal) pairs as the bookmark ends. Preserve
// source order for coincident anchors, including nested comment ranges.
fn order_entries(entries: &mut [Entry]) {
    if entries.is_sorted_by_key(|e| e.at) {
        return;
    }
    let mut positions: Vec<_> = entries.iter().enumerate().map(|(i, e)| (e.at, i)).collect();
    positions.sort_unstable();
    for start in 0..positions.len() {
        let mut at = start;
        loop {
            let next = std::mem::replace(&mut positions[at].1, at);
            if next == start {
                break;
            }
            entries.swap(at, next);
            at = next;
        }
    }
}

fn invalid() -> crate::package::Error {
    corrupted("inconsistent anchored ranges or note records")
}

impl RevisionEditor {
    // The bookmark may end just before the last paragraph mark.
    pub(crate) fn enclosing_bookmark(&self, left: CpRange, right: CpRange) -> Option<CpRange> {
        let span = CpRange {
            start: left.start,
            end: right.end - 1,
        };
        let starts = self.anchor_table(PLCFBKF).ok()?;
        starts
            .records
            .chunks_exact(4)
            .enumerate()
            .any(|(i, _)| self.covers(starts, i, span))
            .then_some(span)
    }

    fn covers(&self, starts: &CpTable, i: usize, span: CpRange) -> bool {
        starts.index == PLCFBKF
            && starts.cps[i] <= span.start
            && u16_at(&starts.records, 4 * i)
                .ok()
                .and_then(|j| {
                    let (_, ends) = self.anchor_table(PLCFBKL).ok()?.cps.split_last()?;
                    ends.get(usize::from(j))
                })
                .is_some_and(|&end| end >= span.end)
    }

    pub(crate) fn has_block_anchor(&self, range: CpRange) -> bool {
        self.cp_tables.iter().any(|t| {
            if !matches!(t.index, PLCFBKF | PLCFATNBKF | 2 | PLCFANDREF | 46 | 40) {
                return false;
            }
            let marks = &t.cps[..t.cps.len() - 1];
            let first = marks.partition_point(|&cp| cp < range.start);
            marks[first..]
                .iter()
                .take_while(|&&cp| cp < range.end)
                .enumerate()
                .any(|(i, &cp)| {
                    // A bookmark spanning several paragraphs can begin exactly
                    // here. The ordinary splice leaves that boundary in place.
                    t.index != PLCFBKF
                        || cp != range.start
                        || u16_at(&t.records, (first + i) * 4)
                            .ok()
                            .and_then(|j| {
                                let (_, ends) =
                                    self.anchor_table(PLCFBKL).ok()?.cps.split_last()?;
                                ends.get(usize::from(j))
                            })
                            .is_none_or(|&end| end <= range.end)
                })
        })
    }

    pub(crate) fn separate_tables(&mut self, work: &mut Splices, cp: u32) -> Result<()> {
        let mut paragraph = StoryText::default();
        paragraph.paragraph(&[], &[0, 0])?;
        self.splice_story(work, StorySlot::Main, 0, (cp, cp), &paragraph)
    }

    pub(crate) fn splice_block(
        &mut self,
        work: &mut Splices,
        range: CpRange,
        text: &StoryText,
    ) -> Result<()> {
        self.splice_checked(work, StorySlot::Main, 0, (range.start, range.end), text)
    }

    pub(crate) fn safe_markers(&self, start: u32, end: u32, transfer: bool) -> Result<bool> {
        let mut depth = 0u32;
        let has_mark = |index, cp| {
            self.cp_tables
                .iter()
                .find(|t| t.index == index)
                .is_some_and(|t| t.cps[..t.cps.len() - 1].binary_search(&cp).is_ok())
        };
        for (cp, unit) in (start..end).zip(super::read_units(&self.word, &self.pieces, start, end)?)
        {
            match unit {
                0x13 => depth += 1,
                0x15 if depth > 0 => depth -= 1,
                0x01 if depth > 0 && self.is_field_data(cp)? => {},
                0x01 if transfer
                    && !self.picture_character_is_object(cp)?
                    && self.picture_location_at_cp(cp).is_ok() => {},
                0x02 if transfer && self.referenced_note(cp).is_some() => {},
                0x05 if transfer && has_mark(PLCFANDREF, cp) => {},
                0x08 if transfer && has_mark(40, cp) => {},
                0x01 | 0x02 | 0x05 | 0x08 => return Ok(false),
                0x00 | 0x03 | 0x04 | 0x14 | 0x15 if depth == 0 => return Ok(false),
                _ => {},
            }
        }
        Ok(depth == 0)
    }

    fn anchor_table(&self, index: usize) -> Result<&CpTable> {
        self.cp_tables
            .iter()
            .find(|t| t.index == index)
            .ok_or_else(invalid)
    }

    fn replace_anchors(&mut self, index: usize, mut cps: Vec<u32>, records: Vec<u8>) -> Result<()> {
        if cps.is_empty() {
            self.cp_tables.retain(|t| t.index != index);
            return put_fib_pair(&mut self.word, index, 0, 0);
        }
        let table = self
            .cp_tables
            .iter_mut()
            .find(|t| t.index == index)
            .ok_or_else(invalid)?;
        cps.push((*table.cps.last().ok_or_else(invalid)?).max(cps[cps.len() - 1]));
        table.cps = cps;
        table.records = records;
        Ok(())
    }

    /// Each pair records the source span and the final CP of its first
    /// character, or no destination for a deletion.
    pub(crate) fn carry_anchors(
        &mut self,
        original: &Self,
        work: &mut Splices,
        spans: &[(CpRange, Option<u32>)],
        copy: bool,
        swap: Option<CpRange>,
    ) -> Result<usize> {
        let owner = |cp| spans.iter().position(|(r, _)| r.contains(cp));
        let mut companions = Vec::new();
        let mut tags = HashMap::new();
        let mut comments = None;
        // Range tags must be assigned before their comment references.
        for index in [PLCFBKF, PLCFATNBKF, PLCFANDREF, 2, 46, 40] {
            let Some(table) = original.cp_tables.iter().find(|t| t.index == index) else {
                continue;
            };
            let old = &table.cps[..table.cps.len() - 1];
            let names_stay = copy && index == PLCFBKF;
            if names_stay
                || (!(index == PLCFBKF && swap.is_some())
                    && !old.iter().any(|&cp| owner(cp).is_some()))
            {
                // A range end exactly at a paste point sticks to the left,
                // unlike a point bookmark or a start at the same CP.
                let ends = match index {
                    PLCFBKF => PLCFBKL,
                    PLCFATNBKF => PLCFATNBKL,
                    _ => continue,
                };
                let limits = &original.anchor_table(ends)?.cps;
                if !spans.iter().any(|(r, to)| {
                    (r.is_empty() || (!copy && to.is_some()))
                        && limits[..limits.len() - 1].binary_search(&r.start).is_ok()
                }) {
                    continue;
                }
            }
            if comments.is_none() && matches!(index, PLCFANDREF | PLCFATNBKF) {
                let table = comments.insert(original.comments()?);
                let refs = table.references();
                for r in refs {
                    let part = owner(r.reference_cp);
                    if r.range_start_cp.is_some_and(|cp| owner(cp) != part)
                        || r.extended_metadata
                            .and_then(|m| m.parent_index)
                            .is_some_and(|p| {
                                refs.get(p)
                                    .is_none_or(|parent| owner(parent.reference_cp) != part)
                            })
                    {
                        return Err(invalid());
                    }
                }
            }
            let shifted = &self.anchor_table(index)?.cps;
            let mut order = Vec::with_capacity(old.len());
            for (i, &cp) in old.iter().enumerate() {
                if swap.is_some_and(|span| original.covers(table, i, span)) {
                    order.push(Entry {
                        index: i,
                        at: cp,
                        duplicate: false,
                    });
                    continue;
                }
                let position = if names_stay { None } else { owner(cp) };
                if position.is_none() || copy {
                    order.push(Entry {
                        index: i,
                        at: shifted[i],
                        duplicate: false,
                    });
                }
                if let Some((r, Some(at))) = position.map(|j| spans[j]) {
                    order.push(Entry {
                        index: i,
                        at: at + (cp - r.start),
                        duplicate: copy,
                    });
                }
            }
            order_entries(&mut order);
            if index == PLCFANDREF {
                // A reply tree travels as one contiguous preorder. A relative
                // parent offset therefore refers to the corresponding copy.
                let refs = comments.as_ref().ok_or_else(invalid)?.references();
                for (i, e) in order.iter().enumerate() {
                    if refs
                        .get(e.index)
                        .ok_or_else(invalid)?
                        .extended_metadata
                        .is_some_and(|m| m.depth > 0)
                        && (i == 0
                            || order[i - 1].duplicate != e.duplicate
                            || order[i - 1].index + 1 != e.index)
                    {
                        return Err(corrupted(
                            "the edit would split an anchored comment reply chain",
                        ));
                    }
                }
            }
            if matches!(index, PLCFBKF | PLCFATNBKF) {
                self.carry_ranges(original, work, table, &order, &mut tags)?;
                continue;
            }
            let (size, slot) = match index {
                2 => (2, StorySlot::Footnote),
                46 => (2, StorySlot::Endnote),
                PLCFANDREF => (30, StorySlot::Comment),
                _ => (26, StorySlot::Main),
            };
            let mut records = Vec::with_capacity(order.len() * size);
            for entry in &order {
                let start = entry.index * size;
                records.extend_from_slice(&table.records[start..start + size]);
                if index == PLCFANDREF && entry.duplicate {
                    let at = records.len() - 4;
                    let tag = u32_at(&records, at)?;
                    if tag != u32::MAX {
                        let new = tags
                            .get(&tag)
                            .copied()
                            .filter(|&n| n != 0)
                            .ok_or_else(invalid)?;
                        records[at..].copy_from_slice(&new.to_le_bytes());
                    }
                }
            }
            if index == 40 {
                self.carry_drawings(work, table, &order, &mut records)?;
            } else {
                if index == PLCFANDREF {
                    if order.is_empty() {
                        self.clear_annotations()?;
                    } else if self.comment_dates()?
                        && let Some(extra) = self.table_slice(112)?.filter(|b| !b.is_empty())
                    {
                        if extra.len() != old.len() * 18 {
                            return Err(invalid());
                        }
                        let mut bytes = Vec::with_capacity(order.len() * 18);
                        for e in &order {
                            let at = e.index * 18;
                            bytes.extend_from_slice(&extra[at..at + 18]);
                        }
                        work.blocks.push((112, bytes));
                    }
                }
            }
            self.replace_anchors(index, order.iter().map(|e| e.at).collect(), records)?;
            if slot != StorySlot::Main {
                companions.push((slot, old.len(), order));
            }
        }
        // A removed marker at the end of the body would otherwise appear
        // at the first CP of the following story during its dependency check.
        let mut added = 0;
        for (slot, count, order) in companions {
            added += self.carry_notes(work, slot, count, &order)?;
        }
        Ok(added)
    }

    /// FBKF links independently ordered starts and ends. Preserve the
    /// remaining flags and the opaque extra bytes of each STTB entry.
    fn carry_ranges(
        &mut self,
        original: &Self,
        work: &mut Splices,
        starts: &CpTable,
        order: &[Entry],
        tags: &mut HashMap<u32, u32>,
    ) -> Result<()> {
        let (ends, names) = if starts.index == PLCFBKF {
            (PLCFBKL, 21)
        } else {
            (PLCFATNBKL, annotation_bookmarks::FIB_INDEX)
        };
        let raw = self.table_slice(names)?.ok_or_else(invalid)?;
        let count = usize::from(u16_at(raw, 2)?);
        let extra = usize::from(u16_at(raw, 4)?);
        if u16_at(raw, 0)? != 0xffff
            || count + 1 != starts.cps.len()
            || order.len() > annotation_bookmarks::MAX_ENTRIES
            || (ends == PLCFATNBKL && extra != 10)
        {
            return Err(invalid());
        }
        let mut entries = Vec::with_capacity(count);
        let mut cursor = 6;
        let mut free_tags = 1..=i32::MAX as u32;
        for _ in 0..count {
            let n = usize::from(u16_at(raw, cursor)?);
            let end = cursor + 2 + 2 * n + extra;
            let entry = raw.get(cursor..end).ok_or_else(invalid)?;
            if ends == PLCFATNBKL {
                if n != 0 {
                    return Err(invalid());
                }
                tags.insert(u32_at(entry, 4)?, 0);
            }
            entries.push(entry);
            cursor = end;
        }
        let old = &original.anchor_table(ends)?.cps;
        if old.len() != count + 1 {
            return Err(invalid());
        }
        let mut tail = Vec::with_capacity(order.len());
        let mut bytes = raw[..6].to_vec();
        bytes[2..4].copy_from_slice(&(order.len() as u16).to_le_bytes());
        let mut records = Vec::with_capacity(order.len() * 4);
        for (i, e) in order.iter().enumerate() {
            let offset = 4 * e.index;
            let end = usize::from(u16_at(&starts.records, offset)?);
            let len = old
                .get(end)
                .and_then(|v| v.checked_sub(starts.cps[e.index]))
                .ok_or_else(invalid)?;
            tail.push((e.at.checked_add(len).ok_or_else(invalid)?, i));
            records.extend_from_slice(&starts.records[offset..offset + 4]);
            bytes.extend_from_slice(entries[e.index]);
            if e.duplicate {
                // Only nonnegative signed tags identify ranges in ATRD.
                let next_tag = free_tags
                    .find(|id| !tags.contains_key(id))
                    .ok_or_else(invalid)?;
                let at = bytes.len() - 8;
                tags.insert(u32_at(&bytes, at)?, next_tag);
                bytes[at..at + 4].copy_from_slice(&next_tag.to_le_bytes());
            }
        }
        bytes.extend_from_slice(&raw[cursor..]);
        tail.sort_unstable();
        for (j, &(_, i)) in tail.iter().enumerate() {
            records[4 * i..4 * i + 2].copy_from_slice(&(j as u16).to_le_bytes());
        }
        if order.is_empty() {
            put_fib_pair(&mut self.word, names, 0, 0)?;
        } else {
            work.blocks.push((names, bytes));
        }
        self.replace_anchors(starts.index, order.iter().map(|e| e.at).collect(), records)?;
        self.replace_anchors(ends, tail.iter().map(|e| e.0).collect(), Vec::new())
    }

    // Replace just the changed interval in the companion story, in one
    // splice. A note's own fields use story-relative coordinates.
    fn carry_notes(
        &mut self,
        work: &mut Splices,
        slot: StorySlot,
        count: usize,
        order: &[Entry],
    ) -> Result<usize> {
        let mut first = 0;
        while first < count
            && order
                .get(first)
                .is_some_and(|e| e.index == first && !e.duplicate)
        {
            first += 1;
        }
        if first == count && order.len() == count {
            return Ok(0);
        }
        let mut last = count;
        let mut limit = order.len();
        while last > first
            && limit > first
            && order[limit - 1].index == last - 1
            && !order[limit - 1].duplicate
        {
            last -= 1;
            limit -= 1;
        }
        let bounds = self.story_bounds(slot)?;
        let (origin, end) = self.story_range(slot as usize)?;
        if bounds.len() != count + 2 || bounds[count] > end - origin {
            return Err(invalid());
        }
        let (start, stop) = (origin + bounds[first], origin + bounds[last]);
        if self
            .row_dependency(CpRange { start, end: stop }, false, None)
            .is_some()
            || self.deletes_tracked_text(start, stop)?
        {
            return Err(invalid());
        }
        let fields = super::parse_cp_table(&self.word, &self.table, slot.fields(), 2)?;
        let mut text = StoryText::default();
        let mut new = bounds[..=first].to_vec();
        for e in &order[first..limit] {
            let (a, b) = (bounds[e.index], bounds[e.index + 1]);
            let base = text.len()?;
            self.capture_text(&mut text, origin + a, origin + b)?;
            if let Some(t) = &fields {
                let from = t.cps.partition_point(|&cp| cp < a);
                let to = t.cps.partition_point(|&cp| cp < b).min(t.records.len() / 2);
                for i in from..to {
                    text.fields.push((
                        base + (t.cps[i] - a),
                        [t.records[2 * i], t.records[2 * i + 1]],
                    ));
                }
            }
            new.push(bounds[first] + text.len()?);
        }
        let length = text.len()?;
        for &cp in &bounds[last + 1..] {
            new.push(
                cp.checked_sub(stop - start)
                    .and_then(|n| n.checked_add(length))
                    .ok_or_else(invalid)?,
            );
        }
        // The splice must not shift boundaries within the old interval.
        Self::put_story_bounds(work, slot, vec![0, bounds[count + 1]]);
        self.splice_checked(work, slot, 0, (start, stop), &text)?;
        Self::put_story_bounds(work, slot, new);
        if order.is_empty() {
            self.drop_empty_story(work, slot)?;
        }
        Ok(length as usize)
    }
}
