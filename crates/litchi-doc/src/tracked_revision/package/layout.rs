//! Physical ownership checks for run and paragraph formatting, and copy-on-write PAPX pages.

mod character;
mod direct;

pub(super) use character::ordered;

use super::{
    PLCFBTE_PAPX, Result, RevisionEditor, SectionBounds, align512, append_table_block,
    build_papx_pages, corrupted, fib_pair, slice, u16_at, u32_at,
};
use crate::tracked_revision::codec::{papx_table_state, parse_bte};

struct PrivateRange {
    first: u32,
    last: u32,
    pieces: Vec<(u32, u32)>,
}

impl RevisionEditor {
    /// A private physical interval for an ordinary main-story range.
    /// This includes fast saves only when the CLX has no piece modifiers,
    /// every piece owns distinct bytes and the target lies in one piece.
    fn private_text_range(&self, start: u32, end: u32) -> Result<Option<PrivateRange>> {
        self.private_range_in_story(start, end, self.main_ccp)
    }

    fn private_range_in_story(
        &self,
        start: u32,
        end: u32,
        limit: u32,
    ) -> Result<Option<PrivateRange>> {
        if u16_at(&self.word, 8)? != 0 || start >= end || end > limit {
            return Ok(None);
        }
        let mut pieces = self.fc_intervals(0, self.pieces.last().map_or(0, |p| p.end))?;
        pieces.sort_unstable();
        let header = super::FileInformationBlock::parse(&self.word)?
            .minimum_serialized_size()
            .ok_or_else(|| corrupted("truncated DOC header"))?;
        if pieces.first().is_none_or(|&(fc, _)| (fc as usize) < header)
            || pieces.windows(2).any(|w| w[0].1 > w[1].0)
            || self.crosses_section(start, end)
        {
            return Ok(None);
        }
        let spans = self.fc_intervals(start, end)?;
        let &[(first, last)] = spans.as_slice() else {
            return Ok(None);
        };
        Ok(Some(PrivateRange {
            first,
            last,
            pieces,
        }))
    }

    pub(crate) fn crosses_section(&self, start: u32, end: u32) -> bool {
        self.cp_tables.iter().any(|table| {
            table.index == super::PLCFSED && table.cps.iter().any(|&cp| start < cp && cp < end)
        })
    }

    /// Range-specific checks after a previous assignment proved that the
    /// document's pieces and CHPX gaps are safe for run formatting.
    pub(crate) fn can_format_next_run(&self, start: u32, end: u32) -> Result<bool> {
        Ok(start < end
            && end <= self.main_ccp
            && super::containing_piece(&self.pieces, start).is_some_and(|piece| end <= piece.end)
            && !self.crosses_section(start, end)
            && self.same_run_properties(start, end)?
            && !self.has_special_character_format(start, end)?)
    }

    pub(crate) fn can_format_run(&self, start: u32, end: u32) -> Result<bool> {
        Ok(self.can_format_story_run(start, end, self.main_ccp)?
            && self.same_run_properties(start, end)?)
    }

    pub(crate) fn can_format_story_run(&self, start: u32, end: u32, limit: u32) -> Result<bool> {
        // A note or cell uses an exact snapshot for undo. The CHPX splice
        // transforms each stored group separately, even for a single reader run.
        Ok(self.owns_story_text(start, end, limit)?
            && !self.has_special_character_format(start, end)?)
    }

    /// Whether no other text shares the stored characters of `start..end`.
    pub(crate) fn owns_story_text(&self, start: u32, end: u32, limit: u32) -> Result<bool> {
        if u16_at(&self.word, 2)? < 0x00C1
            || u16_at(&self.word, 10)? & 0x8100 != 0
            || self.section_bounds == SectionBounds::InvalidSource
            || self.unmodeled_cp_tables.contains(&super::PLCFFLD_MOM)
        {
            return Ok(false);
        }
        let Some(range) = self.private_range_in_story(start, end, limit)? else {
            return Ok(false);
        };
        // The FKP builder extends the preceding run across gaps. Staged
        // appends can leave padding between old and new FCs. A gap is safe
        // only when it covers no live text in any story.
        for pair in self.chpx.windows(2) {
            let (left, right) = (pair[0].end, pair[1].start);
            if left == right {
                continue;
            }
            let index = range.pieces.partition_point(|&(_, limit)| limit <= left);
            if left > right
                || range
                    .pieces
                    .get(index)
                    .is_some_and(|&(first, _)| first < right)
            {
                return Ok(false);
            }
        }
        if self.section_bounds == SectionBounds::Unchecked {
            super::properties::validate_section_streams(&self.word, &self.table)?;
        }
        Ok(true)
    }

    /// A PAPX boundary inside a piece is interpreted as a paragraph end
    /// ([MS-DOC] 2.4.2). Require the entire paragraph, including its CR,
    /// in one piece and one private run. Physical gaps before or after the
    /// paragraph are safe only when they contain no other live text.
    fn layout_range(&self, start: u32, end: u32, before: &[u8]) -> Result<Option<(u32, u32)>> {
        let Some(PrivateRange {
            first,
            last,
            pieces,
        }) = self.private_text_range(start, end)?
        else {
            return Ok(None);
        };
        Ok(self
            .private_layout(first, last, &pieces)
            .filter(|run| run.grpprl == before)
            .map(|_| (first, last)))
    }

    fn private_layout(
        &self,
        first: u32,
        last: u32,
        pieces: &[(u32, u32)],
    ) -> Option<&super::PapxRun> {
        let run = super::containing_papx(&self.papx, first)?;
        let start = pieces.partition_point(|&(_, b)| b <= run.start);
        let shared = pieces[start..]
            .iter()
            .take_while(|&&(a, _)| a < run.end)
            .any(|&(a, b)| a.max(run.start) < first || b.min(run.end) > last);
        (run.end >= last && !shared).then_some(run)
    }

    fn character_interval(&self, cp: u32) -> Result<(u32, u32)> {
        let first = self.fc_at_cp(cp)?;
        let width = if super::containing_piece(&self.pieces, cp).is_some_and(|p| p.unicode) {
            2
        } else {
            1
        };
        let last = first
            .checked_add(width)
            .ok_or_else(|| corrupted("paragraph mark FC overflow"))?;
        Ok((first, last))
    }

    // LibreOffice sometimes ends the CHPX table immediately before the
    // final CR. Only that single uncovered mark has implicit default CHPX.
    pub(super) fn implicit_final_mark(&self) -> Option<super::FcRun> {
        let cp = self.pieces.last()?.end.checked_sub(1)?;
        let (start, end) = self.character_interval(cp).ok()?;
        if self.chpx.last()?.end != start
            || !matches!(
                self.word.get(start as usize..end as usize),
                Some([13] | [13, 0])
            )
        {
            return None;
        }
        Some(super::FcRun {
            start,
            end,
            grpprl: Vec::new(),
        })
    }

    /// Cover the implicit trailing CR before appending any new runs or
    /// addressing it as the owner of the final paragraph's formatting.
    pub(crate) fn materialize_final_mark(&mut self) {
        if let Some(mark) = self.implicit_final_mark() {
            self.chpx.push(mark);
        }
    }

    /// A single cell delimiter. For a huge PAPX the caller checks the two
    /// table flags in the referenced list before editing it.
    pub(crate) fn row_mark_properties(&self, mark: u32) -> Result<Option<&[u8]>> {
        if mark >= self.main_ccp {
            return Ok(None);
        }
        let (first, last) = self.character_interval(mark)?;
        let bytes = self.word.get(first as usize..last as usize);
        Ok(super::containing_papx(&self.papx, first)
            .filter(|r| {
                matches!(bytes, Some([7] | [7, 0]))
                    && ((r.in_table() && r.row_end())
                        || r.grpprl.get(2..4)
                            == Some(&crate::sprm_operations::SPRM_P_HUGE_PAPX.to_le_bytes()))
            })
            .map(|r| r.grpprl.as_slice()))
    }

    pub(crate) fn replace_row_layouts(
        &mut self,
        rows: &[(u32, Vec<u8>)],
        appended: &[u8],
    ) -> Result<bool> {
        self.check_layout_bounds()?;
        let Some(&(first, _)) = rows.first() else {
            return Ok(true);
        };
        // The piece ownership check covers all stories. A single CP can
        // never contain an interior section boundary.
        let Some(range) = self.private_text_range(first, first + 1)? else {
            return Ok(false);
        };
        let mut changes = Vec::with_capacity(rows.len());
        for (mark, after) in rows {
            let (begin, limit) = self.character_interval(*mark)?;
            if self.private_layout(begin, limit, &range.pieces).is_none() {
                return Ok(false);
            }
            changes.push((*mark, begin, limit, after.as_slice()));
        }
        self.write_layouts(&changes, appended, None)
    }

    /// Check ownership while the caller still knows the batch item. The
    /// piece map stays valid until the group publishes its layout changes.
    pub(crate) fn plan_paragraph_layout(
        &self,
        slot: usize,
        start: u32,
        mark: u32,
        pieces: &mut Vec<(u32, u32)>,
        spans: &mut Vec<(u32, u32, u32, usize)>,
    ) -> Result<bool> {
        if pieces.is_empty() {
            self.check_layout_bounds()?;
            let limit = self.pieces.last().map_or(0, |p| p.end);
            let Some(range) = self.private_range_in_story(start, start + 1, limit)? else {
                return Ok(false);
            };
            *pieces = range.pieces;
        }
        if self.cp_tables.iter().any(|t| {
            t.index == super::PLCFSED
                && t.cps
                    .get(t.cps.partition_point(|&cp| cp <= start))
                    .is_some_and(|&cp| cp <= mark)
        }) {
            return Ok(false);
        }
        if let Some(previous) = start.checked_sub(1) {
            let (first, last) = self.character_interval(previous)?;
            if super::containing_papx(&self.papx, first).is_none_or(|r| r.end < last) {
                return Ok(false);
            }
        }
        // Word takes the PAPX at the mark ([MS-DOC] 2.4.6.1), while
        // LibreOffice also consumes the PAPX covering each text piece.
        // Update all the private copies together, preserving piece ends.
        let original = self.paragraph_papx_at(mark)?;
        let mut cp = start;
        while cp <= mark {
            let Some(piece) = super::containing_piece(&self.pieces, cp) else {
                return Ok(false);
            };
            let end = piece.end.min(mark + 1);
            let begin = self.fc_at_cp(cp)?;
            let (_, limit) = self.character_interval(end - 1)?;
            let Some(run) = self.private_layout(begin, limit, pieces) else {
                return Ok(false);
            };
            if run.grpprl != original.grpprl {
                return Ok(false);
            }
            // A run inside the paragraph keeps its end past the piece.
            let limit = if end <= mark { run.end } else { limit };
            spans.push((start, begin, limit, slot));
            cp = end;
        }
        Ok(true)
    }

    /// Append only the pages intersecting the selected paragraph and a
    /// replacement PlcfBtePapx. The old pages may contain shared offsets.
    /// Return false for a target without unique, uniform PAPX coverage.
    pub(crate) fn replace_paragraph_layout(
        &mut self,
        start: u32,
        end: u32,
        before: &[u8],
        after: &[u8],
    ) -> Result<bool> {
        self.check_layout_bounds()?;
        let Some((begin, limit)) = self.layout_range(start, end, before)? else {
            return Ok(false);
        };
        if before == after {
            return Ok(true);
        }
        self.write_layouts(&[(start, begin, limit, after)], &[], None)
    }

    fn check_layout_bounds(&self) -> Result<()> {
        if self.section_bounds == SectionBounds::InvalidSource {
            return Err(corrupted(
                "paragraph layout requires valid original FIB and stream bounds",
            ));
        }
        if self.section_bounds == SectionBounds::Unchecked {
            super::properties::validate_section_streams(&self.word, &self.table)?;
        }
        Ok(())
    }

    /// Build one set of physical boundaries, then repack each affected
    /// page once, including when several row marks share the page.
    pub(crate) fn write_layouts(
        &mut self,
        changes: &[(u32, u32, u32, &[u8])],
        appended: &[u8],
        lists: Option<&crate::parts::numbering::ListChanges>,
    ) -> Result<bool> {
        let (bounds, pages) = parse_bte(&self.word, &self.table, PLCFBTE_PAPX)?;
        let (offset, size) = fib_pair(&self.word, PLCFBTE_PAPX)?;
        let plc = slice(&self.table, offset, size, "PlcfBtePapx")?;
        let original = super::parse_papx(&self.word, &self.table)?;
        let mut cuts = Vec::with_capacity(changes.len());
        for &(start, begin, limit, after) in changes {
            cuts.push((limit, Some((begin, after))));
            // End a preceding paragraph at its mark when the run
            // extends over a gap between pieces.
            if let Some(previous) = start.checked_sub(1) {
                let (a, b) = self.character_interval(previous)?;
                let Some(run) = super::containing_papx(&original, a) else {
                    return Ok(false);
                };
                if run.end < b {
                    return Ok(false);
                }
                if run.end != b {
                    cuts.push((b, None));
                }
            }
        }
        // A preceding mark can itself be an edited paragraph. Its new
        // properties already establish the boundary needed by its neighbour.
        cuts.sort_unstable_by_key(|&(end, change)| (end, change.is_none()));
        cuts.dedup_by_key(|cut| cut.0);
        let mut cuts = cuts.into_iter().peekable();
        let mut stored = Vec::with_capacity(original.len());
        let mut dirty = vec![false; pages.len()];
        let mut page = 0;
        for mut run in original {
            while let Some((end, change)) = cuts.next_if(|&(end, _)| end <= run.end) {
                if end <= run.start {
                    return Ok(false);
                }
                while bounds.get(page + 1).is_some_and(|&b| b < end) {
                    page += 1;
                }
                let Some(touched) = dirty.get_mut(page) else {
                    return Ok(false);
                };
                *touched = true;
                let mut part = run.clone();
                part.end = end;
                if let Some((begin, after)) = change {
                    if part.start > begin {
                        return Ok(false);
                    }
                    part.replace_grpprl(after.to_vec(), papx_table_state(after)?);
                }
                stored.push(part);
                run.start = end;
            }
            if run.start < run.end {
                stored.push(run);
            }
        }
        if cuts.next().is_some() {
            return Ok(false);
        }
        let mut candidate = self.clone();
        if let Some(lists) = lists.filter(|l| !l.added.is_empty()) {
            let mut records = candidate.list_records()?;
            lists.extend(&mut records)?;
            candidate.put_list_records(&records)?;
        }
        let base = align512(candidate.word.len())?;
        candidate.word.resize(base, 0);
        let mut fcs = Vec::new();
        let mut numbers = Vec::new();
        for (index, window) in bounds.windows(2).enumerate() {
            let (first, last) = (window[0], window[1]);
            if !dirty[index] {
                fcs.extend_from_slice(&first.to_le_bytes());
                numbers
                    .extend_from_slice(&u32_at(plc, (pages.len() + 1 + index) * 4)?.to_le_bytes());
                continue;
            }
            let from = stored.partition_point(|r| r.end <= first);
            let to = stored.partition_point(|r| r.start < last);
            let runs = &stored[from..to];
            if runs.first().is_none_or(|run| run.start != first)
                || runs.windows(2).any(|pair| pair[0].end != pair[1].start)
            {
                return Ok(false);
            }
            for page in build_papx_pages(runs)? {
                let pn = u32::try_from(candidate.word.len() / 512)
                    .ok()
                    .filter(|pn| *pn <= 0x003F_FFFF)
                    .ok_or_else(|| corrupted("PAPX page number exceeds 22 bits"))?;
                fcs.extend_from_slice(&page.start.to_le_bytes());
                numbers.extend_from_slice(&pn.to_le_bytes());
                candidate.word.extend_from_slice(&page.bytes);
            }
        }
        fcs.extend_from_slice(&bounds[pages.len()].to_le_bytes());
        fcs.extend_from_slice(&numbers);
        append_table_block(
            &mut candidate.word,
            &mut candidate.table,
            PLCFBTE_PAPX,
            &fcs,
        )?;
        candidate.papx = super::parse_papx(&candidate.word, &candidate.table)?;
        // Include any pending character pages in cbMac and validate the
        // serialized piece and formatting tables before publishing.
        candidate.section_bounds = SectionBounds::Rewritten;
        if !appended.is_empty() {
            candidate.data_mut().extend_from_slice(appended);
        }
        candidate.commit()?;
        *self = candidate;
        Ok(true)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::tracked_revision::Limits;

    fn editor() -> RevisionEditor {
        let mut writer = crate::Builder::new();
        writer.add_paragraph("one").unwrap();
        let mut bytes = std::io::Cursor::new(Vec::new());
        writer.build().unwrap().write_to(&mut bytes).unwrap();
        RevisionEditor::open(bytes.into_inner(), Limits::default()).unwrap()
    }

    #[test]
    fn a_missing_final_mark_does_not_extend_the_last_text_effect() {
        let mut edit = editor();
        let end = edit.fc_at_cp(3).unwrap();
        let last = edit.chpx.last_mut().unwrap();
        last.end = end;
        last.grpprl = vec![0x35, 0x08, 1];
        let copy = edit
            .template_paragraph(3, "two\r".encode_utf16().collect())
            .unwrap();
        edit.insert_paragraph_copy(4, &copy).unwrap();
        let reopened = RevisionEditor::open(edit.finish().unwrap(), Limits::default()).unwrap();
        assert_eq!(reopened.character_grpprl_at(2).unwrap(), [0x35, 0x08, 1]);
        assert!(reopened.character_grpprl_at(3).unwrap().is_empty());
        assert!(reopened.character_grpprl_at(4).unwrap().is_empty());
    }

    #[test]
    fn appended_paragraph_does_not_extend_its_layout_across_the_preceding_mark() {
        let mut edit = editor();
        let copy = edit
            .template_paragraph(3, "two\r".encode_utf16().collect())
            .unwrap();
        edit.insert_paragraph_copy(4, &copy).unwrap();
        let before = edit.paragraph_grpprl(7).unwrap();
        let mut after = before.clone();
        after.extend_from_slice(&[0x61, 0x24, 1]);
        assert!(
            edit.replace_paragraph_layout(4, 8, &before, &after)
                .unwrap()
        );
        let reopened = RevisionEditor::open(edit.finish().unwrap(), Limits::default()).unwrap();
        let mark = reopened.fc_at_cp(3).unwrap();
        let prior = super::super::containing_papx(&reopened.papx, mark).unwrap();
        assert_eq!(prior.end, mark + 2);
        assert_eq!(prior.grpprl, before);
        assert_eq!(reopened.paragraph_grpprl(7).unwrap(), after);
        assert_eq!(reopened.papx_bin_table_mismatches().unwrap(), 0);
    }

    #[test]
    fn repeated_replacements_do_not_retain_a_second_word_stream_of_spare_capacity() {
        let mut edit = editor();
        let mut len = 3;
        for n in [24_000, 24_001, 24_002] {
            edit.replace_plain_texts(&[(0, len, &"a".repeat(n))])
                .unwrap();
            len = u32::try_from(n).unwrap();
            assert!(edit.word.capacity() <= edit.word.len() + 4096);
        }
    }

    #[test]
    fn padding_between_appended_paragraphs_belongs_to_the_later_one() {
        let mut edit = editor();
        for (at, text) in [(4, "two\r"), (8, "three\r")] {
            let copy = edit
                .template_paragraph(at - 1, text.encode_utf16().collect())
                .unwrap();
            edit.insert_paragraph_copy(at, &copy).unwrap();
        }
        edit.replace_plain_texts(&[(8, 13, "3"), (4, 7, "2"), (0, 3, "1")])
            .unwrap();
        let reopened = RevisionEditor::open(edit.finish().unwrap(), Limits::default()).unwrap();
        for mark in [1, 3, 5] {
            let fc = reopened.fc_at_cp(mark).unwrap();
            let run = super::super::containing_papx(&reopened.papx, fc).unwrap();
            assert_eq!(run.end, fc + 2);
        }
        for pair in reopened.papx.windows(2) {
            assert!(pair[0].end <= pair[1].start);
        }
        assert_eq!(reopened.papx_bin_table_mismatches().unwrap(), 0);
    }

    #[test]
    fn shared_text_or_conflicting_piece_layout_has_no_unique_target() {
        let mut edit = editor();
        let original = edit.paragraph_grpprl(3).unwrap();
        let mut alias = edit.pieces[0].clone();
        alias.start = 4;
        alias.end = 8;
        edit.pieces.push(alias);
        assert!(!edit.can_format_run(0, 3).unwrap());
        assert!(edit.layout_range(0, 4, &original).unwrap().is_none());
        edit.pieces.pop();
        let middle = edit.fc_at_cp(2).unwrap();
        super::super::properties::split_papx(&mut edit.papx, middle);
        edit.papx[0].grpprl.extend_from_slice(&[0x05, 0x24, 1]);
        assert!(edit.layout_range(0, 4, &original).unwrap().is_none());
    }
    #[test]
    fn run_effect_requires_a_modern_unencrypted_single_piece_range() {
        let mut edit = editor();
        assert!(edit.can_format_run(0, 3).unwrap());
        let original = edit.word.clone();
        for (offset, value) in [(2, 0x0065u16), (2, 0x0068), (10, 0x8200), (10, 0x0300)] {
            edit.word[offset..offset + 2].copy_from_slice(&value.to_le_bytes());
            assert!(!edit.can_format_run(0, 3).unwrap());
            edit.word.clone_from(&original);
        }
        let mut tail = edit.pieces[0].clone();
        tail.start = 2;
        tail.fc += 4;
        edit.pieces[0].end = 2;
        edit.pieces.push(tail);
        assert!(!edit.can_format_run(0, 3).unwrap());
    }

    #[test]
    fn one_papx_run_covering_several_marks_is_never_split_for_one_owner() {
        let mut writer = crate::Builder::new();
        for text in ["one", "two", "end"] {
            writer.add_paragraph(text).unwrap();
        }
        let mut bytes = std::io::Cursor::new(Vec::new());
        writer.build().unwrap().write_to(&mut bytes).unwrap();
        let mut edit = RevisionEditor::open(bytes.into_inner(), Limits::default()).unwrap();
        edit.papx[0].end = edit.papx.last().unwrap().end;
        edit.papx.truncate(1);
        edit.rewrite_papx().unwrap();
        edit.patch_sizes().unwrap();
        edit.commit().unwrap();
        let old = edit.word.clone();
        let before = edit.paragraph_grpprl(7).unwrap();
        let mut after = before.clone();
        after.extend_from_slice(&[0x05, 0x24, 1]);
        for start in [0, 4, 8] {
            assert!(
                !edit
                    .replace_paragraph_layout(start, start + 4, &before, &after)
                    .unwrap()
            );
            assert_eq!(edit.word, old);
        }
    }
}
