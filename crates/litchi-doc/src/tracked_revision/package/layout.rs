//! Copy-on-write PAPX pages for ordinary paragraph layout changes.

use super::{
    PLCFBTE_PAPX, PapxRun, Result, RevisionEditor, SectionBounds, align512, append_table_block,
    build_papx_pages, corrupted, fib_pair, slice, u16_at, u32_at,
};
use crate::tracked_revision::codec::{papx_table_state, parse_bte};

impl RevisionEditor {
    /// Map every character, including the CR, to exclusively owned physical
    /// ranges. A later story can alias the same bytes even when CPs are
    /// disjoint. An attached glossary has its own piece table.
    fn layout_ranges(
        &self,
        start: u32,
        end: u32,
        before: &[u8],
    ) -> Result<Option<Vec<(u32, u32)>>> {
        if u16_at(&self.word, 8)? != 0 || start >= end || end > self.main_ccp {
            return Ok(None);
        }
        let mut pieces = self.fc_intervals(0, self.pieces.last().map_or(0, |p| p.end))?;
        pieces.sort_unstable();
        let header = super::FileInformationBlock::parse(&self.word)?
            .minimum_serialized_size()
            .ok_or_else(|| corrupted("truncated DOC header"))?;
        if pieces.first().is_none_or(|&(fc, _)| (fc as usize) < header)
            || pieces.windows(2).any(|w| w[0].1 > w[1].0)
            || self.cp_tables.iter().any(|table| {
                table.index == super::PLCFSED && table.cps.iter().any(|&cp| start < cp && cp < end)
            })
        {
            return Ok(None);
        }
        let mut ranges = self.fc_intervals(start, end)?;
        ranges.sort_unstable();
        for &(first, last) in &ranges {
            let mut at = first;
            let index = self.papx.partition_point(|run| run.end <= first);
            for run in &self.papx[index..] {
                if run.start > at || run.grpprl != before {
                    return Ok(None);
                }
                at = run.end;
                if at >= last {
                    break;
                }
            }
            if at < last {
                return Ok(None);
            }
        }
        Ok(Some(ranges))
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
        if self.section_bounds == SectionBounds::InvalidSource {
            return Err(corrupted(
                "paragraph layout requires valid original FIB and stream bounds",
            ));
        }
        if self.section_bounds == SectionBounds::Unchecked {
            super::properties::validate_section_streams(&self.word, &self.table)?;
        }
        let Some(ranges) = self.layout_ranges(start, end, before)? else {
            return Ok(false);
        };
        if before == after {
            return Ok(true);
        }
        let (bounds, pages) = parse_bte(&self.word, &self.table, PLCFBTE_PAPX)?;
        let (offset, size) = fib_pair(&self.word, PLCFBTE_PAPX)?;
        let plc = slice(&self.table, offset, size, "PlcfBtePapx")?;
        // Readers scan forward until a PAPX end falls inside a piece.
        // The preceding CR can be in a different piece, followed by a
        // physical gap covered by the same run. End that run at the CR
        // or the new formatting can appear on both paragraphs.
        let mut stored = super::parse_papx(&self.word, &self.table)?;
        let mut previous_end = None;
        if let Some(previous) = start.checked_sub(1) {
            let (a, b) = self.fc_intervals(previous, start)?[0];
            let Some(run) = super::containing_papx(&stored, a) else {
                return Ok(false);
            };
            if run.end < b {
                return Ok(false);
            }
            if run.end != b {
                previous_end = Some(b);
                super::properties::split_papx(&mut stored, b);
            }
        }
        let mut candidate = self.clone();
        let base = align512(candidate.word.len())?;
        candidate.word.resize(base, 0);
        let mut fcs = Vec::new();
        let mut numbers = Vec::new();
        for (index, window) in bounds.windows(2).enumerate() {
            let (first, last) = (window[0], window[1]);
            let left = ranges.partition_point(|&(_, b)| b <= first);
            let right = ranges.partition_point(|&(a, _)| a < last);
            if left == right && !previous_end.is_some_and(|fc| first < fc && fc < last) {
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
            let updated = split_layout(runs, &ranges[left..right], after)?;
            for page in build_papx_pages(&updated)? {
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
        candidate.commit()?;
        *self = candidate;
        Ok(true)
    }
}

/// Split at the physical boundaries, leaving each neighbour's PAPX and
/// paragraph height intact. One paragraph may span several pieces.
fn split_layout(runs: &[PapxRun], ranges: &[(u32, u32)], after: &[u8]) -> Result<Vec<PapxRun>> {
    let state = papx_table_state(after)?;
    let mut output = Vec::new();
    for run in runs {
        let mut start = run.start;
        let index = ranges.partition_point(|&(_, end)| end <= start);
        for &(a, b) in &ranges[index..] {
            if a >= run.end {
                break;
            }
            if start < a {
                let mut left = run.clone();
                left.start = start;
                left.end = a;
                output.push(left);
            }
            start = b.min(run.end);
            output.push(PapxRun::new(
                a.max(run.start),
                start,
                after.to_vec(),
                state,
                run.phe,
            ));
        }
        if start < run.end {
            let mut right = run.clone();
            right.start = start;
            output.push(right);
        }
    }
    Ok(output)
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
    fn shared_text_or_conflicting_piece_layout_has_no_unique_target() {
        let mut edit = editor();
        let original = edit.paragraph_grpprl(3).unwrap();
        let mut alias = edit.pieces[0].clone();
        alias.start = 4;
        alias.end = 8;
        edit.pieces.push(alias);
        assert!(edit.layout_ranges(0, 4, &original).unwrap().is_none());
        edit.pieces.pop();
        let middle = edit.fc_at_cp(2).unwrap();
        super::super::properties::split_papx(&mut edit.papx, middle);
        edit.papx[0].grpprl.extend_from_slice(&[0x05, 0x24, 1]);
        assert!(edit.layout_ranges(0, 4, &original).unwrap().is_none());
    }
}
