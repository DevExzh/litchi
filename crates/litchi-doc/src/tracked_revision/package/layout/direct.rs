//! Preserve the sequence of single-paragraph PAPX writes while staging
//! only the page and bin table that each assignment appends.

use crate::tracked_revision::PapxRun;

use super::{
    PLCFBTE_PAPX, Result, RevisionEditor, SectionBounds, align512, append_table_block,
    build_papx_pages, fib_pair, papx_table_state, parse_bte, slice,
};

impl RevisionEditor {
    /// The paragraph runs as the pages store them. After an insertion or a
    /// move the list in memory still has a gap where the page stretches the
    /// preceding run over it.
    pub(crate) fn stored_paragraph_runs(&self) -> Result<Vec<PapxRun>> {
        super::super::parse_papx(&self.word, &self.table)
    }

    pub(crate) fn swap_paragraph_runs(&mut self, runs: Vec<PapxRun>) -> Vec<PapxRun> {
        std::mem::replace(&mut self.papx, runs)
    }

    /// The caller checked private ownership of one piece. Leave splits at
    /// physical gaps and pending character writes to the general writer.
    pub(crate) fn stage_direct_page(
        &mut self,
        start: u32,
        begin: u32,
        limit: u32,
        after: &[u8],
    ) -> Result<bool> {
        if self.chpx_dirty {
            return Ok(false);
        }
        if let Some(previous) = start.checked_sub(1) {
            let (a, b) = self.character_interval(previous)?;
            if super::super::containing_papx(&self.papx, a).is_none_or(|run| run.end != b) {
                return Ok(false);
            }
        }
        let (bounds, pages) = parse_bte(&self.word, &self.table, PLCFBTE_PAPX)?;
        let page = bounds.partition_point(|&end| end < limit);
        if page == 0 || page > pages.len() {
            return Ok(false);
        }
        let (first, last) = (bounds[page - 1], bounds[page]);
        let from = self.papx.partition_point(|run| run.end <= first);
        let to = self.papx.partition_point(|run| run.start < last);
        let mut runs = self.papx[from..to].to_vec();
        let slot = runs.partition_point(|run| run.end <= begin);
        if runs.first().is_none_or(|run| run.start != first)
            || runs.last().is_none_or(|run| run.end != last)
            || runs.windows(2).any(|pair| pair[0].end != pair[1].start)
            || runs
                .get(slot)
                .is_none_or(|run| run.start > begin || run.end != limit)
        {
            return Ok(false);
        }
        runs[slot].replace_grpprl(after.to_vec(), papx_table_state(after)?);
        let built = build_papx_pages(&runs)?;
        let base = align512(self.word.len())?;
        let (offset, size) = fib_pair(&self.word, PLCFBTE_PAPX)?;
        let plc = slice(&self.table, offset, size, "PlcfBtePapx")?;
        // Preserve all untouched page numbers, including reserved bits.
        let boundary = (page - 1) * 4;
        let number = bounds.len() * 4 + boundary;
        let mut next = Vec::with_capacity(plc.len() + (built.len() - 1) * 8);
        next.extend_from_slice(&plc[..boundary]);
        for p in &built {
            next.extend(p.start.to_le_bytes());
        }
        next.extend_from_slice(&plc[boundary + 4..number]);
        for i in 0..built.len() {
            let Ok(pn @ 1..=0x003F_FFFF) = u32::try_from(base / 512 + i) else {
                return Ok(false);
            };
            next.extend(pn.to_le_bytes());
        }
        next.extend_from_slice(&plc[number + 4..]);
        // Fall back before a stream or package limit so the ordinary
        // publication reports that error on the assignment that caused it.
        let limits = self.package.limits();
        let word = base + built.len() * 512;
        let table = self.table.len() + next.len();
        if word.max(table) as u64 > limits.max_stream_size.min(u64::from(u32::MAX))
            || (self.source.len() + word + table) as u64 > limits.max_total_size
        {
            return Ok(false);
        }
        self.protection_policy.authorize(self.protection)?;
        append_table_block(&mut self.word, &mut self.table, PLCFBTE_PAPX, &next)?;
        self.word.resize(base, 0);
        for p in built {
            self.word.extend(p.bytes);
        }
        self.papx[from + slot] = runs.swap_remove(slot);
        self.section_bounds = SectionBounds::Rewritten;
        self.release_retained_render();
        Ok(true)
    }
}
