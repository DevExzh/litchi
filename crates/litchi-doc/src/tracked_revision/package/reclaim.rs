//! Space at the ends of the streams that an edit writes anew.
//!
//! Every edit appends its formatting pages and position tables. When the
//! ones they replace are the last bytes of their stream, they are cut off
//! first, so that a file does not grow by all of them with each edit.

use super::{
    CLX, PLCFBTE_CHPX, PLCFBTE_PAPX, PLCFSED, PapxRun, Result, RevisionEditor, SectionBounds,
    corrupted, fib_pair, put_fib_pair, slice,
};
use crate::tracked_revision::codec::{FIB_FC_LCB, parse_bte, u16_at};

const PAGE: usize = 512;

/// How many paragraph pages were cut off: the last entries of their bin
/// table.
#[derive(Clone, Copy, Debug, Default)]
pub(super) struct Reclaimed(usize);

impl RevisionEditor {
    /// Whether an earlier edit of the same transaction wrote the last pages.
    pub(super) fn is_rewritten(&self) -> bool {
        self.section_bounds == SectionBounds::Rewritten
    }

    /// Make room for text that a later edit of a transaction appends. The
    /// first edit leaves everything the source has in its place.
    pub(super) fn begin_append(&mut self) -> Result<Option<(Reclaimed, Vec<PapxRun>)>> {
        if !self.is_rewritten() {
            return Ok(None);
        }
        let mut runs = Vec::new();
        Ok(Some((self.reclaim_pages(&mut runs)?, runs)))
    }

    /// Write the character pages, and paragraph pages that cover the text
    /// appended since `begin_append`.
    pub(super) fn finish_append(
        &mut self,
        appending: Option<(Reclaimed, Vec<PapxRun>)>,
        appended: Vec<PapxRun>,
    ) -> Result<()> {
        let Some((reclaimed, mut runs)) = appending else {
            self.rewrite_chpx()?;
            return self.cover_appended_runs(appended);
        };
        let plc = self.papx_bin_table(reclaimed)?;
        self.reclaim_tables(&[])?;
        self.rewrite_chpx()?;
        self.papx.extend(appended.iter().cloned());
        self.papx.sort_by_key(|run| run.start);
        runs.extend(appended);
        self.write_appended_papx(&mut runs, &plc)?;
        self.own_pages = true;
        Ok(())
    }

    /// Cut the character pages at the end of `WordDocument`, all of which
    /// the caller writes again, and the last paragraph pages, whose runs
    /// move to `runs`.
    pub(super) fn reclaim_pages(&mut self, runs: &mut Vec<PapxRun>) -> Result<Reclaimed> {
        // An attached glossary document can have pages of its own.
        if u16_at(&self.word, 8)? != 0 || !self.word.len().is_multiple_of(PAGE) {
            return Ok(Reclaimed(0));
        }
        let (_, characters) = parse_bte(&self.word, &self.table, PLCFBTE_CHPX)?;
        let (fcs, paragraphs) = parse_bte(&self.word, &self.table, PLCFBTE_PAPX)?;
        let mut end = self.word.len() / PAGE;
        let mut kept = paragraphs.len();
        loop {
            let page = end - 1;
            // The first paragraph page keeps the bin table from being empty.
            if kept > 1 && paragraphs[kept - 1] as usize == page {
                kept -= 1;
            } else if !characters.iter().any(|&number| number as usize == page) {
                break;
            }
            end = page;
        }
        // A paragraph run can reach one unused unit past its text.
        let characters_end = self.chpx.iter().map(|run| run.end).max();
        let text = self.papx.iter().map(|run| run.end).max();
        let text = text.max(characters_end).unwrap_or(0);
        if (end * PAGE) < text as usize {
            return Ok(Reclaimed(0));
        }
        let first = fcs[kept];
        if kept < paragraphs.len() {
            runs.extend(self.papx.iter().filter(|run| run.start >= first).cloned());
        }
        self.word.truncate(end * PAGE);
        self.cut_padding(text as usize);
        self.spare_pages = self.unused(characters);
        Ok(Reclaimed(paragraphs.len() - kept))
    }

    /// Cut the zeros that an earlier edit wrote between its text, which ends
    /// at `end`, and its pages.
    fn cut_padding(&mut self, end: usize) {
        let sections = self
            .cp_tables
            .iter()
            .filter(|table| table.index == PLCFSED)
            .flat_map(|table| table.records.chunks_exact(12));
        if self.is_rewritten()
            && self.word.len() - end < PAGE
            && self.word[end..].iter().all(|&byte| byte == 0)
            && sections.into_iter().all(|record| {
                let at = u32::from_le_bytes([record[2], record[3], record[4], record[5]]);
                at == u32::MAX || (at as usize) < end
            })
        {
            self.word.truncate(end);
        }
    }

    /// The pages that the next character pages can take the place of. The
    /// ones that this edit did not write keep their bytes.
    pub(super) fn take_spare_pages(&mut self) -> Vec<u32> {
        let mut pages = std::mem::take(&mut self.spare_pages);
        if pages.is_empty()
            && self.own_pages
            && u16_at(&self.word, 8).is_ok_and(|page| page == 0)
            && let Ok((_, numbers)) = parse_bte(&self.word, &self.table, PLCFBTE_CHPX)
        {
            pages = self.unused(numbers);
        }
        pages
    }

    /// Pages of `numbers` that are still there, the first one last, or none
    /// before an edit has written them.
    fn unused(&self, mut numbers: Vec<u32>) -> Vec<u32> {
        if !self.is_rewritten() {
            return Vec::new();
        }
        numbers.retain(|&number| (number as usize + 1) * PAGE <= self.word.len());
        numbers.reverse();
        numbers
    }

    /// The bin table of the paragraph pages that are left.
    pub(super) fn papx_bin_table(&self, reclaimed: Reclaimed) -> Result<Vec<u8>> {
        let (offset, length) = fib_pair(&self.word, PLCFBTE_PAPX)?;
        let plc = slice(&self.table, offset, length, "PlcfBtePapx")?;
        if plc.len() < 12 || (plc.len() - 4) % 8 != 0 {
            return Err(corrupted("PlcfBtePapx shape is invalid"));
        }
        let pages = (plc.len() - 4) / 8;
        let kept = pages - reclaimed.0;
        let mut table = plc[..(kept + 1) * 4].to_vec();
        table.extend_from_slice(&plc[(pages + 1) * 4..][..kept * 4]);
        Ok(table)
    }

    /// Write a bin table over the one of the same length that this edit
    /// wrote.
    pub(super) fn replace_bin_table(&mut self, index: usize, plc: &[u8]) -> Result<bool> {
        let (offset, length) = fib_pair(&self.word, index)?;
        if !self.own_pages || length as usize != plc.len() || u16_at(&self.word, 8)? != 0 {
            return Ok(false);
        }
        let start = offset as usize;
        let Some(old) = self.table.get_mut(start..start + plc.len()) else {
            return Ok(false);
        };
        old.copy_from_slice(plc);
        Ok(true)
    }

    /// Cut the tables at the end of the table stream that the caller writes
    /// again: the text pieces, the position tables, the bin tables and the
    /// ones `also` names.
    pub(super) fn reclaim_tables(&mut self, also: &[usize]) -> Result<()> {
        let count = usize::from(u16_at(&self.word, FIB_FC_LCB - 2)?);
        let replaced = |index: usize| {
            matches!(index, CLX | PLCFBTE_CHPX | PLCFBTE_PAPX)
                || also.contains(&index)
                || self.cp_tables.iter().any(|table| table.index == index)
        };
        let mut blocks = Vec::new();
        let mut kept = 0;
        for index in 0..count {
            let (offset, length) = fib_pair(&self.word, index)?;
            if length == 0 {
                continue;
            }
            let (offset, end) = (offset as usize, offset as usize + length as usize);
            if replaced(index) {
                blocks.push((offset, end));
            } else {
                kept = kept.max(end);
            }
        }
        blocks.sort_unstable();
        // The caller holds what these name.
        put_fib_pair(&mut self.word, PLCFBTE_CHPX, 0, 0)?;
        put_fib_pair(&mut self.word, PLCFBTE_PAPX, 0, 0)?;
        let mut length = self.table.len();
        while let Some((offset, end)) = blocks.pop()
            && end == length
            && offset >= kept
        {
            length = offset;
        }
        self.table.truncate(length);
        Ok(())
    }
}
