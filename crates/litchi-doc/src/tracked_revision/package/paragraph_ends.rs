//! Keep the paragraph boundaries of the PAPX tables equal to those of the
//! text.
//!
//! Word does not look for paragraph marks. It ends a paragraph where a PAPX
//! run ends inside or at the end of a piece ([MS-DOC] 2.4.2), so the run of
//! a piece that stops in the middle of a paragraph has to reach past the
//! piece. The unused unit after such a piece belongs to that run.

use super::{
    FcRun, PapxRun, RawPiece, Result, RevisionEditor, align2, containing_papx, corrupted,
    properties::split_papx, u32_at,
};

/// The byte width of one unit in `piece`.
const fn width(piece: &RawPiece) -> u32 {
    if piece.unicode { 2 } else { 1 }
}

impl RevisionEditor {
    /// A CHPX shared with visible text is a typing format. A separate run
    /// starting on the paragraph mark belongs only to the mark.
    pub(crate) fn typing_grpprl(&self, cp: u32) -> Result<Vec<u8>> {
        let fc = self.fc_at_cp(cp)?;
        let index = self.chpx.partition_point(|r| r.end <= fc);
        if (self.chpx.get(index).is_some_and(|r| r.start == fc)
            || super::containing_piece(&self.pieces, cp).is_some_and(|p| p.start == cp))
            && let Some(&unit) = super::read_units(&self.word, &self.pieces, cp, cp + 1)?.first()
            && self.ends_paragraph(cp, unit)
        {
            return Ok(Vec::new());
        }
        self.character_grpprl_at(cp)
    }

    /// Word uses the trailing CR after all subdocuments for the final
    /// paragraph. Replace only the character properties a mark can own.
    pub(crate) fn sync_document_character_mark(&mut self) -> Result<()> {
        use crate::sprm_operations::*;
        static MARK: &[u16] = &[
            SPRM_C_ISTD,
            SPRM_C_F_BOLD,
            SPRM_C_F_ITALIC,
            SPRM_C_F_STRIKE,
            SPRM_C_HPS,
            SPRM_C_ICO,
            SPRM_C_CV,
            SPRM_C_KUL,
            SPRM_C_ICO_HIGHLIGHT,
            SPRM_C_F_BI_DI,
            SPRM_C_HPS_KERN,
            SPRM_C_F_BOLD_BI,
            SPRM_C_F_ITALIC_BI,
            SPRM_C_HPS_BI,
            SPRM_C_DXA_SPACE,
            SPRM_C_RG_FTC0,
            SPRM_C_RG_FTC1,
            SPRM_C_RG_FTC2,
            SPRM_C_FTC_BI,
            SPRM_C_IDCT_HINT,
            SPRM_C_LID_BI,
            0x486d,
            0x486e,
            0x4873,
            0x4874,
        ];
        let Some(cp) = self.document_mark() else {
            return Ok(());
        };
        self.materialize_final_mark();
        let body = self.character_grpprl_at(self.main_ccp - 1)?;
        let last = self.character_grpprl_at(cp)?;
        if body == last {
            return Ok(());
        }
        let wanted = super::select_sprms(&body, MARK)?;
        if wanted != super::select_sprms(&last, MARK)? {
            self.stage_character_sprms(cp, cp + 1, MARK, &wanted, true)?;
        }
        Ok(())
    }

    /// End text just appended to `WordDocument`. Text that stops inside its
    /// paragraph gets one unused unit. Returns the end of its PAPX run.
    pub(super) fn end_appended_text(&mut self) -> u32 {
        let ended = self
            .word
            .last_chunk()
            .is_some_and(|unit| matches!(u16::from_le_bytes(*unit), 0x000D | 0x0007));
        if !ended {
            self.word.extend_from_slice(&[0, 0]);
        }
        // Publication refuses a longer stream.
        u32::try_from(self.word.len()).unwrap_or(u32::MAX)
    }

    /// The end of the coverage of the PAPX bin table `plc` when no live text lies between
    /// it and `fc`, otherwise `fc`. A run that starts there leaves no hole
    /// between two pages of the PAPX table.
    pub(super) fn papx_coverage_end(&self, plc: &[u8], fc: u32) -> Result<u32> {
        let end = u32_at(plc, plc.len().saturating_sub(4) / 8 * 4)?;
        let live = self.pieces.iter().any(|piece| {
            piece.fc < fc && piece.fc + (piece.end - piece.start) * width(piece) > end
        });
        Ok(if live { fc } else { end.min(fc) })
    }

    /// Give the final mark of a document with notes, headers, comments or
    /// text boxes the PAPX of the last body paragraph. Word shows that
    /// paragraph with the properties of the final mark, and writes the same
    /// properties to both. Returns whether the run list changed.
    pub(super) fn sync_final_mark(&mut self) -> bool {
        let Some(piece) = self.pieces.last() else {
            return false;
        };
        if piece.end <= self.main_ccp || self.main_ccp == 0 {
            return false;
        }
        let first = piece.fc + (piece.end - 1 - piece.start) * width(piece);
        let (Ok(body), Some(last)) = (
            self.paragraph_papx_at(self.main_ccp - 1),
            containing_papx(&self.papx, first),
        ) else {
            return false;
        };
        if body.grpprl == last.grpprl {
            return false;
        }
        let mut run = body.clone();
        split_papx(&mut self.papx, first);
        let index = self.papx.partition_point(|run| run.start < first);
        (run.start, run.end) = (first, self.papx[index].end);
        self.papx[index] = run;
        true
    }

    /// Repair the open ends of files that earlier versions edited, and
    /// update the final mark. The caller writes the character runs, and the
    /// stream sizes when this returns true.
    pub(super) fn settle_paragraph_ends(&mut self) -> Result<bool> {
        let mut moved = Vec::new();
        // From the last piece on, so that a split keeps the other indexes.
        for index in (0..self.pieces.len().saturating_sub(1)).rev() {
            if let Some(run) = self.move_open_end(index)? {
                moved.push(run);
            }
        }
        let repaired = !moved.is_empty();
        if repaired {
            self.chpx_dirty = true;
            self.cover_appended_runs(moved)?;
            self.append_clx_and_cp_tables()?;
        }
        let stale = self.sync_final_mark();
        if stale {
            self.rewrite_papx()?;
        }
        Ok(repaired || stale)
    }

    /// Move the end of a piece whose PAPX run ends with it in the middle of
    /// a paragraph, and return the run of the moved text.
    fn move_open_end(&mut self, index: usize) -> Result<Option<PapxRun>> {
        let mut piece = self.pieces[index].clone();
        let width = width(&piece);
        let limit = piece.fc + (piece.end - piece.start) * width;
        let last = limit - width;
        let Some(run) = containing_papx(&self.papx, last).filter(|run| run.end <= limit) else {
            return Ok(None);
        };
        let unit = u16::from(self.word[last as usize])
            | u16::from(self.word[limit as usize - 1]) << (8 * (width - 1));
        if self.ends_paragraph(piece.end - 1, unit) {
            return Ok(None);
        }
        let mut run = run.clone();
        // Only the text of the open paragraph moves.
        let kept = run.start.saturating_sub(piece.fc).div_ceil(width);
        let from = piece.fc + kept * width;
        let to = align2(self.word.len())?;
        self.word.resize(to, 0);
        self.word.extend_from_within(from as usize..limit as usize);
        self.word.extend_from_slice(&[0, 0]);
        run.end = u32::try_from(self.word.len())
            .map_err(|_error| corrupted("moved text FC exceeds u32"))?;
        run.start = run.end - 2 - (limit - from);
        let shift = run.start - from;
        for i in 0..self.chpx.len() {
            let chpx = &self.chpx[i];
            if chpx.start < limit && from < chpx.end {
                let copy = FcRun {
                    start: chpx.start.max(from) + shift,
                    end: chpx.end.min(limit) + shift,
                    grpprl: chpx.grpprl.clone(),
                };
                self.chpx.push(copy);
            }
        }
        piece.start += kept;
        piece.fc = run.start;
        if kept == 0 {
            self.pieces[index] = piece;
        } else {
            self.pieces[index].end = piece.start;
            self.pieces.insert(index + 1, piece);
        }
        Ok(Some(run))
    }
}
