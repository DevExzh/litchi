//! Publish the stylesheet separately so no other FIB range moves.
use super::{Result, RevisionEditor, append_table_block};
use crate::parts::styles::StyleSheet;

impl RevisionEditor {
    pub(crate) fn publish_styles(&mut self, data: &[u8]) -> Result<()> {
        StyleSheet::parse_data(data, 0, crate::Leniency::Strict)?;
        let mut candidate = self.clone();
        append_table_block(&mut candidate.word, &mut candidate.table, 1, data)?;
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }
}

impl RevisionEditor {
    pub(crate) fn style_user(&self, index: u16) -> Result<Option<String>> {
        use super::FileInformationBlock;
        use crate::sprm_operations as op;
        use crate::tracked_revision::codec::{papx_grpprl, strict_grpprl};
        // FKPs also cover abandoned storage. Only live pieces select a
        // CHPX, and only paragraph marks select a PAPX.
        let end = self.pieces.last().map_or(0, |p| p.end);
        let mut marks = 0;
        for (cp, unit) in self.decode_text_range(0, end)?.encode_utf16().enumerate() {
            // A section mark can end a run of paragraph formatting, but
            // does not start another paragraph for the reader.
            match unit {
                7 | 13 => marks += 1,
                12 => {},
                _ => continue,
            }
            let cp = u32::try_from(cp)
                .map_err(|_error| super::corrupted("paragraph position overflow"))?;
            let run = self.paragraph_papx_at(cp)?;
            if super::u16_at(&run.grpprl, 0)? == index
                || papx_grpprl(&run.grpprl[2..])?.iter().any(|s| {
                    matches!(
                        s.opcode,
                        op::SPRM_P_ISTD_PERMUTE
                            | op::SPRM_P_HUGE_PAPX
                            | op::SPRM_P_ISTD_LIST_PERMUTE
                    ) || matches!(s.opcode, op::SPRM_P_ISTD | op::SPRM_C_ISTD)
                        && s.operand_word() == Some(index)
                })
            {
                return Ok(Some(format!(
                    "paragraph {} may use this style",
                    marks + u32::from(unit == 12)
                )));
            }
        }
        for piece in &self.pieces {
            let width = if piece.unicode { 2 } else { 1 };
            let end = piece.fc + (piece.end - piece.start) * width;
            let first = self.chpx.partition_point(|r| r.end <= piece.fc);
            for run in self.chpx[first..].iter().take_while(|r| r.start < end) {
                if strict_grpprl(&run.grpprl)?.iter().any(|s| {
                    s.opcode == op::SPRM_C_ISTD_PERMUTE
                        || s.opcode == op::SPRM_C_ISTD && s.operand_word() == Some(index)
                }) {
                    let cp = piece.start + run.start.saturating_sub(piece.fc) / width;
                    return Ok(Some(format!("run at character {cp} may use this style")));
                }
            }
        }
        let lists = crate::parts::numbering::ListTables::parse(
            &FileInformationBlock::parse(&self.word)?,
            &self.table,
        )?;
        for i in 0..lists.structures().len() {
            if lists
                .metadata()
                .definition(i)
                .is_some_and(|d| d.style_links.iter().flatten().any(|v| v.get() == index))
            {
                return Ok(Some(format!("list definition {i} uses this style")));
            }
        }
        Ok(None)
    }
}
