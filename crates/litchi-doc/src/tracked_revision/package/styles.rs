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
    pub(crate) fn check_style_users(&self, index: u16) -> Result<()> {
        use super::{FileInformationBlock, corrupted};
        use crate::sprm_operations as op;
        use crate::tracked_revision::codec::{papx_grpprl, strict_grpprl};
        for run in &self.papx {
            if super::u16_at(&run.grpprl, 0)? == index
                || papx_grpprl(&run.grpprl[2..])?.iter().any(|s| {
                    matches!(
                        s.opcode,
                        op::SPRM_P_ISTD_PERMUTE
                            | op::SPRM_P_HUGE_PAPX
                            | op::SPRM_P_ISTD_LIST_PERMUTE
                    ) || matches!(s.opcode, op::SPRM_C_ISTD | op::SPRM_P_ISTD)
                        && s.operand_word() == Some(index)
                })
            {
                return Err(corrupted(format!(
                    "paragraph formatting at file offset {} may use this style",
                    run.start
                )));
            }
        }
        for run in &self.chpx {
            if strict_grpprl(&run.grpprl)?.iter().any(|s| {
                s.opcode == op::SPRM_C_ISTD_PERMUTE
                    || s.opcode == op::SPRM_C_ISTD && s.operand_word() == Some(index)
            }) {
                return Err(corrupted(format!(
                    "run formatting at file offset {} may use this style",
                    run.start
                )));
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
                return Err(corrupted(format!("list definition {i} uses this style")));
            }
        }
        Ok(())
    }
}
