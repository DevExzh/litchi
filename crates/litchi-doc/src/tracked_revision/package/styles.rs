//! Publish the stylesheet separately so no other FIB range moves.
use super::{Result, RevisionEditor, append_table_block};
use crate::parts::styles::StyleSheet;
use std::collections::HashMap;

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

/// The first user of every style the text or a list refers to.
pub(crate) struct StyleUsers {
    named: HashMap<u16, String>,
    // A modifier that maps style numbers can reach any style.
    any: Option<String>,
}

impl StyleUsers {
    pub(crate) fn of(&self, index: u16) -> Option<&str> {
        self.named
            .get(&index)
            .or(self.any.as_ref())
            .map(String::as_str)
    }

    fn add(&mut self, index: u16, user: impl FnOnce() -> String) {
        self.named.entry(index).or_insert_with(user);
    }
}

impl RevisionEditor {
    pub(crate) fn style_users(&self) -> Result<StyleUsers> {
        use super::FileInformationBlock;
        use crate::sprm_operations as op;
        use crate::tracked_revision::codec::{papx_grpprl, strict_grpprl};
        let mut users = StyleUsers {
            named: HashMap::new(),
            any: None,
        };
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
            let user = || {
                format!(
                    "paragraph {} may use this style",
                    marks + u32::from(unit == 12)
                )
            };
            users.add(super::u16_at(&run.grpprl, 0)?, user);
            for s in papx_grpprl(&run.grpprl[2..])?.iter() {
                match (s.opcode, s.operand_word()) {
                    (
                        op::SPRM_P_ISTD_PERMUTE
                        | op::SPRM_P_HUGE_PAPX
                        | op::SPRM_P_ISTD_LIST_PERMUTE,
                        _,
                    ) => {
                        users.any.get_or_insert_with(user);
                    },
                    (op::SPRM_P_ISTD | op::SPRM_C_ISTD, Some(index)) => users.add(index, user),
                    _ => {},
                }
            }
        }
        let mut chpx = self.chpx.iter().collect::<Vec<_>>();
        chpx.sort_by_key(|run| run.start);
        for piece in &self.pieces {
            if piece.prm[0] & 1 != 0 {
                users.any.get_or_insert_with(|| {
                    format!(
                        "text at character {} has modifiers that may use this style",
                        piece.start
                    )
                });
            }
            let width = if piece.unicode { 2 } else { 1 };
            let end = piece.fc + (piece.end - piece.start) * width;
            let first = chpx.partition_point(|r| r.end <= piece.fc);
            for run in chpx[first..].iter().take_while(|r| r.start < end) {
                let user = || {
                    let cp = piece.start + run.start.saturating_sub(piece.fc) / width;
                    format!("run at character {cp} may use this style")
                };
                for s in strict_grpprl(&run.grpprl)?.iter() {
                    match (s.opcode, s.operand_word()) {
                        (op::SPRM_C_ISTD_PERMUTE, _) => {
                            users.any.get_or_insert_with(user);
                        },
                        (op::SPRM_C_ISTD, Some(index)) => users.add(index, user),
                        _ => {},
                    }
                }
            }
        }
        let lists = crate::parts::numbering::ListTables::parse(
            &FileInformationBlock::parse(&self.word)?,
            &self.table,
        )?;
        for i in 0..lists.structures().len() {
            for index in lists
                .metadata()
                .definition(i)
                .into_iter()
                .flat_map(|d| d.style_links.iter().flatten())
            {
                users.add(index.get(), || {
                    format!("list definition {i} uses this style")
                });
            }
        }
        Ok(users)
    }
}
