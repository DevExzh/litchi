//! Publish the stylesheet separately so no other FIB range moves.
use super::{Result, RevisionEditor, append_table_block};
use crate::parts::styles::StyleSheet;

impl RevisionEditor {
    pub(crate) fn publish_styles(&mut self, data: &[u8]) -> Result<()> {
        StyleSheet::parse_data(data, 0, crate::Leniency::Strict)?;
        self.publish_table(1, data)
    }

    // Append a checked table and point its FIB entry at it.
    #[inline(never)]
    pub(super) fn publish_table(&mut self, index: usize, data: &[u8]) -> Result<()> {
        let mut candidate = self.clone();
        append_table_block(&mut candidate.word, &mut candidate.table, index, data)?;
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }
}

#[derive(Clone, Copy)]
enum User {
    Paragraph(u32),
    Run(u32),
    List(u32),
}

/// The first user of every style the text or a list refers to.
pub(crate) struct StyleUsers {
    // Indexed by style. The last slot holds a modifier that maps style
    // numbers and so can reach any style.
    first: Vec<Option<User>>,
}

const ANY: u16 = 0xfff;

impl StyleUsers {
    pub(crate) fn of(&self, index: u16) -> Option<String> {
        let user = self.first[usize::from(index & ANY)].or(self.first[usize::from(ANY)])?;
        let (kind, at) = match user {
            User::Paragraph(at) => ("paragraph", at),
            User::Run(at) => ("run at character", at),
            User::List(at) => ("list definition", at),
        };
        Some(format!("{kind} {at} may use this style"))
    }

    fn add(&mut self, index: u16, user: User) {
        self.first[usize::from(index & ANY)].get_or_insert(user);
    }

    #[inline(never)]
    fn scan(&mut self, group: &crate::sprm::Grpprl<'_>, user: User) {
        use crate::sprm_operations as op;
        for s in group.iter() {
            match s.opcode {
                op::SPRM_P_ISTD_PERMUTE
                | op::SPRM_P_HUGE_PAPX
                | op::SPRM_P_ISTD_LIST_PERMUTE
                | op::SPRM_C_ISTD_PERMUTE => self.add(ANY, user),
                op::SPRM_P_ISTD | op::SPRM_C_ISTD => {
                    self.add(s.operand_word().unwrap_or(ANY), user);
                },
                _ => {},
            }
        }
    }
}

impl RevisionEditor {
    pub(crate) fn style_users(&self) -> Result<StyleUsers> {
        use crate::tracked_revision::codec::{papx_grpprl, strict_grpprl};
        let mut users = StyleUsers {
            first: vec![None; usize::from(ANY) + 1],
        };
        // FKPs also cover abandoned storage. Only live pieces select a
        // CHPX, and only paragraph marks select a PAPX.
        let end = self.pieces.last().map_or(0, |p| p.end);
        let mut marks = 0;
        for (cp, unit) in self.decode_text_range(0, end)?.encode_utf16().enumerate() {
            // A section mark can end a run of paragraph formatting, but
            // does not start another paragraph for the reader.
            if matches!(unit, 7 | 12 | 13) {
                let run = self.paragraph_papx_at(cp as u32)?;
                let user = User::Paragraph(marks + 1);
                marks += u32::from(unit != 12);
                users.add(super::u16_at(&run.grpprl, 0)?, user);
                users.scan(&papx_grpprl(&run.grpprl[2..])?, user);
            }
        }
        let sorted = self.chpx.is_sorted_by_key(|run| run.start);
        for piece in &self.pieces {
            if piece.prm[0] & 1 != 0 {
                users.add(ANY, User::Run(piece.start));
            }
            let width = if piece.unicode { 2 } else { 1 };
            let end = piece.fc + (piece.end - piece.start) * width;
            let first = if sorted {
                self.chpx.partition_point(|run| run.end <= piece.fc)
            } else {
                0
            };
            for run in &self.chpx[first..] {
                if run.start < end && run.end > piece.fc {
                    let cp = piece.start + run.start.saturating_sub(piece.fc) / width;
                    users.scan(&strict_grpprl(&run.grpprl)?, User::Run(cp));
                } else if sorted {
                    break;
                }
            }
        }
        let lists = crate::parts::numbering::ListTables::parse(
            &super::FileInformationBlock::parse(&self.word)?,
            &self.table,
        )?;
        for i in 0..lists.structures().len() {
            if let Some(list) = lists.metadata().definition(i) {
                for index in list.style_links.iter().flatten() {
                    users.add(index.get(), User::List(i as u32));
                }
            }
        }
        Ok(users)
    }
}
