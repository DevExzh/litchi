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

impl RevisionEditor {
    /// Preserve direct relative toggles against the new paragraph styles.
    /// Validate the whole assignment before changing any CHPX. Two paragraphs
    /// can share one run only when they require the same compensation.
    pub(crate) fn preserve_emphasis(
        &mut self,
        changes: &[u8],
        sheet: &StyleSheet,
    ) -> std::result::Result<(), u8> {
        use crate::sprm_operations as op;
        let changed = changes.iter().fold(0, |mask, v| mask | v);
        if changed == 0 {
            return Ok(());
        }
        let mut patches = Vec::new();
        let mut character_styles = vec![None; changes.len()];
        let mut first = 0;
        for (i, run) in self.chpx.iter().enumerate() {
            let group = crate::sprm::Grpprl::parse(&run.grpprl).map_err(|_| changed)?;
            let mut slots = [None; 2];
            let mut fixed = 0;
            let mut relative = 0;
            for r in group.iter() {
                let pos = match r.opcode {
                    op::SPRM_C_ISTD => {
                        let id = r.operand_word().ok_or(changed)?;
                        let cache = character_styles.get_mut(usize::from(id)).ok_or(changed)?;
                        if cache.is_none() {
                            let (_, bytes) = sheet
                                .resolve_character_style_sprms(id)
                                .map_err(|_| changed)?;
                            let mut absolute = 0;
                            let mut toggle = 0;
                            for entry in crate::sprm::Grpprl::parse(&bytes)
                                .map_err(|_| changed)?
                                .iter()
                            {
                                let mask = match entry.opcode {
                                    op::SPRM_C_F_BOLD => 1,
                                    op::SPRM_C_F_ITALIC => 2,
                                    _ => continue,
                                };
                                if matches!(entry.operand_byte(), Some(0 | 1)) {
                                    absolute |= mask;
                                } else {
                                    toggle |= mask;
                                }
                            }
                            *cache = Some((absolute, toggle & !absolute));
                        }
                        (fixed, relative) = cache.ok_or(changed)?;
                        slots = [None; 2];
                        continue;
                    },
                    op::SPRM_C_ISTD_PERMUTE => return Err(changed),
                    op::SPRM_C_F_BOLD => 0,
                    op::SPRM_C_F_ITALIC => 1,
                    _ => continue,
                };
                if matches!(r.operand_byte(), Some(0 | 1)) {
                    fixed |= 1 << pos;
                }
                slots[pos] = Some(r.offset + 2);
            }
            for (pos, slot) in slots.into_iter().enumerate() {
                let bit = 1 << pos;
                if changed & !fixed & bit == 0 || (slot.is_none() && relative & bit == 0) {
                    continue;
                }
                while first < self.papx.len() && self.papx[first].end <= run.start {
                    first += 1;
                }
                let mut flip = None;
                let mut end = run.start;
                for pap in &self.papx[first..] {
                    if pap.start >= run.end {
                        break;
                    }
                    if pap.start > end {
                        return Err(bit);
                    }
                    let style = super::u16_at(&pap.grpprl, 0).map_err(|_| bit)?;
                    let affected = changes.get(usize::from(style)).ok_or(bit)? & bit != 0;
                    if flip.replace(affected).is_some_and(|v| v != affected) {
                        return Err(bit);
                    }
                    end = pap.end;
                }
                if end < run.end {
                    return Err(bit);
                }
                if flip == Some(true) {
                    // A shared character style can be relative to several
                    // different paragraphs. Do not change its other users.
                    patches.push((i, slot.ok_or(bit)?));
                }
            }
        }
        if !patches.is_empty() {
            if self.pieces.iter().any(|p| p.prm != [0, 0]) {
                return Err(changed);
            }
            for (i, at) in patches {
                self.chpx[i].grpprl[at] ^= 1;
            }
            self.chpx_dirty = true;
            self.changed = true;
            self.release_retained_render();
        }
        Ok(())
    }
}
