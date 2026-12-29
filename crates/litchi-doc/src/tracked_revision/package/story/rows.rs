//! Whole row marks and the references that accompany their text.
use super::super::{PLCFANDREF, PLCFATNBKF, PLCFATNBKL, PLCFBKF, PLCFBKL, PLCFSED, PLCFTCH};
use super::{PLCFFLD_MOM, Result, RevisionEditor, StoryText};
use crate::CpRange;

impl StoryText {
    /// Both cell and row terminators are paragraphs ending in a bell.
    pub(crate) fn table_mark(&mut self, editor: &RevisionEditor, cp: u32) -> Result<()> {
        self.text("\u{7}", &editor.character_grpprl_at(cp)?);
        let end = self.len()?;
        self.paragraphs
            .push((end - self.closed, editor.paragraph_grpprl(cp)?));
        self.closed = end;
        Ok(())
    }
}

impl RevisionEditor {
    /// PlcfTch caches table delimiters. Its old boundaries are obsolete
    /// after a structural edit and are not anchors ([MS-DOC] 2.8.29).
    pub(crate) fn table_candidate(&self) -> Result<Self> {
        let mut candidate = self.clone();
        if let Some(t) = candidate.cp_tables.iter_mut().find(|t| t.index == PLCFTCH) {
            *t = super::super::undefined_table_char_cache(self.main_ccp)?;
        } else if candidate.stale_table_char_cache {
            candidate
                .cp_tables
                .push(super::super::undefined_table_char_cache(self.main_ccp)?);
            candidate.stale_table_char_cache = false;
        }
        Ok(candidate)
    }

    /// A main-story field has its own PLC, separate from the story-relative
    /// field tables of notes and headers.
    pub(crate) fn capture_row(&self, range: CpRange) -> Result<StoryText> {
        let mut text = self.capture_story(range.start, range.end)?;
        for (cp, record) in self.main_field_markers() {
            if range.contains(cp) {
                text.fields.push((cp - range.start, record));
            }
        }
        Ok(text)
    }

    /// A point reference can be the very first character of a row. The end
    /// of a range belonging to the previous paragraph may also be there.
    pub(crate) fn row_dependency(&self, range: CpRange) -> Option<&'static str> {
        for table in &self.cp_tables {
            if matches!(table.index, PLCFFLD_MOM | PLCFTCH)
                || super::super::advisory::is_advisory(table.index)
            {
                continue;
            }
            let mut starts = table.cps.iter().take(table.cps.len().saturating_sub(1));
            // Range ends are exclusive. An insertion at the end of a
            // bookmark would otherwise extend it over the whole new row.
            let hit = if let Some(&(_, ends, size)) =
                super::RANGE_PAIRS.iter().find(|p| p.0 == table.index)
            {
                let ends = self.cp_tables.iter().find(|p| p.index == ends);
                starts
                    .zip(table.records.chunks_exact(size))
                    .any(|(&from, rec)| {
                        let index = usize::from(u16::from_le_bytes([rec[0], rec[1]]));
                        let Some(&to) =
                            ends.and_then(|t| t.cps.get(index).filter(|_| index + 1 < t.cps.len()))
                        else {
                            return true;
                        };
                        from > to
                            || if range.is_empty() {
                                from < range.start && range.start <= to
                            } else {
                                range.contains(from) || (from < range.start && to > range.start)
                            }
                    })
            } else {
                let include_start = !matches!(table.index, PLCFSED | PLCFBKL | PLCFATNBKL);
                starts.any(|&cp| range.contains(cp) && (include_start || cp != range.start))
            };
            if hit {
                return Some(match table.index {
                    2 | 46 => "note",
                    PLCFANDREF | PLCFATNBKF | PLCFATNBKL => "comment",
                    PLCFBKF | PLCFBKL => "bookmark",
                    40 => "drawing",
                    PLCFSED => "section break",
                    _ => "position-dependent record",
                });
            }
        }
        None
    }
}
