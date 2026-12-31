//! Whole row marks and the references that accompany their text.
use super::super::{PLCFANDREF, PLCFATNBKF, PLCFATNBKL, PLCFBKF, PLCFBKL, PLCFSED, PLCFTCH};
use super::{PLCFFLD_MOM, Result, RevisionEditor, StoryText};
use crate::CpRange;

impl StoryText {
    /// The paragraphs before the final outer row mark, including nested cells.
    pub(crate) fn cell_layouts_mut(&mut self) -> impl Iterator<Item = &mut Vec<u8>> {
        let cells = self.paragraphs.len().saturating_sub(1);
        self.paragraphs[..cells]
            .iter_mut()
            .map(|(_, layout)| layout)
    }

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
    /// Update only the final row mark of a captured span. External property
    /// lists belong to this candidate and are published with the splice.
    pub(crate) fn install_row_layout(
        &mut self,
        text: &mut StoryText,
        layout: Vec<u8>,
        appended: &[u8],
    ) -> Result<()> {
        let (_, mark) = text
            .paragraphs
            .last_mut()
            .ok_or_else(|| super::corrupted("missing row mark"))?;
        *mark = layout;
        if !appended.is_empty() {
            self.data_mut().extend_from_slice(appended);
        }
        Ok(())
    }

    /// Resolve the depth of a boundary in the staged pieces. A nested row can
    /// end in a CR or a bell, and its depth may be stored in the Data stream.
    pub(crate) fn table_depth_at_mark(&self, cp: u32) -> Result<u32> {
        use crate::parts::{pap::ParagraphProperties, pap_bin_table::PapBinTable};
        use crate::tracked_revision::codec::papx_grpprl;

        let body = self
            .paragraph_papx_at(cp)?
            .grpprl
            .get(2..)
            .ok_or_else(|| super::corrupted("PAPX has no style index"))?;
        let parsed = papx_grpprl(body)?;
        let expanded = PapBinTable::expand_parsed_indirections(
            body,
            parsed,
            self.data(),
            &mut Default::default(),
            0,
        )?;
        let direct = match expanded.as_deref() {
            Some(data) => papx_grpprl(data)?,
            None => parsed,
        };
        Ok(ParagraphProperties::direct_table_marks(direct, papx_grpprl(&[])?)?.table_depth())
    }

    /// Determine whether the paragraph coming to `at` from `next` would
    /// leave a nested table before the first visible outer row.
    pub(crate) fn exposes_nested_table(&self, at: u32, next: u32) -> Result<bool> {
        if at != 0 && self.table_depth_at_mark(at - 1)? != 0 {
            return Ok(false);
        }
        let Some(mark) = self.story_mark_after(next)? else {
            return Ok(false);
        };
        Ok(self.table_depth_at_mark(mark)? > 1)
    }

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
        let mut text = StoryText::default();
        self.capture_text(&mut text, range.start, range.end)?;
        for (cp, record) in self.main_field_markers() {
            if range.contains(cp) {
                text.fields.push((cp - range.start, record));
            }
        }
        Ok(text)
    }

    /// A point reference can be the very first character of a row. The end
    /// of a range belonging to the previous paragraph may also be there.
    pub(crate) fn row_dependency(
        &self,
        range: CpRange,
        transfer: bool,
        swap: Option<CpRange>,
    ) -> Option<&'static str> {
        for table in &self.cp_tables {
            if (transfer && matches!(table.index, 2 | 46 | PLCFANDREF | PLCFBKL | PLCFATNBKL | 40))
                || matches!(table.index, PLCFFLD_MOM | PLCFTCH)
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
                        if table.index == PLCFBKF
                            && swap.is_some_and(|span| from <= span.start && to >= span.end)
                        {
                            return false;
                        }
                        if transfer
                            && matches!(table.index, PLCFBKF | PLCFATNBKF)
                            && range.contains(from)
                            && from <= to
                            && to <= range.end
                        {
                            return false;
                        }
                        from > to
                            || if range.is_empty() {
                                from < range.start
                                    && (range.start < to
                                        || (range.start == to
                                            && !(transfer
                                                && matches!(table.index, PLCFBKF | PLCFATNBKF))))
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
