//! Paragraph-property, field, bookmark and section primitives of the
//! revision editor.
//!
//! Each primitive clones the editor, rewrites only the structures it owns
//! (a paragraph's PAPX, the main-story text and its `PlcffldMom` markers,
//! the standard bookmark tables, or one section's SEPX), appends the
//! rewritten tables to their streams and publishes the candidate once. Every
//! byte outside those structures is kept.

use super::{
    CpTable, FcRun, MAX_TEXT_UNITS, PLCFBKF, PLCFBKL, PLCFFLD_MOM, PLCFSED, PapxRun, Result,
    RevisionEditor, align2, append_table_block, containing_piece, corrupted, delete_piece_range,
    fib_pair, insert_piece, read_units, slice, u16_at, u32_at,
};
use crate::parts::fib::FileInformationBlock;
use crate::parts::styles::StyleSheet;
use crate::tracked_revision::codec::{papx_grpprl, papx_table_state};

/// `FibRgFcLcb97` index of the standard bookmark names, `SttbfBkmk`.
const STTBF_BKMK: usize = 21;
/// `sprmPHugePapx`: a PAPX stored in the Data stream, never edited here.
const SPRM_P_HUGE_PAPX: u16 = 0x6646;

/// One standard bookmark as the editor's tables store it.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) struct BookmarkRange {
    pub(crate) name: String,
    pub(crate) start: u32,
    pub(crate) end: u32,
}

impl RevisionEditor {
    pub(crate) fn group_with_style(group: &[u8], index: u16) -> Result<Vec<u8>> {
        let opcode = crate::sprm_operations::SPRM_C_ISTD;
        let [a, b] = opcode.to_le_bytes();
        let [lo, hi] = index.to_le_bytes();
        let operand = [a, b, lo, hi];
        super::replace_character_sprms(group, &[opcode], if index == 10 { &[] } else { &operand })
    }

    // The public Boolean setter has always searched the entire direct
    // CHPX for the last matching opcode and replaced all occurrences.
    // Keep that contract separate from verified assignment and patch replay.
    pub(crate) fn legacy_character_override(
        &self,
        start: u32,
        end: u32,
        opcode: u16,
    ) -> Result<Option<Option<bool>>> {
        let groups = self.character_groups(start, end)?;
        let mut uniform = None;
        for group in groups {
            let value = super::strict_sprms(group)?
                .iter()
                .rev()
                .find(|sprm| sprm.opcode == opcode)
                .and_then(crate::sprm::Sprm::operand_byte);
            let value = match value {
                Some(0) => Some(false),
                Some(1) => Some(true),
                Some(_) => return Ok(None),
                None => None,
            };
            match uniform {
                Some(previous) if previous != value => return Ok(None),
                Some(_) => {},
                None => uniform = Some(value),
            }
        }
        Ok(uniform)
    }

    pub(crate) fn set_legacy_character_override(
        &mut self,
        start: u32,
        end: u32,
        opcode: u16,
        value: Option<bool>,
    ) -> Result<()> {
        super::validate_range(
            start,
            end,
            self.pieces.last().map_or(self.main_ccp, |piece| piece.end),
        )?;
        let intervals = self.fc_intervals(start, end)?;
        // A body edit may stage hundreds of format changes before it renders
        // its candidate.  Keep the semantic CHPX model current for the next
        // validation, but defer the FKP rebuild and package publication until
        // the edit is rendered.  Cloning just this vector preserves the
        // operation's atomicity when a transformed group would exceed the
        // one-byte FKP limit without cloning the complete DOC owner.
        let mut chpx = self.chpx.clone();
        super::split_transform_chpx(&mut chpx, &intervals, |group| {
            let mut output = crate::tracked_revision::codec::retain_sprms(group, &[opcode])?;
            if let Some(enabled) = value {
                output.extend_from_slice(&opcode.to_le_bytes());
                output.push(u8::from(enabled));
            }
            if output.len() > 255 {
                return Err(corrupted("edited CHPX exceeds one-byte FKP limit"));
            }
            Ok(output)
        })?;
        self.chpx = chpx;
        self.chpx_dirty = true;
        self.changed = true;
        self.release_retained_render();
        Ok(())
    }

    /// Check each physical group against the staged properties. A literal
    /// after the last style switch is independent of the style hierarchy.
    /// Inherited and relative values need the full paragraph cascade.
    pub(crate) fn has_direct_character_value(
        &self,
        start: u32,
        end: u32,
        opcodes: &[u16],
        direct: &[u8],
    ) -> Result<bool> {
        use crate::formatting::{FormatChecks, resolution::resolve};
        use crate::sprm_operations as op;

        let toggle = match opcodes {
            [op::SPRM_C_F_BOLD] => Some(FormatChecks::BOLD),
            [op::SPRM_C_F_ITALIC] => Some(FormatChecks::ITALIC),
            [op::SPRM_C_F_VANISH] => Some(FormatChecks::HIDDEN),
            [op::SPRM_C_F_D_STRIKE] => Some(FormatChecks::DOUBLE_STRIKE),
            _ => None,
        };
        let mut baseline = None;
        let mut literal = None;
        for group in self.character_groups(start, end)? {
            let selected = super::select_sprms(group, opcodes)?;
            let Some(property) = toggle else {
                if selected != direct {
                    return Ok(false);
                }
                continue;
            };
            let source = if selected == direct {
                resolve(None, None, group, true)?
            } else {
                if baseline.is_none() {
                    baseline = self.toggle_baseline(start, end)?;
                }
                let Some((styles, paragraph)) = &baseline else {
                    return Ok(false);
                };
                resolve(Some(styles), Some(*paragraph), group, true)?
            };
            let direct_value = source.has_literal(property);
            if !direct_value && let Some((styles, index)) = &baseline {
                let (_, _, paragraph) = styles.resolve_paragraph_style_sprms(*index)?;
                let inline =
                    crate::parts::paragraph_extractor::cascade_character_properties_with_table(
                        Some(styles),
                        &[],
                        &paragraph,
                        &Default::default(),
                        group,
                    )?;
                if crate::formatting::resolution::toggle_values(&inline).contains(property)
                    != (direct[2] == 1)
                {
                    return Ok(false);
                }
            }
            if literal
                .replace(direct_value)
                .is_some_and(|prior| prior != direct_value)
                || !source.has_toggle_value(property, direct[2] == 1)
            {
                return Ok(false);
            }
        }
        Ok(true)
    }

    /// Stage each selected group's pattern independently. Keep the
    /// existing reversible Boolean edit when it emits the exact same bytes.
    pub(crate) fn stage_underline(
        &mut self,
        document: &crate::Document,
        start: u32,
        end: u32,
        pattern: crate::parts::chp::UnderlineStyle,
        staged_style: Option<u16>,
    ) -> Result<crate::formatting::underline::UnderlineEdit> {
        use crate::formatting::underline::UnderlineEdit;
        use crate::parts::chp::UnderlineStyle;
        use crate::sprm_operations::SPRM_C_KUL;
        let owner = document.formatting_paragraph_at(start)?;
        let table = match owner {
            Some(p) if p.in_table => document.formatting_table_at(start, p)?,
            _ => Vec::new(),
        };
        // Use the same paragraph and stylesheet as verification. A strict
        // second PAPX parse can reject a tolerated, unrelated list operand.
        let styles = document.stylesheet();
        let style = staged_style.or_else(|| owner.and_then(|p| p.style_index));
        let intervals = self.fc_intervals(start, end)?;
        let mut runs = self.chpx.clone();
        let mut semantic = matches!(pattern, UnderlineStyle::None | UnderlineStyle::Single)
            && self.uniform_underline_override(start, end)?.is_some();
        let mut changed = false;
        super::split_transform_chpx(&mut runs, &intervals, |group| {
            let ops = super::strict_sprms(group)?;
            let active = super::character_edit_start(&ops, &[SPRM_C_KUL])?;
            let next = crate::formatting::underline::set_pattern(
                styles, style, &table, group, &ops, active, pattern,
            )?;
            changed |= next != group;
            if semantic {
                let [lo, hi] = SPRM_C_KUL.to_le_bytes();
                let old = super::replace_character_sprms(
                    group,
                    &[SPRM_C_KUL],
                    &[lo, hi, pattern.wire_code()],
                )?;
                semantic = old == next;
            }
            Ok(next)
        })?;
        if !changed {
            return Ok(UnderlineEdit::Unchanged);
        }
        if semantic {
            return Ok(UnderlineEdit::Semantic);
        }
        self.chpx = runs;
        self.chpx_dirty = true;
        self.changed = true;
        self.release_retained_render();
        Ok(UnderlineEdit::Patched)
    }

    /// Writer displays only the last single/double strike operand. To
    /// clear double strike without clearing an existing single strike,
    /// restate single strike only when it is uniform in both projections.
    pub(crate) fn preserve_single_strike(&self, start: u32, end: u32) -> Result<bool> {
        use crate::formatting::{FormatChecks, resolution::resolve};
        let baseline = self.toggle_baseline(start, end)?;
        for group in self.character_groups(start, end)? {
            let span = resolve(
                baseline.as_ref().map(|(s, _)| s),
                baseline.as_ref().map(|(_, i)| *i),
                group,
                true,
            )?;
            if !span.toggles.matches(FormatChecks::STRIKE, true) {
                return Ok(false);
            }
        }
        Ok(true)
    }

    fn toggle_baseline(&self, start: u32, end: u32) -> Result<Option<(StyleSheet, u16)>> {
        // Ordinary text targets have one paragraph style. A table's
        // conditional style or a joined paragraph requires its own context.
        let Some(papx) = self.paragraph_papx_of_text(start) else {
            return Ok(None);
        };
        if papx.in_table()
            || self
                .decode_text_range(start, end)?
                .contains(['\r', '\x0c', '\x07'])
        {
            return Ok(None);
        }
        let style = u16_at(&papx.grpprl, 0)?;
        let body = &papx.grpprl[2..];
        let length = papx_grpprl(body)?.iter().map(|s| s.size).sum::<usize>();
        let styles = self.stylesheet()?;
        let properties = crate::parts::pap::ParagraphProperties::cascade_styles(
            Some(style),
            &body[..length],
            &styles,
            &mut Default::default(),
        )?;
        let Some(index) = properties.style_index else {
            return Ok(None);
        };
        Ok(Some((styles, index)))
    }

    /// The document's stylesheet, parsed from the current table stream.
    pub(crate) fn stylesheet(&self) -> Result<StyleSheet> {
        let fib = FileInformationBlock::parse(&self.word)?;
        StyleSheet::parse(&fib, &self.table)
    }

    /// The PAPX (style index and SPRMs) of the paragraph whose mark is at
    /// `mark`.
    pub(crate) fn paragraph_grpprl(&self, mark: u32) -> Result<Vec<u8>> {
        Ok(self.paragraph_papx_at(mark)?.grpprl.clone())
    }

    /// Replace the PAPX of the paragraph `start..=mark` (its mark at
    /// `mark`), splitting the PAPX run so no other paragraph changes, and
    /// rebuild the PAPX FKPs.
    pub(crate) fn set_paragraph_grpprl(
        &mut self,
        start: u32,
        mark: u32,
        grpprl: Vec<u8>,
    ) -> Result<()> {
        if start > mark || mark >= self.main_ccp {
            return Err(corrupted("paragraph range is outside the main story"));
        }
        if grpprl.len() < 2 {
            return Err(corrupted("PAPX has no style index"));
        }
        let current = self.paragraph_papx_at(mark)?;
        if papx_grpprl(&current.grpprl[2..])?
            .iter()
            .any(|sprm| sprm.opcode == SPRM_P_HUGE_PAPX)
        {
            return Err(corrupted("the paragraph stores a huge PAPX"));
        }
        let body = &grpprl[2..];
        let _ = papx_grpprl(body)?;
        let table_state = papx_table_state(&grpprl)?;
        let mark_fc = self.fc_at_cp(mark)?;
        let width = containing_piece(&self.pieces, mark)
            .map_or(2, |piece| if piece.unicode { 2 } else { 1 });
        let mark_end = mark_fc
            .checked_add(width)
            .ok_or_else(|| corrupted("paragraph mark FC overflow"))?;
        // The end of the previous paragraph's mark, when it is physically
        // inside the same PAPX run.
        let previous_end = match start.checked_sub(1) {
            Some(previous) => {
                let fc = self.fc_at_cp(previous)?;
                let width = containing_piece(&self.pieces, previous)
                    .map_or(2, |piece| if piece.unicode { 2 } else { 1 });
                fc.checked_add(width)
            },
            None => None,
        };
        let mut candidate = self.clone();
        split_papx(&mut candidate.papx, mark_end);
        if let Some(previous_end) = previous_end
            && previous_end <= mark_fc
        {
            split_papx(&mut candidate.papx, previous_end);
        }
        let run = candidate
            .papx
            .iter_mut()
            .find(|run| run.start <= mark_fc && mark_fc < run.end)
            .ok_or_else(|| corrupted("paragraph mark has no PAPX run"))?;
        run.replace_grpprl(grpprl, table_state);
        candidate.rewrite_papx()?;
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }

    /// Whether this character closes its physical paragraph-property run.
    /// Used for joined paragraphs separated by a section mark.
    pub(crate) fn papx_ends_at_cp(&self, cp: u32) -> Result<bool> {
        let piece = containing_piece(&self.pieces, cp)
            .ok_or_else(|| corrupted("paragraph mark has no text piece"))?;
        let end = self
            .fc_at_cp(cp)?
            .checked_add(if piece.unicode { 2 } else { 1 })
            .ok_or_else(|| corrupted("paragraph end offset overflow"))?;
        Ok(self.paragraph_papx_at(cp)?.end == end)
    }

    /// Only an outer row's actual cell/row mark owns its row defaults. A
    /// recovered trailing paragraph may have a range but no such mark.
    pub(crate) fn row_end_papx(&self, cp: u32) -> Result<Option<&[u8]>> {
        if cp >= self.main_ccp {
            return Ok(None);
        }
        let Some(piece) = containing_piece(&self.pieces, cp) else {
            return Ok(None);
        };
        let fc = usize::try_from(self.fc_at_cp(cp)?)
            .map_err(|_overflow| corrupted("row-end offset exceeds usize"))?;
        let is_mark =
            self.word.get(fc) == Some(&7) && (!piece.unicode || self.word.get(fc + 1) == Some(&0));
        if !is_mark {
            return Ok(None);
        }
        let run = self.paragraph_papx_at(cp)?;
        Ok((run.in_table() && run.row_end()).then_some(run.grpprl.as_slice()))
    }

    /// Borrow the PrcData of a row-table indirection ([MS-DOC] 2.9.210).
    pub(crate) fn row_data_group(&self, fc: u32) -> Result<&[u8]> {
        let pos = usize::try_from(fc)
            .map_err(|_overflow| corrupted("DOC row property offset exceeds usize"))?;
        let bytes = self
            .data()
            .get(pos..)
            .ok_or_else(|| corrupted("missing DOC row property data"))?;
        let len = u32::from(u16_at(bytes, 0)?);
        if !(10..=0x3fa2).contains(&len) {
            return Err(corrupted("invalid DOC row property data length"));
        }
        slice(bytes, 2, len, "row property data")
    }

    /// Replace just the paragraph marks that carry table row defaults. Split
    /// their physical PAPX intervals in one pass and publish one FKP rebuild.
    pub(crate) fn set_row_end_grpprls(
        &mut self,
        edits: Vec<crate::formatting::RowEdit>,
        max_data: usize,
    ) -> Result<()> {
        let mut marks = Vec::with_capacity(edits.len());
        let mut candidate = self.clone();
        let mut written = std::collections::HashMap::<Vec<u8>, u32>::new();
        for crate::formatting::RowEdit {
            mark: cp,
            papx: mut grpprl,
            indirect,
        } in edits
        {
            if let Some((pointer, body)) = indirect {
                let offset = if let Some(&offset) = written.get(&body) {
                    offset
                } else {
                    let source = candidate.data();
                    let total = source
                        .len()
                        .checked_add(2)
                        .and_then(|n| n.checked_add(body.len()))
                        .ok_or_else(|| corrupted("row property stream overflow"))?;
                    if total > max_data {
                        return Err(crate::Error::Limit {
                            kind: crate::package::SourceLimitKind::EntryBytes,
                            observed: total as u64,
                            maximum: max_data as u64,
                        });
                    }
                    let offset = u32::try_from(source.len())
                        .map_err(|_overflow| corrupted("DOC row property offset exceeds u32"))?;
                    let size = u16::try_from(body.len()).map_err(|_overflow| {
                        corrupted("DOC row properties exceed PrcData limits")
                    })?;
                    let data = candidate.data_mut();
                    data.extend_from_slice(&size.to_le_bytes());
                    data.extend_from_slice(&body);
                    written.insert(body, offset);
                    offset
                };
                grpprl
                    .get_mut(pointer..pointer + 4)
                    .ok_or_else(|| corrupted("missing row property pointer"))?
                    .copy_from_slice(&offset.to_le_bytes());
            }

            if cp >= self.main_ccp {
                return Err(corrupted("table row end is outside the main story"));
            }
            let start = self.fc_at_cp(cp)?;
            let width =
                containing_piece(&self.pieces, cp).map_or(2, |p| if p.unicode { 2 } else { 1 });
            let end = start
                .checked_add(width)
                .ok_or_else(|| corrupted("table row-end offset overflow"))?;
            let state = papx_table_state(&grpprl)?;
            if !state.row_end() || !state.in_table() {
                return Err(corrupted("table row has no editable row-end mark"));
            }
            marks.push((start, end, grpprl, state));
        }
        marks.sort_by_key(|m| m.0);
        let mut marks = marks.into_iter().peekable();
        let mut runs = std::mem::take(&mut candidate.papx);
        runs.sort_by_key(|r| r.start);
        for mut run in runs {
            while marks.peek().is_some_and(|m| m.0 < run.end) {
                let (start, end, grpprl, state) = marks
                    .next()
                    .ok_or_else(|| corrupted("missing row-end edit"))?;
                if start < run.start || end > run.end || !run.row_end() {
                    return Err(corrupted("row-end edits overlap or miss their PAPX run"));
                }
                if run.start < start {
                    let mut prefix = run.clone();
                    prefix.end = start;
                    candidate.papx.push(prefix);
                }
                candidate
                    .papx
                    .push(PapxRun::new(start, end, grpprl, state, run.phe));
                run.start = end;
            }
            if run.start < run.end {
                candidate.papx.push(run);
            }
        }
        if marks.next().is_some() {
            return Err(corrupted("table row end has no PAPX run"));
        }
        candidate.rewrite_papx()?;
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }

    /// Insert `runs` (text units with the CHPX of each) at main-story CP
    /// `at` and the field markers `fields` (CP, `FLD` bytes), shifting every
    /// modeled CP table, rebuilding the CHPX FKPs and the CLX.
    pub(crate) fn insert_runs_with_fields(
        &mut self,
        at: u32,
        runs: &[(Vec<u16>, Vec<u8>)],
        fields: &[(u32, [u8; 2])],
    ) -> Result<()> {
        if at >= self.main_ccp {
            return Err(corrupted("insertion is outside the main story"));
        }
        if !self.unmodeled_cp_tables.is_empty() {
            return Err(corrupted("insertion has unmodeled CP-indexed dependencies"));
        }
        let added = runs.iter().map(|(units, _)| units.len()).sum::<usize>();
        if added == 0 || added > MAX_TEXT_UNITS {
            return Err(corrupted(
                "inserted text is empty or exceeds the text limit",
            ));
        }
        let added =
            u32::try_from(added).map_err(|_error| corrupted("inserted text exceeds u32"))?;
        let saved_selection = self.saved_selection_splice(at, at, added)?;
        let paragraph = self.paragraph_papx_of_text(at);
        let mut candidate = self.clone();
        let fc = align2(candidate.word.len())?;
        candidate.word.resize(fc, 0);
        let fc = u32::try_from(fc).map_err(|_error| corrupted("inserted text FC exceeds u32"))?;
        let mut cursor = fc;
        for (units, grpprl) in runs {
            if grpprl.len() > 255 {
                return Err(corrupted("inserted CHPX exceeds one-byte FKP limit"));
            }
            for unit in units {
                candidate.word.extend_from_slice(&unit.to_le_bytes());
            }
            let length = u32::try_from(units.len() * 2)
                .map_err(|_error| corrupted("inserted run exceeds u32"))?;
            if length == 0 {
                continue;
            }
            candidate.chpx.push(FcRun {
                start: cursor,
                end: cursor + length,
                grpprl: grpprl.clone(),
            });
            cursor += length;
        }
        insert_piece(&mut candidate.pieces, at, added, fc)?;
        candidate.shift_cp_tables(at, 0, added)?;
        candidate.main_ccp = candidate
            .main_ccp
            .checked_add(added)
            .ok_or_else(|| corrupted("main story CP insertion overflow"))?;
        if !fields.is_empty() {
            let terminal = candidate.main_ccp;
            let table = candidate.cp_table_mut(PLCFFLD_MOM, 2, terminal);
            for (cp, record) in fields {
                insert_entry(table, *cp, record)?;
            }
        }
        candidate.rewrite_chpx()?;
        if let Some(paragraph) = paragraph {
            candidate.cover_appended_text(fc as usize, cursor as usize, paragraph)?;
        }
        candidate.append_clx_and_cp_tables()?;
        candidate.patch_sizes()?;
        if let Some(replacement) = saved_selection {
            candidate.apply_saved_selection_splice(replacement)?;
        }
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }

    /// Remove the main-story text `start..end` and the `PlcffldMom` markers
    /// inside it, shifting every other modeled CP table. Any other modeled
    /// position strictly inside the range is refused.
    pub(crate) fn delete_range_with_fields(&mut self, start: u32, end: u32) -> Result<()> {
        if start >= end || end > self.main_ccp {
            return Err(corrupted("deletion is outside the main story"));
        }
        if !self.unmodeled_cp_tables.is_empty() {
            return Err(corrupted("deletion has unmodeled CP-indexed dependencies"));
        }
        let units = read_units(&self.word, &self.pieces, start, end)?;
        if units.iter().any(|unit| matches!(*unit, 0x0D | 0x07)) {
            return Err(corrupted("deletion would remove a paragraph or cell mark"));
        }
        if self
            .cp_tables
            .iter()
            .filter(|table| {
                table.index != PLCFFLD_MOM && !super::advisory::is_advisory(table.index)
            })
            .any(|table| table.cps.iter().any(|cp| *cp > start && *cp < end))
        {
            return Err(corrupted("deletion would collapse an anchored range"));
        }
        let removed = end - start;
        let saved_selection = self.saved_selection_splice(start, end, 0)?;
        let mut candidate = self.clone();
        if let Some(table) = candidate
            .cp_tables
            .iter_mut()
            .find(|table| table.index == PLCFFLD_MOM)
        {
            remove_entries(table, start, end, 2)?;
        }
        delete_piece_range(&mut candidate.pieces, start, end)?;
        candidate.shift_cp_tables(start, removed, 0)?;
        candidate.main_ccp = candidate
            .main_ccp
            .checked_sub(removed)
            .ok_or_else(|| corrupted("main story CP deletion underflow"))?;
        candidate.append_clx_and_cp_tables()?;
        candidate.patch_sizes()?;
        if let Some(replacement) = saved_selection {
            candidate.apply_saved_selection_splice(replacement)?;
        }
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }

    /// The `PlcffldMom` markers, as (CP, `FLD` bytes) in CP order.
    pub(crate) fn main_field_markers(&self) -> Vec<(u32, [u8; 2])> {
        self.cp_tables
            .iter()
            .find(|table| table.index == PLCFFLD_MOM)
            .map(|table| {
                table
                    .cps
                    .iter()
                    .zip(table.records.chunks_exact(2))
                    .map(|(cp, record)| (*cp, [record[0], record[1]]))
                    .collect()
            })
            .unwrap_or_default()
    }

    /// The standard bookmarks, in start order.
    pub(crate) fn bookmark_ranges(&self) -> Result<Vec<BookmarkRange>> {
        let names = self.bookmark_names()?;
        let starts = self.cp_tables.iter().find(|table| table.index == PLCFBKF);
        let ends = self.cp_tables.iter().find(|table| table.index == PLCFBKL);
        let (Some(starts), Some(ends)) = (starts, ends) else {
            if names.is_empty() {
                return Ok(Vec::new());
            }
            return Err(corrupted("bookmark names have no position tables"));
        };
        let count = starts.cps.len().saturating_sub(1);
        if names.len() != count || starts.records.len() != count * 4 {
            return Err(corrupted("bookmark tables disagree in length"));
        }
        let mut output = Vec::with_capacity(count);
        for (index, name) in names.into_iter().enumerate() {
            let ibkl = usize::from(u16_at(&starts.records, index * 4)?);
            let end = *ends
                .cps
                .get(ibkl)
                .filter(|_| ibkl < ends.cps.len().saturating_sub(1))
                .ok_or_else(|| corrupted("bookmark end index is out of range"))?;
            output.push(BookmarkRange {
                name,
                start: starts.cps[index],
                end,
            });
        }
        Ok(output)
    }

    /// `SttbfBkmk.cbExtra`, 0 when the table is absent.
    fn bookmark_extra_bytes(&self) -> Result<u16> {
        let (offset, length) = fib_pair(&self.word, STTBF_BKMK)?;
        if length == 0 {
            return Ok(0);
        }
        u16_at(slice(&self.table, offset, length, "SttbfBkmk")?, 4)
    }

    fn bookmark_names(&self) -> Result<Vec<String>> {
        let (offset, length) = fib_pair(&self.word, STTBF_BKMK)?;
        if length == 0 {
            return Ok(Vec::new());
        }
        let data = slice(&self.table, offset, length, "SttbfBkmk")?;
        if u16_at(data, 0)? != 0xFFFF {
            return Err(corrupted("SttbfBkmk is not an extended string table"));
        }
        let count = usize::from(u16_at(data, 2)?);
        let extra = usize::from(u16_at(data, 4)?);
        let mut cursor = 6usize;
        let mut names = Vec::with_capacity(count);
        for _ in 0..count {
            let length = usize::from(u16_at(data, cursor)?);
            cursor += 2;
            let bytes = data
                .get(cursor..cursor + length * 2)
                .ok_or_else(|| corrupted("SttbfBkmk entry exceeds its table"))?;
            let units = bytes
                .chunks_exact(2)
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect::<Vec<_>>();
            names.push(
                String::from_utf16(&units)
                    .map_err(|_error| corrupted("bookmark name is invalid"))?,
            );
            cursor += length * 2 + extra;
        }
        Ok(names)
    }

    /// Replace the standard bookmarks with `bookmarks`, rewriting
    /// `SttbfBkmk`, `PlcfBkf` and `PlcfBkl`. Every bookmark keeps its
    /// `FBKF.bkc` when its name survives; a new one is a plain text range.
    pub(crate) fn set_bookmarks(&mut self, bookmarks: &[BookmarkRange]) -> Result<()> {
        if self.bookmark_extra_bytes()? != 0 {
            return Err(corrupted(
                "SttbfBkmk carries per-name extra data the bookmark editor does not model",
            ));
        }
        if bookmarks.len() > 0x3FFB {
            return Err(corrupted("bookmark table exceeds 0x3FFB entries"));
        }
        let previous = self.bookmark_ranges()?;
        let starts = self.cp_tables.iter().find(|table| table.index == PLCFBKF);
        let bkc_of = |name: &str| -> Result<u16> {
            let Some(starts) = starts else {
                return Ok(0);
            };
            match previous.iter().position(|bookmark| bookmark.name == name) {
                Some(index) => u16_at(&starts.records, index * 4 + 2),
                None => Ok(0),
            }
        };
        let mut start_order = (0..bookmarks.len()).collect::<Vec<_>>();
        start_order.sort_by_key(|index| (bookmarks[*index].start, *index));
        let mut end_order = (0..bookmarks.len()).collect::<Vec<_>>();
        end_order.sort_by_key(|index| (bookmarks[*index].end, *index));
        let mut end_index = vec![0u16; bookmarks.len()];
        for (position, index) in end_order.iter().enumerate() {
            end_index[*index] =
                u16::try_from(position).map_err(|_error| corrupted("bookmark index overflow"))?;
        }
        let terminal = |table: Option<&CpTable>| {
            table
                .and_then(|table| table.cps.last().copied())
                .unwrap_or(self.main_ccp + 1)
        };
        let start_terminal = terminal(starts);
        let end_terminal = terminal(self.cp_tables.iter().find(|table| table.index == PLCFBKL));
        let mut names = Vec::new();
        names.extend_from_slice(&0xFFFFu16.to_le_bytes());
        names.extend_from_slice(
            &u16::try_from(bookmarks.len())
                .map_err(|_error| corrupted("bookmark count overflow"))?
                .to_le_bytes(),
        );
        names.extend_from_slice(&0u16.to_le_bytes());
        let mut start_cps = Vec::with_capacity(bookmarks.len() + 1);
        let mut records = Vec::with_capacity(bookmarks.len() * 4);
        for index in &start_order {
            let bookmark = &bookmarks[*index];
            let units = bookmark.name.encode_utf16().collect::<Vec<_>>();
            if units.is_empty() || units.len() >= 40 || bookmark.start > bookmark.end {
                return Err(corrupted("bookmark name or range is invalid"));
            }
            names.extend_from_slice(
                &u16::try_from(units.len())
                    .map_err(|_error| corrupted("bookmark name overflow"))?
                    .to_le_bytes(),
            );
            names.extend(units.iter().flat_map(|unit| unit.to_le_bytes()));
            start_cps.push(bookmark.start);
            records.extend_from_slice(&end_index[*index].to_le_bytes());
            records.extend_from_slice(&bkc_of(&bookmark.name)?.to_le_bytes());
        }
        start_cps.push(start_terminal.max(start_cps.last().copied().unwrap_or(0)));
        let mut end_cps = end_order
            .iter()
            .map(|index| bookmarks[*index].end)
            .collect::<Vec<_>>();
        end_cps.push(end_terminal.max(end_cps.last().copied().unwrap_or(0)));
        let mut candidate = self.clone();
        candidate
            .cp_tables
            .retain(|table| table.index != PLCFBKF && table.index != PLCFBKL);
        if bookmarks.is_empty() {
            super::put_fib_pair(&mut candidate.word, STTBF_BKMK, 0, 0)?;
            super::put_fib_pair(&mut candidate.word, PLCFBKF, 0, 0)?;
            super::put_fib_pair(&mut candidate.word, PLCFBKL, 0, 0)?;
        } else {
            append_table_block(
                &mut candidate.word,
                &mut candidate.table,
                STTBF_BKMK,
                &names,
            )?;
            candidate.cp_tables.push(CpTable {
                index: PLCFBKF,
                cps: start_cps,
                records,
            });
            candidate.cp_tables.push(CpTable {
                index: PLCFBKL,
                cps: end_cps,
                records: Vec::new(),
            });
        }
        candidate.append_clx_and_cp_tables()?;
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }

    /// The sections, as (start CP, end CP, SEPX SPRMs), in order.
    pub(crate) fn sections(&self) -> Result<Vec<(u32, u32, Vec<u8>)>> {
        let Some(table) = self.cp_tables.iter().find(|table| table.index == PLCFSED) else {
            return Ok(Vec::new());
        };
        let count = table.cps.len().saturating_sub(1);
        let mut output = Vec::with_capacity(count);
        for index in 0..count {
            let fc = u32_at(&table.records, index * 12 + 2)?;
            let grpprl = if fc == u32::MAX {
                Vec::new()
            } else {
                let length = u32::from(u16_at(&self.word, fc as usize)?);
                slice(&self.word, fc + 2, length, "SEPX")?.to_vec()
            };
            output.push((table.cps[index], table.cps[index + 1], grpprl));
        }
        Ok(output)
    }

    /// Point section `index` at a new SEPX holding `grpprl`, appended to the
    /// `WordDocument` stream; the old SEPX bytes stay unreferenced.
    pub(crate) fn set_section_grpprl(&mut self, index: usize, grpprl: &[u8]) -> Result<()> {
        let mut candidate = self.clone();
        candidate.append_section_grpprl(index, grpprl)?;
        candidate.commit()?;
        *self = candidate;
        Ok(())
    }

    /// Append the native SEPX and the directory of CP tables in their historical
    /// order. Callers either discard this editor on failure or work on a clone.
    pub(crate) fn append_section_grpprl(&mut self, index: usize, grpprl: &[u8]) -> Result<()> {
        let _ = papx_grpprl(grpprl)?;
        let length = u16::try_from(grpprl.len()).map_err(|_error| corrupted("SEPX too long"))?;
        let fc = align2(self.word.len())?;
        self.word.resize(fc, 0);
        self.word.extend_from_slice(&length.to_le_bytes());
        self.word.extend_from_slice(grpprl);
        let fc = u32::try_from(fc).map_err(|_error| corrupted("SEPX FC exceeds u32"))?;
        let table = self
            .cp_tables
            .iter_mut()
            .find(|table| table.index == PLCFSED)
            .ok_or_else(|| corrupted("the document has no section table"))?;
        let record = table
            .records
            .get_mut(index * 12 + 2..index * 12 + 6)
            .ok_or_else(|| corrupted("section index is out of range"))?;
        record.copy_from_slice(&fc.to_le_bytes());
        self.append_clx_and_cp_tables()?;
        self.patch_sizes()?;
        Ok(())
    }

    fn cp_table_mut(&mut self, index: usize, record_size: usize, terminal: u32) -> &mut CpTable {
        let _ = record_size;
        if let Some(position) = self.cp_tables.iter().position(|table| table.index == index) {
            return &mut self.cp_tables[position];
        }
        self.cp_tables.push(CpTable {
            index,
            cps: vec![terminal],
            records: Vec::new(),
        });
        let last = self.cp_tables.len() - 1;
        &mut self.cp_tables[last]
    }
}

/// Split the PAPX run containing `fc` (strictly inside it) in two.
fn split_papx(runs: &mut Vec<PapxRun>, fc: u32) {
    if let Some(index) = runs.iter().position(|run| run.start < fc && fc < run.end) {
        let mut right = runs[index].clone();
        right.start = fc;
        runs[index].end = fc;
        runs.insert(index + 1, right);
    }
}

/// Insert one marker into a PLCF, before the first entry at or after `cp`;
/// the terminal CP stays last.
fn insert_entry(table: &mut CpTable, cp: u32, record: &[u8]) -> Result<()> {
    let entries = table.cps.len().saturating_sub(1);
    let index = table.cps[..entries].partition_point(|existing| *existing < cp);
    if table.cps.last().is_some_and(|terminal| *terminal < cp) {
        return Err(corrupted("PLCF marker is past the table's terminal CP"));
    }
    table.cps.insert(index, cp);
    let offset = index * record.len();
    table.records.splice(offset..offset, record.iter().copied());
    Ok(())
}

/// Remove every entry of a PLCF whose CP lies in `start..end`.
fn remove_entries(table: &mut CpTable, start: u32, end: u32, record_size: usize) -> Result<()> {
    let entries = table.cps.len().saturating_sub(1);
    if table.records.len() != entries * record_size {
        return Err(corrupted("PLCF records disagree with its CPs"));
    }
    let mut index = entries;
    while index > 0 {
        index -= 1;
        if table.cps[index] >= start && table.cps[index] < end {
            table.cps.remove(index);
            let offset = index * record_size;
            table.records.drain(offset..offset + record_size);
        }
    }
    Ok(())
}
