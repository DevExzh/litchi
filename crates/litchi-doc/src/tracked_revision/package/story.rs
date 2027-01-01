//! Text replacement of any length in the main story, the notes and the
//! header document, with the character and paragraph formatting and the
//! fields of the new text.
//!
//! [MS-DOC] 2.4.1 stores the stories one after another in one CP space. A
//! change of length moves every later CP of that space, the CPs relative to
//! the edited story, and the length the FIB records for it.

mod anchors;
mod comments;
mod review;
mod rows;

use super::reclaim::Reclaimed;
use super::{
    CpTable, FIB_CCP_TEXT, FcRun, MAX_TEXT_UNITS, PLCFFLD_MOM, PapxRun, Result, RevisionEditor,
    align2, append_table_block, corrupted, delete_piece_range, insert_piece, parse_cp_table,
    put_fib_pair, put_u32, read_units,
};
use crate::sprm_operations::{SPRM_C_F_DATA, SPRM_C_F_SPEC};
use crate::tracked_revision::codec::{papx_table_state, revision_flags, strict_sprms};

/// `PlcfHdd` ([MS-DOC] 2.8.22): the bounds of the header document's stories.
pub(super) const PLCFHDD: usize = 11;

/// The stories that can change their length, by the slot of their length in
/// the FIB.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum StorySlot {
    Main = 0,
    Footnote = 1,
    Header = 2,
    Comment = 4,
    Endnote = 5,
    Textbox = 6,
    HeaderTextbox = 7,
}

impl StorySlot {
    /// The tables with CPs relative to the story: the bounds of its parts,
    /// its fields, and its drawings.
    const fn tables(self) -> &'static [(usize, usize)] {
        match self {
            Self::Main => &[],
            Self::Footnote => &[(3, 0), (18, 2)],
            Self::Header => &[(PLCFHDD, 0), (17, 2), (41, 26)],
            Self::Comment => &[(5, 0), (19, 2)],
            Self::Endnote => &[(47, 0), (48, 2)],
            // FTXBXS range, field markers and Tbkd break ranges.
            Self::Textbox => &[(56, 22), (57, 2), (75, 6)],
            Self::HeaderTextbox => &[(58, 22), (59, 2), (76, 6)],
        }
    }

    fn bounds(self) -> Option<usize> {
        self.tables().first().map(|&(index, _)| index)
    }

    /// The table of the references to the notes of the story.
    const fn references(self) -> Option<usize> {
        match self {
            Self::Footnote => Some(2),
            Self::Comment => Some(super::PLCFANDREF),
            Self::Endnote => Some(46),
            _ => None,
        }
    }

    pub(crate) const fn fields(self) -> usize {
        match self {
            Self::Main => PLCFFLD_MOM,
            Self::Footnote => 18,
            Self::Header => 17,
            Self::Comment => 19,
            Self::Endnote => 48,
            Self::Textbox => 57,
            Self::HeaderTextbox => 59,
        }
    }
}

/// New text with its formatting: whole paragraphs, then text that joins the
/// paragraph it is inserted into.
#[derive(Clone, Debug, Default)]
pub(crate) struct StoryText {
    units: Vec<u16>,
    /// Length and CHPX of each run.
    runs: Vec<(u32, Vec<u8>)>,
    /// Length, mark included, and PAPX of each whole paragraph.
    paragraphs: Vec<(u32, Vec<u8>)>,
    /// Offset and `FLD` of each field character.
    fields: Vec<(u32, [u8; 2])>,
    closed: u32,
}

impl StoryText {
    /// A section mark ends its own PAPX run, just like a paragraph mark.
    /// The new final section still needs a terminating paragraph.
    pub(crate) fn section_break() -> Result<Self> {
        let mut text = Self::default();
        text.push_section_break()?;
        Ok(text)
    }

    /// Copy a section mark with its original character and paragraph properties.
    pub(crate) fn section_mark(editor: &RevisionEditor, at: u32) -> Result<Self> {
        let mut mark = Self::default();
        mark.text("\u{c}", &editor.character_grpprl_at(at)?);
        mark.paragraphs.push((1, editor.paragraph_grpprl(at)?));
        mark.closed = 1;
        Ok(mark)
    }

    pub(crate) fn push_section_break(&mut self) -> Result<()> {
        self.text("\u{c}", &[]);
        self.paragraphs.push((1, vec![0, 0]));
        self.closed = self.len()?;
        self.paragraph(&[], &[0, 0])
    }

    pub(crate) fn len(&self) -> Result<u32> {
        u32::try_from(self.units.len())
            .ok()
            .filter(|&n| n as usize <= MAX_TEXT_UNITS)
            .ok_or_else(|| corrupted("inserted text exceeds the text limit"))
    }

    pub(crate) fn text(&mut self, text: &str, chpx: &[u8]) {
        let before = self.units.len();
        self.units.extend(text.encode_utf16());
        let added = (self.units.len() - before) as u32;
        match self.runs.last_mut() {
            Some((count, last)) if last == chpx => *count += added,
            _ if added != 0 => self.runs.push((added, chpx.to_vec())),
            _ => {},
        }
    }

    /// End a paragraph with `mark`, whose CHPX is `chpx`.
    pub(crate) fn paragraph(&mut self, chpx: &[u8], papx: &[u8]) -> Result<()> {
        self.text("\r", chpx);
        let end = self.len()?;
        self.paragraphs.push((end - self.closed, papx.to_vec()));
        self.closed = end;
        Ok(())
    }

    /// A field character with its `FLD` flags.
    pub(crate) fn field_mark(&mut self, mark: char, flags: u8, chpx: &[u8]) -> Result<()> {
        let mut special = chpx.to_vec();
        special.extend_from_slice(&SPRM_C_F_SPEC.to_le_bytes());
        special.push(1);
        self.fields.push((self.len()?, [mark as u8, flags]));
        self.text(mark.encode_utf8(&mut [0; 4]), &special);
        Ok(())
    }
}

/// What several splices of one publication share.
#[derive(Default)]
pub(crate) struct Splices {
    /// Set by the first new text.
    text: Option<Reclaimed>,
    papx: Vec<PapxRun>,
    tables: Vec<CpTable>,
    blocks: Vec<(usize, Vec<u8>)>,
}

/// Tables of ranges that keep starts and ends apart, each with the size of
/// a start record, whose first two bytes name the end.
const RANGE_PAIRS: [(usize, usize, usize); 6] = [
    (super::PLCFBKF, super::PLCFBKL, 4),
    (super::PLCFATNBKF, super::PLCFATNBKL, 4),
    (121, 122, 6),
    (124, 125, 4),
    (138, 139, 6),
    (142, 143, 6),
];

impl RevisionEditor {
    /// The review inventory stops at the end of the body. Inspect the
    /// current pieces for destructive edits in subsequent stories.
    pub(crate) fn deletes_tracked_text(&self, start: u32, end: u32) -> Result<bool> {
        self.story_revisions(start, end, false)
    }

    pub(crate) fn story_revisions(&self, start: u32, end: u32, insertions: bool) -> Result<bool> {
        if start >= end || end <= self.main_ccp {
            return Ok(false);
        }
        for (from, to) in self.fc_intervals(start.max(self.main_ccp), end)? {
            let first = self.chpx.partition_point(|r| r.end <= from);
            for run in &self.chpx[first..] {
                if run.start >= to {
                    break;
                }
                use crate::sprm_operations::{SPRM_C_F_RMARK, SPRM_C_F_RMARK_DEL};
                if run.grpprl.windows(2).any(|bytes| {
                    bytes == SPRM_C_F_RMARK_DEL.to_le_bytes()
                        || insertions && bytes == SPRM_C_F_RMARK.to_le_bytes()
                }) {
                    let (inserted, deleted) = revision_flags(&strict_sprms(&run.grpprl)?)?;
                    if deleted || insertions && inserted {
                        return Ok(true);
                    }
                }
            }
        }
        Ok(false)
    }

    /// With subdocuments Word reads the last body paragraph's mark
    /// formatting from the extra CR after all the stories.
    pub(crate) fn document_mark(&self) -> Option<u32> {
        let end = self.pieces.last()?.end;
        (end > self.main_ccp).then(|| end - 1)
    }

    /// Keep an explicit paragraph mark distinct even if the text on its
    /// left ended up with the same CHPX during this edit.
    pub(crate) fn separate_paragraph_mark(&mut self, cp: u32) -> Result<()> {
        let fc = self.fc_at_cp(cp)?;
        let index = self.chpx.partition_point(|run| run.end <= fc);
        if let Some(run) = self.chpx.get_mut(index)
            && run.start < fc
        {
            let mut right = run.clone();
            right.start = fc;
            run.end = fc;
            self.chpx.insert(index + 1, right);
        }
        Ok(())
    }

    /// The bounds of the parts of a story, relative to its first CP; empty
    /// when the story has none.
    pub(crate) fn story_bounds(&self, slot: StorySlot) -> Result<Vec<u32>> {
        let Some(&(index, size)) = slot.tables().first() else {
            return Ok(Vec::new());
        };
        Ok(parse_cp_table(&self.word, &self.table, index, size)?.map_or(Vec::new(), |t| t.cps))
    }

    fn story_table<'a>(
        &self,
        work: &'a mut Splices,
        slot: StorySlot,
        index: usize,
    ) -> Result<Option<&'a mut CpTable>> {
        if let Some(at) = work.tables.iter().position(|t| t.index == index) {
            return Ok(work.tables.get_mut(at));
        }
        let size = slot
            .tables()
            .iter()
            .find(|t| t.0 == index)
            .map_or(2, |t| t.1);
        let Some(table) = parse_cp_table(&self.word, &self.table, index, size)? else {
            return Ok(None);
        };
        work.tables.push(table);
        Ok(work.tables.last_mut())
    }

    /// Replace the bounds of the parts of a story.
    pub(crate) fn put_story_bounds(work: &mut Splices, slot: StorySlot, cps: Vec<u32>) {
        let Some(index) = slot.bounds() else { return };
        work.tables.retain(|t| t.index != index);
        work.tables.push(CpTable {
            index,
            cps,
            records: Vec::new(),
        });
    }

    /// The first paragraph or cell mark at or after `cp` in any story.
    pub(crate) fn story_mark_after(&self, cp: u32) -> Result<Option<u32>> {
        let last = self.pieces.last().map_or(0, |p| p.end);
        let mut cursor = cp;
        while cursor < last {
            let end = cursor.saturating_add(4096).min(last);
            let units = read_units(&self.word, &self.pieces, cursor, end)?;
            for (cp, unit) in (cursor..end).zip(units) {
                if self.ends_paragraph(cp, unit) {
                    return Ok(Some(cp));
                }
            }
            cursor = end;
        }
        Ok(None)
    }

    /// Whether the text of `start..end` can be removed: it holds whole
    /// fields and no drawing, note mark, page number character or edge of
    /// another range.
    pub(crate) fn story_range_is_free(&self, start: u32, end: u32) -> Result<bool> {
        Ok(self.safe_markers(start, end, false)? && !self.has_interior_anchor(start, end))
    }

    pub(crate) fn has_interior_anchor(&self, start: u32, end: u32) -> bool {
        self.cp_tables.iter().any(|t| {
            t.index != PLCFFLD_MOM
                && !super::advisory::is_advisory(t.index)
                && t.cps[..t.cps.len() - 1]
                    .iter()
                    .any(|&cp| cp > start && cp < end)
        })
    }

    /// Whether the 0x01 at `cp` holds field data and no picture
    /// ([MS-DOC] 2.6.1, `sprmCFData`).
    pub(super) fn is_field_data(&self, cp: u32) -> Result<bool> {
        Ok(self
            .uniform_character_sprms(cp, cp + 1, &[SPRM_C_F_DATA])?
            .is_some_and(|sprm| sprm.last() == Some(&1)))
    }

    /// Replace `start..end` (document CPs) of a story with `text`. `part` is
    /// the part of the story that owns the text, whose bounds decide which
    /// side of an empty part the text is on.
    pub(crate) fn splice_story(
        &mut self,
        work: &mut Splices,
        slot: StorySlot,
        part: usize,
        (start, end): (u32, u32),
        text: &StoryText,
    ) -> Result<()> {
        if start < end && !self.story_range_is_free(start, end)? {
            return Err(corrupted("the text change would split an anchored range"));
        }
        self.splice_checked(work, slot, part, (start, end), text)
    }

    pub(crate) fn splice_checked(
        &mut self,
        work: &mut Splices,
        slot: StorySlot,
        part: usize,
        (start, end): (u32, u32),
        text: &StoryText,
    ) -> Result<()> {
        if !self.unmodeled_cp_tables.is_empty() {
            return Err(corrupted(
                "the text change has unmodeled CP-indexed dependencies",
            ));
        }
        let (first, limit) = self.story_range(slot as usize)?;
        let added = text.len()?;
        if start > end || start < first || end > limit {
            return Err(corrupted("the text change is outside its story"));
        }
        let removed = end - start;
        let selection = if slot == StorySlot::Main {
            self.saved_selection_splice(start, end, added)?
        } else {
            None
        };
        // Text after the last whole paragraph joins the paragraph there.
        let rest = added - text.closed;
        let joined = if rest != 0 {
            let mark = self
                .story_mark_after(end)?
                .ok_or_else(|| corrupted("the text has no paragraph"))?;
            self.paragraph_papx_at(mark).ok().cloned()
        } else {
            None
        };
        self.materialize_final_mark();
        let last = self.pieces.last().map_or(0, |p| p.end);
        if added != 0 {
            if work.text.is_none() {
                work.text = Some(self.reclaim_pages(&mut work.papx)?);
            }
            let fc = align2(self.word.len())?;
            self.word.resize(fc, 0);
            for unit in &text.units {
                self.word.extend_from_slice(&unit.to_le_bytes());
            }
            let fc = u32::try_from(fc).map_err(|_e| corrupted("inserted text FC exceeds u32"))?;
            let _ = u32::try_from(self.word.len())
                .map_err(|_e| corrupted("inserted text FC exceeds u32"))?;
            let mut cursor = fc;
            for (count, chpx) in &text.runs {
                if chpx.len() > 255 {
                    return Err(crate::package::Error::UnsupportedStructure(
                        crate::package::UnsupportedStructure::CharacterFormattingCapacity,
                    ));
                }
                self.chpx.push(FcRun {
                    start: cursor,
                    end: cursor + count * 2,
                    grpprl: chpx.clone(),
                });
                cursor += count * 2;
            }
            cursor = fc;
            let height = self
                .papx
                .first()
                .map(|run| run.phe)
                .ok_or_else(|| corrupted("the document has no paragraph formatting"))?;
            for (count, papx) in &text.paragraphs {
                let run = PapxRun::new(
                    cursor,
                    cursor + count * 2,
                    papx.clone(),
                    papx_table_state(papx)?,
                    height,
                );
                cursor = run.end;
                self.papx.push(run.clone());
                work.papx.push(run);
            }
            let run_end = self.end_appended_text();
            if let Some(mut run) = joined {
                run.start = cursor;
                run.end = run_end;
                self.papx.push(run.clone());
                work.papx.push(run);
            }
            insert_piece(&mut self.pieces, end, added, fc)?;
        }
        if removed != 0 {
            delete_piece_range(&mut self.pieces, start, end)?;
        }
        self.shift_story_cps(slot, start, removed, added, last)?;
        // The tables relative to the story.
        for &(index, size) in slot.tables() {
            let Some(table) = self.story_table(work, slot, index)? else {
                continue;
            };
            let (from, to) = (start - first, end - first);
            if Some(index) == slot.bounds() || matches!(index, 75 | 76) {
                // A chain can have more breaks than boxes. Shift only
                // boundaries after the edited range, leaving Tbkd intact.
                let next = if matches!(index, 75 | 76) {
                    let next = table.cps.partition_point(|&cp| cp <= from);
                    if next == 0 || table.cps.get(next).is_none_or(|&cp| cp < to) {
                        return Err(corrupted("the edit would split an anchored text box"));
                    }
                    next
                } else {
                    part + 1
                };
                for cp in table.cps.iter_mut().skip(next) {
                    *cp = cp
                        .checked_sub(removed)
                        .and_then(|cp| cp.checked_add(added))
                        .ok_or_else(|| corrupted("story bounds overflow"))?;
                }
                continue;
            }
            if index != slot.fields()
                && table.cps[..table.cps.len() - 1]
                    .iter()
                    .any(|&cp| from <= cp && cp < to)
            {
                return Err(corrupted("the text change would remove a drawing"));
            }
            super::properties::remove_entries(table, from, to, size)?;
            let terminal = table.cps.len() - 1;
            for (i, cp) in table.cps.iter_mut().enumerate() {
                if *cp >= to || i == terminal {
                    *cp = cp
                        .checked_sub(removed)
                        .and_then(|cp| cp.checked_add(added))
                        .ok_or_else(|| corrupted("story CP overflow"))?;
                }
            }
        }
        let length = limit - first - removed + added;
        if slot == StorySlot::Main {
            self.main_ccp = length;
        } else {
            put_u32(&mut self.word, FIB_CCP_TEXT + slot as usize * 4, length)?;
        }
        if !text.fields.is_empty() {
            if slot == StorySlot::Main {
                let table = self.cp_table_mut(PLCFFLD_MOM, 2, length);
                for (offset, record) in &text.fields {
                    super::properties::insert_entry(table, start + offset, record)?;
                }
            } else {
                let index = slot.fields();
                if self.story_table(work, slot, index)?.is_none() {
                    work.tables.push(CpTable {
                        index,
                        // Word ends the table two CPs after the last text.
                        cps: vec![length + 2],
                        records: Vec::new(),
                    });
                }
                if let Some(table) = self.story_table(work, slot, index)? {
                    for (offset, record) in &text.fields {
                        super::properties::insert_entry(table, start - first + offset, record)?;
                    }
                }
            }
        }
        if let Some(record) = selection {
            self.apply_saved_selection_splice(record)?;
        }
        Ok(())
    }

    /// Move the CPs of the whole document. Text inserted where one story
    /// ends and the next begins belongs to the edited one, so ranges that
    /// end there stay and ranges that start there move.
    fn shift_story_cps(
        &mut self,
        slot: StorySlot,
        start: u32,
        removed: u32,
        added: u32,
        document: u32,
    ) -> Result<()> {
        if removed != 0 {
            let main = self.main_ccp;
            if slot == StorySlot::Main {
                self.remove_main_fields(start, start + removed)?;
            }
            let stale = std::mem::take(&mut self.stale_table_char_cache);
            self.shift_cp_tables(start, removed, 0)?;
            self.stale_table_char_cache = stale;
            self.main_ccp = main;
        }
        if added == 0 {
            return Ok(());
        }
        let document = document - removed;
        let mut kept = Vec::new();
        if slot != StorySlot::Main {
            for table in &self.cp_tables {
                // A table that ends with the story before keeps all of its
                // entries there.
                let closed = table.cps.last() == Some(&start) && start != document;
                let pair = RANGE_PAIRS.iter().find(|pair| pair.1 == table.index);
                for (i, &cp) in table.cps.iter().enumerate() {
                    if cp != start {
                        continue;
                    }
                    let stays = closed
                        || pair.is_some_and(|&(starts, _, size)| {
                            self.cp_tables
                                .iter()
                                .find(|t| t.index == starts)
                                .is_some_and(|t| {
                                    t.cps.iter().zip(t.records.chunks_exact(size)).any(
                                        |(&from, record)| {
                                            usize::from(u16::from_le_bytes([record[0], record[1]]))
                                                == i
                                                && from < start
                                        },
                                    )
                                })
                        });
                    if stays {
                        kept.push((table.index, i));
                    }
                }
            }
        }
        let stale = std::mem::take(&mut self.stale_table_char_cache);
        self.shift_cp_tables(start, 0, added)?;
        self.stale_table_char_cache = stale;
        for (index, i) in kept {
            if let Some(table) = self.cp_tables.iter_mut().find(|t| t.index == index) {
                table.cps[i] = start;
            }
        }
        Ok(())
    }

    fn remove_main_fields(&mut self, start: u32, end: u32) -> Result<()> {
        if let Some(table) = self.cp_tables.iter_mut().find(|t| t.index == PLCFFLD_MOM) {
            super::properties::remove_entries(table, start, end, 2)?;
        }
        Ok(())
    }

    /// Create the header document or the document of a kind of notes, which
    /// `work` already has `parts` empty parts for: the mark that ends it and, after the last story of all, the
    /// mark that ends the document.
    pub(crate) fn create_story(
        &mut self,
        work: &mut Splices,
        slot: StorySlot,
        parts: usize,
    ) -> Result<()> {
        let (start, end) = self.story_range(slot as usize)?;
        if start != end {
            return Err(corrupted("the document already has this story"));
        }
        let last = self.pieces.last().map_or(0, |p| p.end);
        let alone = start == last;
        let mut text = StoryText::default();
        text.paragraph(&[], &[0, 0])?;
        if alone {
            let mark = self
                .main_ccp
                .checked_sub(1)
                .and_then(|cp| self.character_grpprl_at(cp).ok())
                .unwrap_or_default();
            text.paragraph(&mark, &[0, 0])?;
        }
        self.splice_story(work, slot, parts, (start, start), &text)?;
        put_u32(&mut self.word, FIB_CCP_TEXT + slot as usize * 4, 1)?;
        if let Some(index) = slot.bounds()
            && let Some(table) = self.story_table(work, slot, index)?
            && let Some(terminal) = table.cps.last_mut()
        {
            // Word ends the bounds two CPs after the story.
            *terminal = 3;
        }
        Ok(())
    }

    /// Set the type of the main-story field that begins at `cp`.
    pub(crate) fn set_main_field_type(&mut self, cp: u32, kind: u8) {
        if let Some(table) = self.cp_tables.iter_mut().find(|t| t.index == PLCFFLD_MOM)
            && let Ok(i) = table.cps.binary_search(&cp)
            && let Some(record) = table.records.get_mut(i * 2 + 1)
        {
            *record = kind;
        }
    }

    /// Record that the main-story field that ends at `cp` has a separator.
    pub(crate) fn set_main_field_separated(&mut self, cp: u32) {
        if let Some(table) = self.cp_tables.iter_mut().find(|t| t.index == PLCFFLD_MOM)
            && let Ok(i) = table.cps.binary_search(&cp)
            && let Some(flags) = table.records.get_mut(i * 2 + 1)
        {
            *flags |= 0x80;
        }
    }

    /// Whether `at` lies between the first and the last character of a
    /// field of the story.
    pub(crate) fn is_inside_field(&self, slot: StorySlot, at: u32) -> Result<bool> {
        let (first, _) = self.story_range(slot as usize)?;
        let depth = |cps: &[u32], records: &[u8], at: u32| {
            cps.iter()
                .zip(records.chunks_exact(2))
                .take_while(|(cp, _)| **cp < at)
                .fold(0i32, |depth, (_, record)| match record[0] & 0x1f {
                    0x13 => depth + 1,
                    0x15 => depth - 1,
                    _ => depth,
                })
        };
        if slot == StorySlot::Main {
            return Ok(self
                .cp_tables
                .iter()
                .find(|t| t.index == PLCFFLD_MOM)
                .is_some_and(|t| depth(&t.cps, &t.records, at) != 0));
        }
        Ok(parse_cp_table(&self.word, &self.table, slot.fields(), 2)?
            .is_some_and(|t| depth(&t.cps, &t.records, at - first) != 0))
    }

    /// `start..end` divided where the text pieces and the character
    /// formatting change, without the characters that stand for notes,
    /// pictures and drawings.
    pub(crate) fn formatted_ranges(&self, start: u32, end: u32) -> Result<Vec<(u32, u32)>> {
        let mut ranges: Vec<(u32, u32)> = Vec::new();
        let mut last: Option<(u32, &[u8])> = None;
        for (cp, unit) in (start..end).zip(read_units(&self.word, &self.pieces, start, end)?) {
            if matches!(unit, 0x01 | 0x02 | 0x05 | 0x08) {
                last = None;
                continue;
            }
            let piece = super::containing_piece(&self.pieces, cp)
                .ok_or_else(|| corrupted("character has no text piece"))?
                .start;
            let fc = self.fc_at_cp(cp)?;
            let index = self.chpx.partition_point(|run| run.start <= fc);
            let run = index
                .checked_sub(1)
                .and_then(|i| self.chpx.get(i))
                .filter(|run| fc < run.end)
                .ok_or_else(|| corrupted("character has no CHPX formatting"))?;
            match ranges.last_mut() {
                Some(range) if last == Some((piece, &run.grpprl)) => range.1 = cp + 1,
                _ => ranges.push((cp, cp + 1)),
            }
            last = Some((piece, &run.grpprl));
        }
        Ok(ranges)
    }

    /// The whole paragraphs `start..end` with their formatting and fields.
    pub(crate) fn capture_story(&self, start: u32, end: u32) -> Result<StoryText> {
        if !self.story_range_is_free(start, end)? {
            return Err(corrupted("the text holds an anchored range"));
        }
        let mut output = StoryText::default();
        self.capture_text(&mut output, start, end)?;
        for slot in [StorySlot::Footnote, StorySlot::Header, StorySlot::Endnote] {
            let (first, limit) = self.story_range(slot as usize)?;
            if start < first || end > limit {
                continue;
            }
            if let Some(table) = parse_cp_table(&self.word, &self.table, slot.fields(), 2)? {
                for (cp, record) in table.cps.iter().zip(table.records.chunks_exact(2)) {
                    let cp = first + cp;
                    if start <= cp && cp < end {
                        output.fields.push((cp - start, [record[0], record[1]]));
                    }
                }
            }
        }
        Ok(output)
    }

    fn capture_text(&self, output: &mut StoryText, start: u32, end: u32) -> Result<()> {
        let base = output.len()?;
        let text = self.decode_text_range(start, end)?;
        let mut begin = start;
        for (cp, unit) in (start..end).zip(text.encode_utf16()) {
            if super::containing_piece(&self.pieces, cp).is_none_or(|p| p.prm != [0, 0]) {
                return Err(corrupted("the text uses a piece property modifier"));
            }
            let chpx = self.character_grpprl_at(cp)?;
            output.units.push(unit);
            match output.runs.last_mut() {
                Some((count, last)) if *last == chpx => *count += 1,
                _ => output.runs.push((1, chpx)),
            }
            if matches!(unit, 0x0d | 0x07) {
                let papx = self.paragraph_papx_at(cp)?.grpprl.clone();
                output.paragraphs.push((cp + 1 - begin, papx));
                begin = cp + 1;
            }
        }
        output.closed = base + begin - start;
        Ok(())
    }

    /// Remove a header or note document when none of its parts has text, with
    /// the last mark of a document that then has no story after the main one.
    pub(crate) fn drop_empty_story(&mut self, work: &mut Splices, slot: StorySlot) -> Result<()> {
        let (start, end) = self.story_range(slot as usize)?;
        let Some(bounds) = slot.bounds() else {
            return Ok(());
        };
        let empty = self
            .story_table(work, slot, bounds)?
            .is_none_or(|t| t.cps[..t.cps.len() - 1].iter().all(|&cp| cp == 0));
        if !empty || end - start > 1 {
            return Ok(());
        }
        let last = self.pieces.last().map_or(0, |p| p.end);
        let mut others = 0u32;
        for story in [1, 2, 4, 5, 6, 7] {
            if story != slot as usize {
                others = others.saturating_add(self.story_length(story)?);
            }
        }
        let end = if others == 0 { last } else { end };
        if start < end {
            delete_piece_range(&mut self.pieces, start, end)?;
            self.shift_story_cps(slot, start, end - start, 0, last)?;
        }
        put_u32(&mut self.word, FIB_CCP_TEXT + slot as usize * 4, 0)?;
        for &(index, _) in slot.tables() {
            work.tables.retain(|t| t.index != index);
            put_fib_pair(&mut self.word, index, 0, 0)?;
        }
        Ok(())
    }

    /// The CP of the reference of a note.
    pub(crate) fn note_reference(&self, slot: StorySlot, index: usize) -> Option<u32> {
        let table = self
            .cp_tables
            .iter()
            .find(|t| Some(t.index) == slot.references())?;
        let (_, cps) = table.cps.split_last()?;
        cps.get(index).copied()
    }

    /// Insert the text of a note whose reference is at `at` already, and
    /// return its place among the notes.
    pub(crate) fn insert_note_text(
        &mut self,
        work: &mut Splices,
        slot: StorySlot,
        at: u32,
        text: &StoryText,
        record: &[u8],
    ) -> Result<usize> {
        let (Some(references), Some(bounds)) = (slot.references(), slot.bounds()) else {
            return Err(corrupted("the story has no notes"));
        };
        let main = self.main_ccp;
        let table = self.cp_table_mut(references, record.len(), main);
        let index = table.cps[..table.cps.len() - 1].partition_point(|&cp| cp < at);
        super::properties::insert_entry(table, at, record)?;
        if self.story_length(slot as usize)? == 0 {
            Self::put_story_bounds(work, slot, vec![0, 0]);
            self.create_story(work, slot, 1)?;
        }
        let table = self
            .story_table(work, slot, bounds)?
            .ok_or_else(|| corrupted("the notes have no bounds"))?;
        let start = *table
            .cps
            .get(index)
            .filter(|_| index + 1 < table.cps.len())
            .ok_or_else(|| corrupted("the notes disagree with their references"))?;
        table.cps.insert(index, start);
        let (origin, _) = self.story_range(slot as usize)?;
        let start = origin + start;
        self.splice_checked(work, slot, index, (start, start), text)?;
        Ok(index)
    }

    /// Remove a note and its reference at `at`.
    pub(crate) fn remove_note_text(
        &mut self,
        work: &mut Splices,
        slot: StorySlot,
        index: usize,
        at: u32,
    ) -> Result<()> {
        let (Some(references), Some(bounds)) = (slot.references(), slot.bounds()) else {
            return Err(corrupted("the story has no notes"));
        };
        let main = self.main_ccp;
        let size = if slot == StorySlot::Comment { 30 } else { 2 };
        let table = self.cp_table_mut(references, size, main);
        super::properties::remove_entries(table, at, at + 1, size)?;
        if table.cps.len() == 1 {
            self.cp_tables.retain(|t| t.index != references);
            put_fib_pair(&mut self.word, references, 0, 0)?;
        }
        self.splice_checked(
            work,
            StorySlot::Main,
            0,
            (at, at + 1),
            &StoryText::default(),
        )?;
        let table = self
            .story_table(work, slot, bounds)?
            .ok_or_else(|| corrupted("the notes have no bounds"))?;
        let (Some(&from), Some(&to)) = (table.cps.get(index), table.cps.get(index + 1)) else {
            return Err(corrupted("the notes disagree with their references"));
        };
        let (origin, _) = self.story_range(slot as usize)?;
        self.splice_checked(
            work,
            slot,
            index,
            (origin + from, origin + to),
            &StoryText::default(),
        )?;
        if let Some(table) = self.story_table(work, slot, bounds)? {
            table.cps.remove(index);
        }
        self.drop_empty_story(work, slot)
    }

    /// Write the tables the splices changed, and publish them together.
    pub(crate) fn finish_splices(&mut self, mut work: Splices) -> Result<()> {
        // An edit of another story does not write the tables of this one
        // again, so they precede the ones that every edit writes.
        let papx = match work.text {
            Some(reclaimed) => {
                let plc = self.papx_bin_table(reclaimed)?;
                let tables: Vec<usize> = work
                    .tables
                    .iter()
                    .map(|table| table.index)
                    .chain(work.blocks.iter().map(|b| b.0))
                    .collect();
                self.reclaim_tables(&tables)?;
                Some(plc)
            },
            None => None,
        };
        for (index, bytes) in work.blocks {
            append_table_block(&mut self.word, &mut self.table, index, &bytes)?;
        }
        for table in &work.tables {
            if table.cps.len() == 1 {
                put_fib_pair(&mut self.word, table.index, 0, 0)?;
                continue;
            }
            let mut bytes = Vec::with_capacity(table.cps.len() * 4 + table.records.len());
            for cp in &table.cps {
                bytes.extend_from_slice(&cp.to_le_bytes());
            }
            bytes.extend_from_slice(&table.records);
            append_table_block(&mut self.word, &mut self.table, table.index, &bytes)?;
        }
        if let Some(plc) = papx {
            self.rewrite_chpx()?;
            self.write_appended_papx(&mut work.papx, &plc)?;
            self.own_pages = true;
        }
        self.append_clx_and_cp_tables()?;
        if self.section_bounds == super::SectionBounds::ValidSource {
            self.section_bounds = super::SectionBounds::Rewritten;
        }
        self.patch_sizes()?;
        self.commit()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::body_text::{CharacterValue, StoryParagraph};
    use crate::tracked_revision::Limits;
    use litchi_core::Position;

    #[test]
    fn word_relative_toggles_on_both_marks_are_byte_exact_noops() {
        let mut builder = crate::Builder::new();
        builder.add_paragraph("Body").unwrap();
        builder.set_odd_header("Title");
        let mut bytes = std::io::Cursor::new(Vec::new());
        builder.build().unwrap().write_to(&mut bytes).unwrap();
        let mut editor = RevisionEditor::open(bytes.into_inner(), Limits::default()).unwrap();
        let at = editor.main_ccp - 1;
        let op = crate::sprm_operations::SPRM_C_F_BOLD;
        for cp in [at, editor.document_mark().unwrap()] {
            editor
                .stage_character_sprms(cp, cp + 1, &[op], &[0x35, 0x08, 0x81], true)
                .unwrap();
        }
        editor.commit().unwrap();
        let before = editor.finish().unwrap();
        let doc = crate::Package::from_bytes(&before).unwrap();
        let mut edit = doc.edit().unwrap();
        let mark = crate::CpRange::new(at, at + 1).unwrap();
        edit.format_story_text(mark, CharacterValue::Bold(true))
            .unwrap();
        assert!(edit.commit().unwrap().package().to_bytes().unwrap() == before);
    }

    #[test]
    fn word_reads_the_final_body_mark_after_the_header_story() {
        for header_first in [false, true] {
            let mut builder = crate::Builder::new();
            builder.add_paragraph("Body").unwrap();
            if header_first {
                builder.set_odd_header("Title");
            }
            let mut bytes = std::io::Cursor::new(Vec::new());
            builder.build().unwrap().write_to(&mut bytes).unwrap();
            let package = crate::Package::from_bytes(bytes.get_ref()).unwrap();
            let mut edit = package.edit().unwrap();
            let end = edit.body_paragraph_range(Position::new(0)).unwrap().end();
            let mark = crate::CpRange::new(end, end + 1).unwrap();
            edit.format_story_text(mark, CharacterValue::Size(36))
                .unwrap();
            let mut saved = edit.commit().unwrap().into_parts().0;
            if !header_first {
                let mut edit = saved.edit().unwrap();
                let mut content = StoryParagraph::default();
                content.text = "Title";
                edit.add_header_footer(
                    Position::new(0),
                    crate::HeaderFooterType::OddPageHeader,
                    &content,
                )
                .unwrap();
                saved = edit.commit().unwrap().into_parts().0;
            }
            let editor =
                RevisionEditor::open(saved.to_bytes().unwrap(), Limits::default()).unwrap();
            assert_eq!(editor.main_ccp, end + 1);
            let last = editor.document_mark().unwrap();
            let group = editor.character_grpprl_at(end).unwrap();
            assert!(!group.is_empty());
            assert_eq!(group, editor.character_grpprl_at(last).unwrap());
            let mut edit = saved.edit().unwrap();
            edit.format_story_text(mark, CharacterValue::Size(36))
                .unwrap();
            assert_eq!(
                saved.to_bytes().unwrap(),
                edit.commit().unwrap().package().to_bytes().unwrap()
            );
        }
    }
}
