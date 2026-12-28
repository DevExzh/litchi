//! Stage PAPX changes against stable paragraph positions. Plain assignments
//! keep their individual page writes. Decorations share a final repack.

use super::super::{PARAGRAPH_REVISIONS, table::external};
use super::{
    Edit, Error, MAX_PAPX_BYTES, MarkChange, ParagraphValue, Position, Refusal, Result,
    SPRM_P_HUGE_PAPX, papx_body_sprms,
};
use crate::body_text::{Change, ParagraphPositions};
use crate::parts::numbering::ListChanges;
use crate::parts::styles::StyleSheet;
use crate::tracked_revision::{PapxRun, Revision};
use std::collections::BTreeMap;

const DEPENDENCY: Error = Error::Refused(Refusal::ParagraphLayoutDependency);

pub(crate) struct Layouts {
    positions: ParagraphPositions,
    lists: Option<Box<ListChanges>>,
    sheet: StyleSheet,
    revisions: Vec<Revision>,
    changes: BTreeMap<usize, Vec<u8>>,
    pieces: Vec<(u32, u32)>,
    spans: Vec<(u32, u32, u32, usize)>,
    appended_bytes: usize,
    operations: usize,
    /// The editor holds the runs as the pages store them.
    reloaded: bool,
    /// Those runs, kept while assignments change nothing.
    stored: Option<Vec<PapxRun>>,
}

impl Layouts {
    pub(crate) fn new(edit: &Edit) -> Result<Self> {
        Ok(Self {
            positions: ParagraphPositions::new(&edit.editor)?,
            lists: None,
            sheet: edit.editor.stylesheet().map_err(Error::Invalid)?,
            revisions: edit.editor.revisions().map_err(Error::Invalid)?,
            changes: BTreeMap::new(),
            pieces: Vec::new(),
            spans: Vec::new(),
            appended_bytes: 0,
            operations: 0,
            reloaded: false,
            stored: None,
        })
    }

    /// Plain assignments retain a change per paragraph and append a new
    /// bin table per change. Combining them into a single page rewrite
    /// would alter both the patch and the bytes of the compound file.
    pub(crate) fn stage_direct(
        &mut self,
        edit: &mut Edit,
        position: Position,
        values: &[ParagraphValue],
    ) -> Result<Option<bool>> {
        if !self.revisions.is_empty() {
            return Ok(None);
        }
        if self.reloaded {
            return self.stage_direct_run(edit, position, values);
        }
        // The page writer uses the runs as the pages store them. The general
        // writer must still see the list in memory when nothing was staged.
        let stored = match self.stored.take() {
            Some(runs) => runs,
            None => edit
                .editor
                .stored_paragraph_runs()
                .map_err(Error::Invalid)?,
        };
        let memory = edit.editor.swap_paragraph_runs(stored);
        let result = self.stage_direct_run(edit, position, values);
        self.reloaded = matches!(result, Ok(Some(true)));
        if !self.reloaded {
            let stored = edit.editor.swap_paragraph_runs(memory);
            self.pieces.clear();
            if matches!(result, Ok(Some(false))) {
                self.stored = Some(stored);
            }
        }
        result
    }

    fn stage_direct_run(
        &mut self,
        edit: &mut Edit,
        position: Position,
        values: &[ParagraphValue],
    ) -> Result<Option<bool>> {
        let slot = position.get();
        let (start, mark) = self
            .positions
            .range(slot)
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let start = edit
            .editor
            .after_section_breaks(start, mark)
            .map_err(Error::Invalid)?;
        self.spans.clear();
        if !edit
            .editor
            .plan_paragraph_layout(slot, start, mark, &mut self.pieces, &mut self.spans)
            .unwrap_or(false)
        {
            return Ok(None);
        }
        let &[(_, begin, limit, _)] = self.spans.as_slice() else {
            return Ok(None);
        };
        let before = edit.editor.paragraph_grpprl(mark).map_err(Error::Invalid)?;
        if papx_body_sprms(before.get(2..).ok_or(DEPENDENCY)?)?
            .iter()
            .any(|s| PARAGRAPH_REVISIONS.contains(&s.opcode))
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        let after = Edit::updated_layout(&before, None, values, &self.sheet)?;
        if after == before {
            return Ok(Some(false));
        }
        if after.len() > MAX_PAPX_BYTES {
            return Err(DEPENDENCY);
        }
        edit.ensure_operation_capacity()?;
        if !edit
            .editor
            .stage_direct_page(start, begin, limit, &after)
            .map_err(Error::Invalid)?
        {
            return Ok(None);
        }
        edit.changes.push(Change::Mark(MarkChange::ParagraphLayout {
            position,
            before,
            after,
        }));
        self.operations += 1;
        Ok(Some(true))
    }

    /// Whether the last paragraph lies in several pieces, which have to be
    /// written together.
    pub(crate) fn is_divided(&self) -> bool {
        self.spans.len() > 1
    }

    pub(crate) fn publish_direct(&mut self, edit: &mut Edit) -> Result<()> {
        if self.operations > 0 {
            edit.editor.commit().map_err(Error::Invalid)?;
            self.operations = 0;
        }
        Ok(())
    }

    pub(crate) fn stage(
        &mut self,
        edit: &Edit,
        position: Position,
        style: Option<u16>,
        values: &[ParagraphValue],
    ) -> Result<bool> {
        let slot = position.get();
        let (start, mark) = self
            .positions
            .range(slot)
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let start = edit
            .editor
            .after_section_breaks(start, mark)
            .map_err(Error::Invalid)?;
        if self
            .revisions
            .iter()
            .any(|r| r.start_cp <= mark && start < r.end_cp)
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        let mut original;
        let before = if let Some(staged) = self.changes.get(&slot) {
            staged
        } else {
            original = edit.editor.paragraph_grpprl(mark).map_err(Error::Invalid)?;
            if original.get(2..4) == Some(&SPRM_P_HUGE_PAPX.to_le_bytes()) {
                // [MS-DOC] 2.6.2. A huge PAPX has a zero style header and
                // one pointer. Its PrcData may be shared with other marks.
                if original[..2] != [0, 0] || original.len() != 8 {
                    return Err(DEPENDENCY);
                }
                let offset =
                    u32::from_le_bytes(original[4..].try_into().map_err(|_error| DEPENDENCY)?);
                let body = external::referenced(edit.editor.data(), Some(offset))
                    .map_err(|_error| DEPENDENCY)?;
                original.truncate(2);
                original.extend(body);
            }
            if papx_body_sprms(original.get(2..).ok_or(DEPENDENCY)?)?
                .iter()
                .any(|s| PARAGRAPH_REVISIONS.contains(&s.opcode))
            {
                return Err(Error::Refused(Refusal::TrackedText));
            }
            &original
        };
        let mut resolved;
        let mut new_list = None;
        let values = if let Some(index) = values
            .iter()
            .position(|v| matches!(v, ParagraphValue::List { .. }))
        {
            if self.lists.is_none() {
                self.lists = Some(Box::new(ListChanges::new(edit)?));
            }
            let lists = self.lists.as_ref().ok_or(DEPENDENCY)?;
            resolved = values.to_vec();
            let mut previous = slot;
            let mut begin = start;
            new_list = lists.resolve(&mut resolved[index], &self.sheet, before, || {
                let Some(index) = previous.checked_sub(1) else {
                    return Ok(None);
                };
                previous = index;
                let (head, end) = self.positions.range(previous).ok_or(DEPENDENCY)?;
                if end + 1 != begin {
                    return Ok(None);
                }
                begin = head;
                match self.changes.get(&previous) {
                    Some(data) => Ok(Some(data.clone())),
                    None => edit
                        .editor
                        .paragraph_grpprl(end)
                        .map(Some)
                        .map_err(Error::Invalid),
                }
            })?;
            if new_list.is_some() {
                let lists = self.lists.as_mut().ok_or(DEPENDENCY)?;
                if lists.added.is_empty() {
                    // Refuse here what could not be extended later.
                    edit.editor.list_records().map_err(|_error| DEPENDENCY)?;
                }
                if lists.stored.structures().len() + lists.added.len() >= 0x7ff0 {
                    return Err(DEPENDENCY);
                }
            }
            &resolved
        } else {
            values
        };
        let after = Edit::updated_layout(before, style, values, &self.sheet)?;
        if &after == before {
            return Ok(false);
        }
        let observed = edit
            .changes
            .len()
            .saturating_add(edit.auxiliary_operations)
            .saturating_add(self.operations + 1);
        let limit = edit.source.transaction_limits.operations;
        if observed > limit {
            return Err(Error::Refused(Refusal::OperationLimit { observed, limit }));
        }
        // The external PrcData length replaces the two-byte style index.
        let stored = |n| if n > MAX_PAPX_BYTES { n } else { 0 };
        if stored(after.len()) > 0
            && (after[..2] != [0, 0] || after.len() - 2 > crate::writer::fkp::MAX_PRC_DATA_GRPPRL)
        {
            return Err(DEPENDENCY);
        }
        let prior = self.changes.get(&slot);
        let bytes = (self.appended_bytes - prior.map_or(0, |v| stored(v.len())))
            .checked_add(stored(after.len()))
            .ok_or(DEPENDENCY)?;
        if bytes > 0 && u32::try_from(edit.editor.data().len().saturating_add(bytes)).is_err() {
            return Err(DEPENDENCY);
        }
        if prior.is_none() {
            let count = self.spans.len();
            let valid = edit.editor.plan_paragraph_layout(
                slot,
                start,
                mark,
                &mut self.pieces,
                &mut self.spans,
            );
            if !matches!(valid, Ok(true)) {
                self.spans.truncate(count);
                valid.map_err(Error::Invalid)?;
                return Err(DEPENDENCY);
            }
        }
        self.appended_bytes = bytes;
        if let Some(new_list) = new_list {
            self.lists.as_mut().ok_or(DEPENDENCY)?.added.push(new_list);
        }
        self.changes.insert(slot, after);
        self.operations += 1;
        Ok(true)
    }

    pub(crate) fn apply(mut self, edit: &mut Edit) -> Result<()> {
        if self.changes.is_empty() {
            return Ok(());
        }
        let mut data = external::Data {
            source: edit.editor.data(),
            appended: Vec::new(),
        };
        for after in self.changes.values_mut() {
            if after.len() > MAX_PAPX_BYTES {
                let offset = data.append(&after[2..]).map_err(|_error| DEPENDENCY)?;
                after.truncate(2);
                after.extend(SPRM_P_HUGE_PAPX.to_le_bytes());
                after.extend(offset);
            }
        }
        let mut entries = Vec::with_capacity(self.spans.len());
        for (start, begin, limit, slot) in self.spans {
            let after = self.changes.get(&slot).ok_or(DEPENDENCY)?;
            entries.push((start, begin, limit, after.as_slice()));
        }
        if !edit
            .editor
            .write_layouts(&entries, &data.appended, self.lists.as_deref())
            .map_err(Error::Invalid)?
        {
            return Err(DEPENDENCY);
        }
        // As for external table properties, exact snapshot undo retains the
        // shared Data stream without exposing physical offsets in a patch.
        edit.auxiliary_changed = true;
        edit.auxiliary_operations += self.operations;
        Ok(())
    }
}
