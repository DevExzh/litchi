//! Stage direct PAPX changes against stable paragraph positions. Each original
//! page is read once at publication even for a long sequence of layout sets.

use super::super::{PARAGRAPH_REVISIONS, table::external};
use super::{
    Edit, Error, MAX_PAPX_BYTES, ParagraphValue, Position, Refusal, Result, SPRM_P_HUGE_PAPX,
    papx_body_sprms,
};
use crate::body_text::ParagraphPositions;
use crate::parts::styles::StyleSheet;
use crate::tracked_revision::Revision;
use std::collections::BTreeMap;

const DEPENDENCY: Error = Error::Refused(Refusal::ParagraphLayoutDependency);

pub(crate) struct Layouts {
    positions: ParagraphPositions,
    sheet: StyleSheet,
    revisions: Vec<Revision>,
    changes: BTreeMap<usize, Vec<u8>>,
    operations: usize,
}

impl Layouts {
    pub(crate) fn new(edit: &Edit) -> Result<Self> {
        Ok(Self {
            positions: ParagraphPositions::new(&edit.editor)?,
            sheet: edit.editor.stylesheet().map_err(Error::Invalid)?,
            revisions: edit.editor.revisions().map_err(Error::Invalid)?,
            changes: BTreeMap::new(),
            operations: 0,
        })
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
        self.changes.insert(slot, after);
        self.operations += 1;
        Ok(true)
    }

    pub(crate) fn apply(self, edit: &mut Edit) -> Result<()> {
        if self.changes.is_empty() {
            return Ok(());
        }
        let mut data = external::Data {
            source: edit.editor.data(),
            appended: Vec::new(),
        };
        let mut entries = Vec::with_capacity(self.changes.len());
        for (slot, mut after) in self.changes {
            let (start, mark) = self.positions.range(slot).ok_or(DEPENDENCY)?;
            if after.len() > MAX_PAPX_BYTES {
                if after[..2] != [0, 0] {
                    return Err(DEPENDENCY);
                }
                let offset = data.append(&after[2..]).map_err(|_error| DEPENDENCY)?;
                after.truncate(2);
                after.extend(SPRM_P_HUGE_PAPX.to_le_bytes());
                after.extend(offset);
            }
            entries.push((start, mark, after));
        }
        if !edit
            .editor
            .write_paragraphs(&entries, &data.appended)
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
