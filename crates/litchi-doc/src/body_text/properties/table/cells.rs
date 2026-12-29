//! Change one cell or the same column in every row of a table.

use super::{COMPLEX, Edit, Error, INVALID, Refusal, Result, external, resize::Resize};
use crate::body_text::{has_structural_content, stories};
use crate::tracked_revision::{Splices, StorySlot, StoryText};
use crate::{CpRange, Row};

impl Edit {
    pub(crate) fn change_cells(
        &mut self,
        rows: &[Row],
        at: usize,
        insert: Option<(&str, i16)>,
    ) -> Result<()> {
        self.ensure_structural_capacity()?;
        let at = u8::try_from(at).map_err(|_| INVALID)?;
        let count =
            u8::try_from(rows.first().ok_or(INVALID)?.cells_slice().len()).map_err(|_| INVALID)?;
        if !(1..=63).contains(&count)
            || at > count
            || (insert.is_none() && at == count)
            || rows
                .iter()
                .any(|r| r.cells_slice().len() != usize::from(count))
        {
            return Err(INVALID);
        }
        let width = insert.map(|(_, w)| w);
        let resize = Resize { at, count, width };
        let added = if let Some((text, w)) = insert {
            if count == 63 || !(1..=31680).contains(&w) || has_structural_content(text) {
                return Err(INVALID);
            }
            rows.len().saturating_mul(text.encode_utf16().count() + 1)
        } else {
            0
        };
        self.ensure_replacement_capacity(added)?;
        let mut layouts = Vec::with_capacity(rows.len());
        let mut data = external::Data {
            source: self.editor.data(),
            appended: Vec::new(),
        };
        let mut edits = Vec::with_capacity(rows.len());
        let mut next = None;
        for row in rows {
            super::rows::check_template(row)?;
            let range = self.row_range(row)?;
            if next.is_some_and(|cp| cp != range.start) {
                return Err(COMPLEX);
            }
            next = Some(range.end);
            if let Some(w) = width {
                let grid = &row.properties().ok_or(COMPLEX)?.cell_boundaries;
                let first = *grid.first().ok_or(COMPLEX)?;
                let end = *grid.last().ok_or(COMPLEX)?;
                if i32::from(end) + i32::from(w) - i32::from(first.min(0)) > 31680 {
                    return Err(INVALID);
                }
            }
            let mark = range.end - 1;
            let cells = row.cells_slice();
            let mut start = range.start;
            for cell in cells {
                let r = cell
                    .cp_range()
                    .filter(|c| c.start == start && c.end > start && c.end <= mark)
                    .ok_or(COMPLEX)?;
                if self
                    .editor
                    .main_units(r.end - 1, r.end)
                    .map_err(Error::Invalid)?
                    != [7]
                {
                    return Err(COMPLEX);
                }
                start = r.end;
            }
            if start != mark {
                return Err(COMPLEX);
            }
            let source = cells[usize::from(at.min(count - 1))]
                .cp_range()
                .ok_or(COMPLEX)?;
            let mut text = StoryText::default();
            let change = if let Some((value, _)) = insert {
                let point = if at == count { mark } else { source.start };
                let chpx = self
                    .editor
                    .character_grpprl_at(source.end - 1)
                    .map_err(Error::Invalid)?;
                text.text(value, &stories::plain(&chpx)?);
                text.table_mark(&self.editor, source.end - 1)
                    .map_err(Error::Invalid)?;
                CpRange {
                    start: point,
                    end: point,
                }
            } else {
                source
            };
            self.check_row_boundaries(change)?;
            edits.push((change, text));
            if count == 1 && insert.is_none() {
                continue;
            }
            let before = external::row_mark(&self.editor, mark)?;
            let copies = external::RowProperties::read(before, data.source)?;
            let mut after = before[..2].to_vec();
            after.extend(copies.resize(&mut data, &resize)?);
            if after.len() > super::super::MAX_PAPX_BYTES {
                return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
            }
            layouts.push((mark, after));
        }
        if layouts.is_empty() {
            return self.remove_table_rows(rows);
        }
        let first = self.row_range(rows.first().ok_or(COMPLEX)?)?;
        let last = self.row_range(rows.last().ok_or(COMPLEX)?)?;
        self.refuse_tracked(first.start, last.end)?;
        let mut editor = self.editor.table_candidate().map_err(Error::Invalid)?;
        if !editor
            .replace_row_layouts(&layouts, &data.appended)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
        }
        let mut work = Splices::default();
        for (r, text) in edits.into_iter().rev() {
            editor
                .splice_story(&mut work, StorySlot::Main, 0, (r.start, r.end), &text)
                .map_err(stories::anchored)?;
        }
        self.adopt_stories(editor, work, added)
    }
}
