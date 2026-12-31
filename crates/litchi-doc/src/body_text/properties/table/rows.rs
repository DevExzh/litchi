//! Splice whole top-level rows, including their cell marks and row PAPX.
use super::{
    COMPLEX, Edit, Error, INVALID, Refusal, Result, TableValue, VerticalMergeStatus, external,
};
use crate::body_text::{has_structural_content, stories};
use crate::parts::tap::CellMergeStatus;
use crate::tracked_revision::{RevisionEditor, Splices, StorySlot, StoryText};
use crate::{CpRange, Row, Table};
use litchi_core::Position;

pub(super) fn check_merge(row: &Row) -> Result<()> {
    if row.cells_slice().iter().any(|c| {
        c.vertical_merge_status()
            .is_some_and(|s| s != VerticalMergeStatus::None)
    }) {
        return Err(Error::Refused(Refusal::VerticallyMergedRow));
    }
    Ok(())
}

pub(super) fn check_template(source: &Row) -> Result<()> {
    if source.cells_slice().iter().any(|c| {
        c.properties()
            .is_some_and(|p| p.merge_status != CellMergeStatus::None)
    }) {
        return Err(Error::Refused(Refusal::TransferDependency {
            dependency: "horizontal merge",
        }));
    }
    check_merge(source)?;
    if source
        .cells_slice()
        .iter()
        .any(|c| c.direct_paragraph_indices().count() != c.paragraphs_including_nested().len())
    {
        return Err(Error::Refused(Refusal::NestedTable));
    }
    Ok(())
}

impl Edit {
    pub(super) fn row_range(&self, row: &Row) -> Result<CpRange> {
        let r = row
            .cp_range()
            .filter(|r| !r.is_empty() && r.end < self.editor.main_story_cp_len())
            .ok_or(COMPLEX)?;
        external::row_mark(&self.editor, r.end - 1)?;
        if r.start != 0 {
            let prev = r.start - 1;
            let unit = self
                .editor
                .main_units(prev, r.start)
                .map_err(Error::Invalid)?;
            // The projection starts at the first depth-one paragraph.
            // A preceding inner mark belongs to the same outer cell.
            let depth = self
                .editor
                .table_depth_at_mark(prev)
                .map_err(Error::Invalid)?;
            if depth > 1 || (unit == [13] && depth != 0) {
                return Err(Error::Refused(Refusal::NestedTable));
            }
            match unit.as_slice() {
                [7] => {
                    external::row_mark(&self.editor, prev)?;
                },
                [13] => {},
                [12] if self
                    .editor
                    .after_section_breaks(prev, r.start)
                    .map_err(Error::Invalid)?
                    == r.start => {},
                _ => return Err(COMPLEX),
            }
        }
        Ok(r)
    }

    pub(super) fn check_row_content(&self, range: CpRange) -> Result<()> {
        self.check_block(range, None)
    }

    pub(super) fn check_block(&self, range: CpRange, swap: Option<CpRange>) -> Result<()> {
        self.check_boundaries(range, true, swap)?;
        if !range.is_empty()
            && !self
                .editor
                .safe_markers(range.start, range.end, true)
                .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::AnchoredContent));
        }
        self.refuse_tracked(range.start, range.end)
    }

    pub(super) fn check_row_boundaries(&self, range: CpRange) -> Result<()> {
        self.check_boundaries(range, false, None)
    }

    pub(super) fn check_boundaries(
        &self,
        range: CpRange,
        transfer: bool,
        swap: Option<CpRange>,
    ) -> Result<()> {
        if let Some(dependency) = self.editor.row_dependency(range, transfer, swap) {
            return Err(Error::Refused(Refusal::TransferDependency { dependency }));
        }
        for cp in [range.start, range.end] {
            if self
                .editor
                .is_inside_field(StorySlot::Main, cp)
                .map_err(Error::Invalid)?
            {
                return Err(Error::Refused(Refusal::ComplexField));
            }
        }
        Ok(())
    }

    pub(super) fn splice_rows(
        &mut self,
        mut editor: RevisionEditor,
        range: CpRange,
        text: &StoryText,
        copy: Option<CpRange>,
        separator: Option<u32>,
    ) -> Result<()> {
        self.ensure_structural_capacity()?;
        let added = text.len().map_err(Error::Invalid)? as usize + usize::from(separator.is_some());
        self.ensure_replacement_capacity(added)?;
        let mut work = Splices::default();
        editor
            .splice_block(&mut work, range, text)
            .map_err(stories::anchored)?;
        if let Some(cp) = separator {
            editor
                .separate_tables(&mut work, cp)
                .map_err(stories::anchored)?;
        }
        let span = match copy {
            Some(r) => (
                r,
                Some(range.start + u32::from(separator == Some(range.start))),
            ),
            None => (range, None),
        };
        let carried = editor
            .carry_anchors(
                &self.editor,
                &mut work,
                &[span, (range, None)],
                copy.is_some(),
                None,
            )
            .map_err(stories::anchored)?;
        self.ensure_replacement_capacity(added + carried)?;
        editor
            .release_block_pictures(&self.editor, range)
            .map_err(Error::Invalid)?;
        let unresolved = editor
            .release_block_objects(&self.editor, range)
            .map_err(Error::Invalid)?;
        self.adopt_stories(editor, work, added + carried)?;
        self.retained_object |= unresolved;
        Ok(())
    }

    pub(crate) fn remove_table_rows(&mut self, rows: &[Row]) -> Result<()> {
        let first = self.row_range(rows.first().ok_or(COMPLEX)?)?;
        let range = match rows {
            [_] => first,
            _ => first.cover(self.row_range(rows.last().ok_or(COMPLEX)?)?),
        };
        if self
            .editor
            .exposes_nested_table(range.start, range.end)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::NestedTable));
        }
        self.check_row_content(range)?;
        let editor = self.editor.table_candidate().map_err(Error::Invalid)?;
        self.splice_rows(editor, range, &StoryText::default(), None, None)
    }

    pub(crate) fn remove_table_row(&mut self, row: &Row) -> Result<()> {
        check_merge(row)?;
        self.remove_table_rows(std::slice::from_ref(row))
    }

    pub(super) fn row_insertion<'t>(
        &self,
        table: &'t Table,
        position: Position,
    ) -> Result<(&'t Row, u32)> {
        let rows = table.iter_rows().as_slice();
        let (template, at) = match rows.get(position.get()) {
            Some(row) => (row, self.row_range(row)?.start),
            None if position.get() == rows.len() => {
                let row = rows.last().ok_or(COMPLEX)?;
                (row, self.row_range(row)?.end)
            },
            None => return Err(INVALID),
        };
        if rows.get(position.get()).is_some_and(|r| {
            r.cells_slice()
                .iter()
                .any(|c| c.vertical_merge_status() == Some(VerticalMergeStatus::Merged))
        }) {
            return Err(Error::Refused(Refusal::VerticallyMergedRow));
        }
        Ok((template, at))
    }

    pub(crate) fn insert_table_row(
        &mut self,
        table: &Table,
        position: Position,
        copy: Option<&Row>,
        cells: &[&str],
        values: &[TableValue],
    ) -> Result<()> {
        let (template, at) = self.row_insertion(table, position)?;
        let insertion = CpRange { start: at, end: at };
        self.check_row_content(insertion)?;
        let source = copy.unwrap_or(template);
        check_template(source)?;
        let r = self.row_range(source)?;
        let mut editor = self.editor.table_candidate().map_err(Error::Invalid)?;
        let text = if copy.is_some() {
            if !cells.is_empty() {
                return Err(INVALID);
            }
            self.ensure_replacement_capacity(r.len() as usize)?;
            self.check_row_content(r)?;
            let mut text = editor.capture_row(r).map_err(stories::anchored)?;
            let mark = template.cp_range().ok_or(COMPLEX)?.end - 1;
            external::place_row(&mut editor, &mut text, r.end - 1, mark)?;
            text
        } else {
            self.refuse_tracked(r.start, r.end)?;
            self.new_row_text(source, r, cells)?
        };
        let copied = copy.map(|_| r);
        if values.is_empty() {
            return self.splice_rows(editor, insertion, &text, copied, None);
        }
        // A formatting failure must also roll back the insertion. The new
        // mark is located by the actual number of UTF-16 units written.
        let mut candidate = self.clone();
        candidate.splice_rows(editor, insertion, &text, copied, None)?;
        let mut inserted = source.clone();
        inserted.set_cp_range(CpRange::new(at, at + text.len().map_err(Error::Invalid)?));
        candidate.set_rows(&[inserted], None, values)?;
        *self = candidate;
        Ok(())
    }

    fn new_row_text(&self, row: &Row, r: CpRange, cells: &[&str]) -> Result<StoryText> {
        if cells.len() > row.cells_slice().len() || cells.iter().any(|s| has_structural_content(s))
        {
            return Err(INVALID);
        }
        let length = cells.iter().fold(row.cells_slice().len() + 1, |n, s| {
            n.saturating_add(s.encode_utf16().count())
        });
        self.ensure_replacement_capacity(length)?;
        let mut text = StoryText::default();
        let mut start = r.start;
        for (i, cell) in row.cells_slice().iter().enumerate() {
            let range = cell
                .cp_range()
                .filter(|c| c.start == start && c.end > start && c.end < r.end)
                .ok_or(COMPLEX)?;
            let mark = range.end - 1;
            if self
                .editor
                .main_units(mark, range.end)
                .map_err(Error::Invalid)?
                != [7]
            {
                return Err(COMPLEX);
            }
            if let Some(value) = cells.get(i) {
                let chpx = self
                    .editor
                    .character_grpprl_at(start)
                    .map_err(Error::Invalid)?;
                text.text(value, &stories::plain(&chpx)?);
            }
            text.table_mark(&self.editor, mark)
                .map_err(Error::Invalid)?;
            start = range.end;
        }
        if start != r.end - 1 {
            return Err(COMPLEX);
        }
        text.table_mark(&self.editor, start)
            .map_err(Error::Invalid)?;
        Ok(text)
    }
}
