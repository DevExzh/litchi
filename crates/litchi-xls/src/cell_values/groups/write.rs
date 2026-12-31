//! Write one owner after its first Formula and a pointer at every result.
use super::{ARRAY, TABLE};
use crate::cell_values::{
    Edit, FormulaCache, Reference, Result, Selector, Storage, StructuralChange, StyleIndex, Value,
};
use crate::formula_metadata::{Cell, Range};
use crate::sheet_features::edit::CellLinks;
use crate::writer::biff;
use crate::{DataTable, DataTableInputCell, DataTableKind, Error};

/// An entire worksheet result range. The cells above and to the left of a
/// what-if table hold its model and trial values, outside the output range.
#[derive(Clone, Copy)]
pub enum FormulaGroup<'a> {
    /// A classic array formula, without the leading equals sign.
    Array(Range, &'a str),
    /// A one- or two-input what-if table.
    Table(DataTable),
}

impl Edit {
    pub(crate) fn set_formula_group(
        &mut self,
        selector: Selector<'_>,
        group: FormulaGroup<'_>,
    ) -> Result<()> {
        let sheet = self.require_sheet(selector, "write formula group")?;
        let (area, pointer, kind, payload, links) = match group {
            FormulaGroup::Array(area, expression) => {
                let (owner, links) = CellLinks::array(
                    self.formula_links.as_deref(),
                    &self.source.inner.workbook_stream,
                    self.source.inner.sheets[sheet].workbook_index,
                    area,
                    expression,
                )?;
                (
                    area,
                    owner.anchor_tokens(),
                    ARRAY,
                    owner.to_payload()?,
                    Some(links),
                )
            },
            FormulaGroup::Table(mut table) => {
                let r = table.range();
                let area = Range::new(
                    Cell::new(r.first_row(), r.first_col()),
                    Cell::new(r.last_row(), r.last_col()),
                )?;
                let valid = |input| {
                    matches!(input, DataTableInputCell::Present {row, col}
                    if !(r.first_row()-1..=r.last_row()).contains(&row) ||
                       !(r.first_col()-1..=r.last_col()).contains(&col))
                };
                if !match *table.kind() {
                    DataTableKind::OneVariable { input, .. } => valid(input),
                    DataTableKind::TwoVariable {
                        row_input,
                        column_input,
                    } => row_input != column_input && valid(row_input) && valid(column_input),
                } {
                    return Err(Error::InvalidFormula(
                        "use distinct input cells outside the data table and its headings".into(),
                    ));
                }
                table.set_always_calc(true);
                (
                    area,
                    table.ptg_tbl_tokens(),
                    TABLE,
                    table.to_payload(),
                    None,
                )
            },
        };
        // Do not leave part of a rectangle staged if a member conflicts.
        let mut staged = self.clone();
        let data = &self.source.inner.sheets[sheet];
        for row in area.first().row()..=area.last().row() {
            for column in area.first().col()..=area.last().col() {
                let reference = Reference { row, column };
                let before = data.unique_entry_index(reference)?.map(|index| {
                    let cell = &data.entries[index].cell;
                    (cell.storage, cell.value.clone(), cell.style)
                });
                let xf = before
                    .as_ref()
                    .map_or(StyleIndex::new(&self.source, 0)?, |c| c.2);
                let mut records = Vec::with_capacity(super::MEMBER);
                biff::write_formula(&mut records, row.into(), column.into(), xf.get(), &pointer)?;
                if Cell::new(row, column) == area.first() {
                    biff::write_record(&mut records, kind, &payload)?;
                }
                staged.stage_structural(StructuralChange::Cell {
                    sheet,
                    reference,
                    before,
                    after: Some((
                        Storage::Formula,
                        Value::FormulaCache(FormulaCache::Empty),
                        xf,
                    )),
                    records: Some(records),
                })?;
            }
        }
        if links.is_some() {
            staged.formula_links = links;
        }
        *self = staged;
        Ok(())
    }
}
