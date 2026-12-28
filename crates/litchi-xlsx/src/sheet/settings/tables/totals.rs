//! Keep each totals cell and its ListObject declaration in one edit.

use super::{
    Commit, EditOptions, Function, Package, Result, editable, holds_total, invalid, subtotal,
    total_refused,
};
use crate::{Address, Cell, Content, Formula, Rect, Value};

fn function_refused(reason: &'static str) -> crate::Error {
    crate::Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        "table_total",
        reason,
    )
}

impl Package {
    /// Update the functions and labels of a visible table totals row in column order.
    /// An omitted list preserves that property. An empty slot clears it.
    ///
    /// # Errors
    /// Refuses conflicting totals, protected sheets and custom formulas that
    /// cannot be kept intact.
    #[doc(hidden)]
    #[cold]
    pub fn set_table_totals(
        &self,
        sheet: usize,
        index: usize,
        functions: Option<&[Option<Function>]>,
        labels: Option<&[String]>,
        options: EditOptions,
    ) -> Result<Commit> {
        let mut edit = self.edit_worksheet_settings(options)?;
        let uri = edit.table_uri(sheet, index)?;
        let xml = edit.staged.blob(&uri)?;
        let mut tags = Vec::new();
        let table = crate::table::with_column_tags(xml, &mut tags)?
            .ok_or_else(|| invalid("missing table definition"))?;
        if table.totals_row_count != Some(1) || table.totals_row_shown == Some(false) {
            return Err(total_refused("a visible totals row is required"));
        }
        let area = table.range()?;
        let row = area.end().0 - 1;
        let first = area
            .start()
            .row()
            .get()
            .checked_add(table.header_row_count.unwrap_or(1))
            .filter(|&start| start <= row)
            .ok_or_else(|| total_refused("the totals row overlaps the header"))?;
        let width = table.columns.len();
        if tags.len() != width
            || functions.is_some_and(|v| v.len() != width)
            || labels.is_some_and(|v| v.len() != width)
        {
            return Err(invalid("totals must match the table width"));
        }
        let missing = || invalid("missing table worksheet");
        let grid = self.workbook_ref().sheet(sheet)?.ok_or_else(missing)?;
        let mut cells = self.edit_with_options(options)?;
        let mut ws = cells.sheet(sheet)?.ok_or_else(missing)?;
        let mut output = Vec::new();
        let mut copied = 0;
        let mut written = false;
        for (i, (column, tag)) in table.columns.iter().zip(tags).enumerate() {
            let old = column.total_label()?;
            let label = labels.map_or(old.as_deref(), |v| {
                (!v[i].is_empty()).then_some(v[i].as_str())
            });
            let function = functions.map_or(column.totals_row_function, |v| v[i]);
            let change = function != column.totals_row_function || label != old.as_deref();
            let selected =
                function.is_some() && functions.is_some() || label.is_some() && labels.is_some();
            if !(change || selected) {
                continue;
            }
            if function.is_some() && label.is_some() {
                return Err(total_refused(
                    "a column cannot have both a total function and a label",
                ));
            }
            let col = area.start().column().get() + i as u32;
            let at = Address::at(row, col)?;
            let cell = grid.cell(at)?;
            let stored = cell.stored();
            if column.totals_row_formula.is_some() || function == Some(Function::Custom) {
                if change
                    || !matches!((stored, &column.totals_row_formula),
                    (Some(Cell::Formula(formula)), Some(total)) if formula.text() == total.text)
                {
                    return Err(function_refused(
                        "changing a custom total requires its formula",
                    ));
                }
                continue;
            }
            if change {
                output.extend_from_slice(&xml[copied..tag.start]);
                output.extend_from_slice(&super::attrs(
                    &xml[tag.clone()],
                    &[
                        ("totalsRowFunction", function.map(|v| v.as_str().to_owned())),
                        (
                            "totalsRowLabel",
                            label.map(crate::workbook::edit::encoded_heading),
                        ),
                    ],
                )?);
                copied = tag.end;
            }
            if let Some(f) = function {
                let range = Rect::at(first, col, row, col + 1)
                    .map_err(|_| function_refused("a totals function requires data rows"))?;
                let formula = format!("SUBTOTAL({},{})", subtotal(f), range.a1());
                if let Some(Cell::Formula(source)) = stored
                    && holds_total(stored, f)
                {
                    // Excel also saves a structured reference to the data column.
                    let arg = source
                        .text()
                        .split_once(',')
                        .and_then(|(_, tail)| tail.trim().strip_suffix(')'));
                    if arg.is_some_and(|arg| {
                        let name = column.heading();
                        let local = arg.strip_prefix(&table.display_name).unwrap_or(arg);
                        local.strip_prefix('[').and_then(|s| s.strip_suffix(']'))
                            == Some(name.as_str())
                            || arg.replace('$', "").eq_ignore_ascii_case(&range.a1())
                    }) {
                        continue;
                    }
                }
                ws.set(at, Content::Formula(Formula::new(formula)?))?;
            } else if let Some(text) = label {
                if matches!(stored, Some(Cell::Value(Value::Text(t))) if t.as_str() == text) {
                    continue;
                }
                ws.set(at, Content::from(text))?;
            } else {
                ws.clear(at)?;
            }
            written = true;
        }
        if written || copied != 0 {
            editable(edit.staged.blob(&edit.staged.worksheet(sheet)?)?)?;
        }
        if copied != 0 {
            output.extend_from_slice(&xml[copied..]);
            crate::parse_table_xml(&output)?.ok_or_else(|| invalid("invalid edited table"))?;
        }
        if written {
            let cells = cells.commit()?.into_package();
            edit.staged.update_all(&mut |opc| {
                *opc = cells.opc().clone();
                Ok(())
            })?;
        }
        if copied != 0 {
            edit.staged.replace_blob(&uri, output)?;
        }
        edit.commit()
    }
}
