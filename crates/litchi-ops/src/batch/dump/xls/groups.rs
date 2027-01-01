//! Restore supported result ranges after their individual values and formats.
use super::super::{FileFormat, Out, Props, replay_cost, trial};
use crate::{
    Key,
    format::{workbook::Label, xls::write::groups::available},
};
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xls::{
    DataTable, DataTableInputCell as Input, DataTableKind, Worksheet, sheet_features::Area,
};

#[derive(Default)]
pub(super) struct Groups {
    items: Vec<(String, Props<'static>)>,
    growth: usize,
    large: bool,
}

fn table_expression(table: &DataTable) -> Option<String> {
    let name = |input| match input {
        Input::Present { row, col } => {
            Some(Label::cell(col.into(), row.into()).as_str().to_owned())
        },
        Input::Deleted => None,
    };
    Some(match *table.kind() {
        DataTableKind::OneVariable { input, .. } if table.row_orientation() => {
            format!("TABLE({},)", name(input)?)
        },
        DataTableKind::OneVariable { input, .. } => format!("TABLE(,{})", name(input)?),
        DataTableKind::TwoVariable {
            row_input,
            column_input,
        } => format!("TABLE({},{})", name(row_input)?, name(column_input)?),
    })
}

impl Groups {
    pub(super) fn collect(
        &mut self,
        grid: &Worksheet,
        sheet: usize,
        accept: &mut dyn FnMut(&litchi_xls::Cell, &str) -> bool,
    ) -> [bool; 2] {
        let mut skipped = [false; 2];
        let mut push = |area: Area, key, text: String| {
            let n = (usize::from(area.last_row - area.first_row) + 1)
                * (usize::from(area.last_column - area.first_column) + 1);
            let label = Label::range(
                (area.first_column.into(), area.first_row.into()),
                (area.last_column.into(), area.last_row.into()),
            );
            self.items.push((
                format!("/sheet[{sheet}]/{}", label.as_str()),
                Props::new().with(Key::wire(key), text),
            ));
            // Allow the maximum Array record, new row blocks and a
            // per-cell change in both directions of the history.
            self.growth = self.growth.saturating_add(12_288 + 1536 * n);
            self.large |= n > 1024;
        };
        for owner in grid.array_formulas() {
            let r = owner.range();
            let area = Area::new(
                r.first().row(),
                r.first().col().into(),
                r.last().row(),
                r.last().col().into(),
            );
            if available(grid, area)
                && let Some(cell) = grid.get_cell(area.first_row.into(), area.first_column.into())
                && let Some(text) = cell.display_formula()
                && text.encode_utf16().count() <= 8192
                && accept(cell, text)
            {
                push(area, "arrayformula", text.to_owned());
            } else {
                skipped[0] = true;
            }
        }
        for table in grid.data_tables() {
            let r = table.range();
            let area = Area::new(
                r.first_row(),
                r.first_col().into(),
                r.last_row(),
                r.last_col().into(),
            );
            // A new TABLE has pending results. Do not erase stored values in
            // files where Excel has already calculated any of its members.
            if available(grid, area)
                && table.validate_inputs().is_ok()
                && let Some(text) = table_expression(table)
                && (area.first_row..=area.last_row).all(|row| {
                    (area.first_column..=area.last_column).all(|col| {
                        grid.get_cell(row.into(), col.into()).is_some_and(|cell| {
                            matches!(cell.value(), CellValue::Empty) && table.owns_formula(cell)
                        })
                    })
                })
            {
                push(area, "formula", text);
            } else {
                skipped[1] = true;
            }
        }
        skipped
    }

    pub(super) fn emit(self, out: &mut Out, source: usize) {
        if settle(
            out,
            source,
            self.items,
            self.growth,
            Addition::FormulaGroup { large: self.large },
        ) {
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedElement,
                "dump omitted XLS formula groups at the replay limit",
            ));
        }
    }
}

pub(super) enum Addition {
    Colors,
    FormulaGroup { large: bool },
}

/// Insert optional cell assignments before protection. A large formula
/// group needs a trial. Colors yield immediately to an already full plan.
#[inline(never)]
pub(super) fn settle(
    out: &mut Out,
    source: usize,
    items: Vec<(String, Props<'static>)>,
    growth: usize,
    addition: Addition,
) -> bool {
    let count = items.len();
    if count == 0 {
        return false;
    }
    let start = out.items.len();
    let (_, remaining, size) = replay_cost::remaining(&out.items, source, 0, &mut None);
    if remaining == 0 && matches!(addition, Addition::Colors) {
        return true;
    }
    let before = out
        .items
        .iter()
        .position(|item| {
            replay_cost::assigns(item, "protect")
                || replay_cost::assigns(item, "workbook.lockStructure")
        })
        .unwrap_or(start);
    for (path, props) in items {
        out.set(&path, props);
    }
    out.items[before..].rotate_right(count);
    let mut ranks = vec![0; out.items.len()];
    for (i, rank) in ranks[before..before + count].iter_mut().enumerate() {
        *rank = i as u32 + 1;
    }
    let bytes = size.saturating_add(growth).saturating_mul(2);
    let mut omitted = false;
    trial::settle(
        FileFormat::Xls,
        &mut out.items,
        &mut ranks,
        matches!(addition, Addition::FormulaGroup { large: true })
            || bytes.saturating_mul(count + start - before) > remaining,
        &|items, _| items.count().saturating_mul(bytes),
        &mut |_, _, _| omitted = true,
    );
    omitted
}
