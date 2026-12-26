//! Insertion properties on the new axis, after references and existing cells have moved.

use super::super::{
    node::Item,
    spec::COLS,
    write::{StepPatch, finish_commit},
};
use super::{
    Axis, BIFF8_COLUMNS, Code, LayoutAssignments, Result, SemanticLimits, WriteCommit,
    admit_layout, native_edit_error, refusal,
};
use crate::{NewNode, Props, registry::Operation, value::Scalar};
use litchi_core::sheet::Worksheet as _;
use litchi_xls::cell_values::{Reference, Value};

#[derive(Default)]
pub(super) struct Line {
    pub(super) column: Option<usize>,
    pub(super) cells: usize,
    layout: LayoutAssignments,
}

pub(super) fn parse(node: &NewNode<'_>, axis: Axis) -> Result<Line> {
    static KEYS: [[&str; 3]; 2] = [["width", "hidden", "name"], ["height", "hidden", "cols"]];
    let mut line = Line::default();
    let mut layout = Props::new();
    let mut seen = [false; 3];
    for (key, value) in node.props().iter() {
        let k = key.as_str();
        let err = |code, msg| refusal(code, msg).with_property_wire(k);
        let Some(i) = KEYS[usize::from(axis == Axis::Row)]
            .iter()
            .position(|v| k.eq_ignore_ascii_case(v))
        else {
            return Err(err(
                Code::UnsupportedProperty,
                "unsupported property for worksheet insertion",
            ));
        };
        if std::mem::replace(&mut seen[i], true) {
            return Err(err(
                Code::InvalidArgument,
                "duplicate worksheet insertion property",
            ));
        }
        let bad = || err(Code::InvalidValue, "invalid worksheet insertion property");
        match (axis, i) {
            (Axis::Row, 2) => {
                line.cells = COLS
                    .prepare(Operation::Add, value, |(), v| match v {
                        Some(Scalar::Int(n)) => Ok(n as usize),
                        _ => Err(bad()),
                    })
                    .map_err(|e| e.with_property_wire(k))?;
            },
            (Axis::Column, 2) => {
                let col = litchi_sheet::Column::from_a1(value.as_text().ok_or_else(bad)?)
                    .map_err(|_| bad())?
                    .get() as usize;
                if col >= BIFF8_COLUMNS {
                    return Err(bad());
                }
                line.column = Some(col);
            },
            (Axis::Column, 0)
                if value.as_text().is_some_and(|raw| {
                    raw.trim().ends_with(|c: char| c.is_ascii_alphabetic())
                        && crate::value::Length::parse(raw).is_ok_and(|n| n.emu() >= 0)
                }) =>
            {
                return Err(err(
                    Code::UnsupportedProperty,
                    "specify the column width in character units",
                ));
            },
            _ => layout.push(key.reborrow(), value.reborrow()),
        }
    }
    line.layout = admit_layout(axis, &layout)?;
    Ok(line)
}

pub(super) fn tail(parent: &Item<'_>, axis: Axis) -> Result<usize> {
    let Item::Sheet(sheet) = parent else {
        return Err(refusal(Code::InvalidPath, "expected a worksheet"));
    };
    let ws = sheet.handle.eager_worksheet()?;
    let (_, _, rows, cols) = ws.dimensions().unwrap_or_default();
    Ok(match axis {
        Axis::Row => ws
            .row_layouts()
            .map(|r| usize::from(r.row()) + 1)
            .max()
            .unwrap_or(0)
            .max(rows as usize),
        Axis::Column => ws
            .column_layouts()
            .iter()
            .filter(|c| !c.includes_default_column_formatting())
            .map(|c| usize::from(c.last_column()) + 1)
            .max()
            .unwrap_or(0)
            .max(cols as usize),
    })
}

impl Line {
    pub(super) fn apply(
        self,
        shift: WriteCommit,
        axis: Axis,
        sheet: usize,
        index: usize,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let remaining = limits
            .max_snapshot_bytes()
            .saturating_sub(shift.snapshot_bytes);
        let mut edit = shift
            .after
            .editable_package_with_snapshot_limit(remaining)?
            .edit()
            .map_err(native_edit_error)?;
        match axis {
            Axis::Row => {
                let row = index as u16;
                if self.layout.size.is_none() && self.layout.hidden != Some(true) {
                    edit.ensure_row(sheet, row).map_err(native_edit_error)?;
                } else {
                    self.layout.apply_row(&mut edit, sheet, row)?;
                }
                for col in 0..self.cells {
                    let cell = Reference::new(index as u32, col as u32)?;
                    edit.insert_cell(sheet, cell, Value::Blank)
                        .map_err(native_edit_error)?;
                }
            },
            Axis::Column => {
                let col = index as u8;
                if let Some(width) = self.layout.size {
                    edit.set_column_width(sheet, col, width)
                        .map_err(native_edit_error)?;
                } else {
                    edit.ensure_column(sheet, col).map_err(native_edit_error)?;
                }
                if let Some(hidden) = self.layout.hidden {
                    edit.set_column_hidden(sheet, col, hidden)
                        .map_err(native_edit_error)?;
                }
            },
        }
        let native = edit.commit().map_err(native_edit_error)?;
        if !native.diagnostics().changed() {
            if shift.before.same_snapshot(&shift.after) {
                return Err(refusal(
                    Code::NotFound,
                    "no worksheet records or references would move",
                ));
            }
            return Ok(shift);
        }
        let mut result = finish_commit(
            &shift.after,
            native,
            1,
            &limits.with_snapshot_budget(remaining),
        )?;
        result.before = shift.before;
        result.patch = StepPatch::Sequence(Box::new((shift.patch, result.patch)));
        result.snapshot_bytes += shift.snapshot_bytes;
        Ok(result)
    }
}
