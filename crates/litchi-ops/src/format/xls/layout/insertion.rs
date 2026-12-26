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
use super::{Path, Xls, axis_path};
use crate::batch::{BatchItem, BatchOp};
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

pub(super) fn apply(
    lines: &[Line],
    shift: WriteCommit,
    axis: Axis,
    sheet: usize,
    index: usize,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let moved = !shift.before.same_snapshot(&shift.after);
    let remaining = if moved {
        limits
            .max_snapshot_bytes()
            .saturating_sub(shift.snapshot_bytes)
    } else {
        limits.max_snapshot_bytes()
    };
    let mut edit = shift
        .after
        .editable_package_with_snapshot_limit(remaining)?
        .edit()
        .map_err(native_edit_error)?;
    match axis {
        Axis::Row => {
            for (offset, line) in lines.iter().enumerate() {
                let index = index + offset;
                let row = index as u16;
                if line.layout.size.is_none() {
                    edit.ensure_row(sheet, row).map_err(native_edit_error)?;
                }
                if line.layout.size.is_some() || line.layout.hidden.is_some() {
                    line.layout.apply_row(&mut edit, sheet, row)?;
                }
                for col in 0..line.cells {
                    let cell = Reference::new(index as u32, col as u32)?;
                    edit.insert_cell(sheet, cell, Value::Blank)
                        .map_err(native_edit_error)?;
                }
            }
        },
        Axis::Column => {
            let line = &lines[0];
            let col = index as u8;
            if let Some(width) = line.layout.size {
                edit.set_column_width(sheet, col, width)
                    .map_err(native_edit_error)?;
            } else {
                edit.ensure_column(sheet, col).map_err(native_edit_error)?;
            }
            if let Some(hidden) = line.layout.hidden {
                edit.set_column_hidden(sheet, col, hidden)
                    .map_err(native_edit_error)?;
            }
        },
    }
    let native = edit.commit().map_err(native_edit_error)?;
    if !native.diagnostics().changed() {
        if !moved {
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
    if !moved {
        return Ok(result);
    }
    result.before = shift.before;
    result.patch = StepPatch::Sequence(Box::new((shift.patch, result.patch)));
    result.snapshot_bytes += shift.snapshot_bytes;
    Ok(result)
}

impl Xls {
    pub(crate) fn insert_row_run(
        &self,
        items: &[BatchItem<'_>],
        limits: &SemanticLimits,
        split: &mut usize,
    ) -> Result<(WriteCommit, Vec<Path<'static>>)> {
        self.admit_edit_for_write()?;
        let bad = || refusal(Code::InvalidArgument, "expected consecutive XLS rows");
        let mut lines = Vec::with_capacity(items.len());
        let mut sheet = 0;
        let mut start = 0;
        let mut paths = Vec::with_capacity(items.len());
        let mut expanded = 0;
        let reverse = items[0].index.is_some() && items[0].index == items[1].index;
        for (i, item) in items.iter().enumerate() {
            let BatchOp::Add { parent, node } = BatchOp::try_from(item)? else {
                return Err(bad());
            };
            if i == 0 {
                let parent = crate::path::resolve::get(&super::super::Nav::new(self), &parent)?;
                if parent.element() != super::Kind::Sheet {
                    return Err(bad());
                }
                sheet = parent.sheet_position();
                // Position-locked anchors depend on the row sizes established
                // by earlier insertions. Admit those commands individually.
                if self
                    .owner()
                    .sheet_feature_reader()?
                    .worksheet(sheet)?
                    .has_drawing_records()
                {
                    return Err(bad());
                }
                start = match item.index {
                    Some(n) => usize::try_from(n).map_err(|_| bad())?,
                    None => tail(parent.item(), Axis::Row)?,
                };
                if start.saturating_add(items.len()) >= Axis::Row.size() {
                    return Err(bad());
                }
            }
            let line = parse(&node, Axis::Row)?;
            expanded += line.cells.max(1);
            super::super::structure::admit(expanded, 16 * (lines.len() + 1 + expanded), limits)?;
            lines.push(line);
            paths.push(axis_path(
                sheet,
                Axis::Row,
                if reverse { start } else { start + i },
            ));
        }
        if reverse {
            lines.reverse();
        }
        self.preflight_snapshot_bytes(limits.max_snapshot_bytes(), lines.len() * 16)?;
        let shift = self.insert_span(Axis::Row, sheet, start, lines.len(), limits)?;
        let commit = apply(&lines, shift, Axis::Row, sheet, start, limits)?;
        // A switch from mini sectors to regular sectors leaves the last
        // mini-stream image in the compound file. Isolate that insertion.
        let before = commit.patch.before();
        let after = commit.patch.after();
        if commit.before.owner().cell_values()?.workbook_stream().len() < 4096
            && commit.after.owner().cell_values()?.workbook_stream().len() >= 4096
        {
            return Err(bad());
        }
        // A FAT sector is appended after the first data sector exceeding
        // the old FAT capacity. If this group wrote more than that, retry
        // near that boundary instead of bisecting the whole workbook.
        if before.get(44..48) != after.get(44..48) {
            let header = before.get(..48).ok_or_else(bad)?;
            let sector = if header[30] == 9 { 512 } else { 4096 };
            let fat = u32::from_le_bytes(header[44..].try_into().map_err(|_| bad())?);
            // Include the header, the extra data sector and its FAT sector.
            let end = (u64::from(fat) * (sector / 4) + 3) * sector;
            let (start, total) = (before.len() as u64, after.len() as u64);
            if total != end {
                if start < end && end < total {
                    // Use the observed growth only as a hint. Verify both
                    // halves independently, keeping recursion bounded.
                    let n = (end - start) * items.len() as u64 / (total - start);
                    let margin = 1 + items.len() / 16;
                    *split = (n as usize).clamp(margin, items.len() - margin);
                }
                return Err(bad());
            }
        }
        Ok((commit, paths))
    }
}
