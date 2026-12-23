//! Column formats, quote prefixes and merges as one worksheet-feature edit.
//!
//! Every item is read against the original workbook. These kinds touch
//! different records, so a run mixes them and spans sheets. A second change
//! of the same target, or the opposite one of the same kind, starts a new run.

use super::super::super::{
    Nav,
    layout::{columns, number_format},
    node::Item,
    owner::SheetHandle,
    structure,
};
use super::{
    Action, Area, CellAssignment, CellProofState, CellTarget, Plan, Props, Reference, Result,
    SemanticLimits, TransactionError, Xls, admit_cell_property, native_value_error,
};
use crate::format::xls::feature_write::{native, parse_area};
use crate::format::xls::write::{self, WRITE_ENTRY_OVERHEAD, WriteCommit};
use crate::path::PathArg;
use litchi_xls::sheet_features::edit::{CellAppearance, MergeChange};
use std::collections::HashSet;

/// Visit the packed kind and coordinate of every target of a change.
fn visit_targets(plan: &Plan, visit: &mut dyn FnMut(u64)) {
    let sheet = plan.target.sheet;
    let pack = |kind: u64, sheet: usize, row: u16, column: u16| {
        kind << 62 | (sheet as u64) << 32 | u64::from(row) << 16 | u64::from(column)
    };
    match &plan.action {
        Action::Column(change) => visit(pack(0, sheet, 0, change.column.into())),
        Action::Prefix(cells, _) => {
            for cell in cells {
                let at = cell.reference;
                visit(pack(1, cell.sheet, at.row(), at.column().into()));
            }
        },
        Action::Merge(areas, _) => {
            for area in areas {
                visit(pack(2, sheet, area.first_row, area.first_column));
            }
        },
        _ => {},
    }
}

/// The targets of a feature run and the direction of its two-way kinds.
#[derive(Default)]
pub(super) struct Staged {
    targets: HashSet<u64>,
    prefix: Option<bool>,
    merge: Option<bool>,
}

impl Staged {
    pub(super) fn conflicts(&self, plan: &Plan) -> bool {
        let mut conflict = match plan.action {
            Action::Prefix(_, on) => self.prefix == Some(!on),
            Action::Merge(_, add) => self.merge == Some(!add),
            _ => false,
        };
        visit_targets(plan, &mut |target| {
            conflict |= self.targets.contains(&target)
        });
        conflict
    }

    pub(super) fn stage(&mut self, plan: &Plan) -> Result<()> {
        let count = match &plan.action {
            Action::Prefix(cells, on) => {
                self.prefix = Some(*on);
                cells.len()
            },
            Action::Merge(areas, add) => {
                self.merge = Some(*add);
                areas.len()
            },
            _ => 1,
        };
        self.targets
            .try_reserve(count)
            .map_err(|source| TransactionError::Allocation { source })?;
        visit_targets(plan, &mut |target| {
            self.targets.insert(target);
        });
        Ok(())
    }
}

/// A merge of one range, or of a list on the sheet or an anchor cell.
fn plan_merge(
    file: &Xls,
    node: &super::super::super::Node<'_>,
    value: &crate::props::PropValue<'_>,
    limits: &SemanticLimits,
) -> Result<Option<Plan>> {
    let text = value.as_text().unwrap_or_default();
    structure::admit(1, text.len().max(WRITE_ENTRY_OVERHEAD), limits)?;
    let sheet = node.sheet_position();
    let enabled = write::merges::toggle(value);
    let areas = match (node.item(), enabled) {
        (Item::Range(range), _) => {
            let (r, c, end, last) = range.rect;
            let rect = Area::new(r as u16, c as u16, end as u16, last as u16);
            if enabled.is_none() && parse_area(text) != Some(rect) {
                return Ok(None);
            }
            vec![rect]
        },
        (Item::Cell(cell), Some(false)) => match file.cell_merge(sheet, cell.at()) {
            Some(rect) if cell.at() == (rect.first_row.into(), rect.first_column.into()) => {
                vec![rect]
            },
            _ => return Ok(None),
        },
        (Item::Cell(_), _) => match parse_area(text) {
            Some(rect) => vec![rect],
            None => return Ok(None),
        },
        (Item::Sheet(tab), None)
            if tab.handle.is_grid() && !text.trim().eq_ignore_ascii_case("sweep") =>
        {
            write::merges::ranges(value, limits)?
        },
        _ => return Ok(None),
    };
    let exists = |area: &Area| {
        file.cell_merge(sheet, (area.first_row.into(), area.first_column.into())) == Some(*area)
    };
    let add = enabled.unwrap_or(true);
    if !add && !exists(&areas[0]) {
        return Ok(None);
    }
    Ok(Some(Plan {
        target: CellTarget {
            sheet,
            reference: Reference::new(areas[0].first_row.into(), areas[0].first_column.into())
                .map_err(native_value_error)?,
            present: false,
            formula: false,
        },
        staged_bytes: text.len().max(areas.len() * WRITE_ENTRY_OVERHEAD),
        changed: !add || !areas.iter().all(exists),
        action: Action::Merge(areas, add),
        patch_bytes: 0,
        original: CellProofState::Absent,
    }))
}

pub(super) fn plan(
    file: &Xls,
    path: &PathArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    preflush: bool,
) -> Result<Option<Plan>> {
    let Some(step) = path.path().steps().last() else {
        return Ok(None);
    };
    let column =
        step.name().eq_ignore_ascii_case("col") || step.name().eq_ignore_ascii_case("column");
    let prefix = matches!(props.as_slice(),[(key,_)] if key.eq_ignore_ascii_case("quotePrefix"));
    let merge = match props.as_slice() {
        [(key, value)] if key.eq_ignore_ascii_case("merge") => Some(value),
        _ => None,
    };
    if !column && !prefix && merge.is_none() {
        return Ok(None);
    }
    let node = crate::path::resolve::get(&Nav::coordinates(file), path)?;
    if let Some(value) = merge {
        return plan_merge(file, &node, value, limits);
    }
    let sheet = node.sheet_position();
    let (action, reference, changed, bytes) = match node.item() {
        Item::Column(col) if column => {
            let Some(mut change) = columns::admit(props)? else {
                return Ok(None);
            };
            if change.best_fit == Some(true) {
                return Ok(None);
            }
            change.column = col.index as u8;
            let Some(handle) = SheetHandle::at(file, sheet)? else {
                return Ok(None);
            };
            let held = handle.eager_worksheet()?.column_layout(change.column);
            let code = held
                .and_then(|c| number_format(file, c.format_index()))
                .map(|v| v.to_string());
            let code = code.as_deref().unwrap_or("General");
            let changed = !(change.code == code
                || change.code.eq_ignore_ascii_case("General")
                    && code.eq_ignore_ascii_case("General"))
                || change
                    .width
                    .is_some_and(|v| held.is_none_or(|c| c.width_256ths() != v))
                || change
                    .hidden
                    .is_some_and(|v| held.is_some_and(|c| c.is_hidden()) != v)
                || change
                    .best_fit
                    .is_some_and(|v| held.is_some_and(|c| c.is_best_fit()) != v)
                || change
                    .level
                    .is_some_and(|v| held.map_or(0, |c| c.outline_level()) != v)
                || change
                    .collapsed
                    .is_some_and(|v| held.is_some_and(|c| c.is_collapsed()) != v);
            let bytes = 16 + change.code.len();
            structure::admit(1, bytes, limits)?;
            (
                Action::Column(change),
                Reference::new(0, col.index).map_err(native_value_error)?,
                changed,
                bytes,
            )
        },
        Item::Cell(_) | Item::Range(_) if prefix => {
            let plan = admit_cell_property(props, limits)?;
            let CellAssignment::Format(change) = plan.assignment else {
                return Ok(None);
            };
            let Some(on) = change.format.quote_prefix else {
                return Ok(None);
            };
            let (r, c, end, last) = match node.item() {
                Item::Cell(cell) => {
                    let (r, c) = cell.at();
                    (r, c, r, c)
                },
                Item::Range(range) => range.rect,
                _ => return Ok(None),
            };
            let count = ((end - r + 1) * (last - c + 1)) as usize;
            let bytes = plan.staged_bytes.saturating_mul(count);
            structure::admit(count, bytes, limits)?;
            let mut cells = Vec::new();
            let mut changed = false;
            // A pending run of cell values can supply the cells. The
            // transaction plans again once that run has published.
            if !preflush {
                let Some(handle) = SheetHandle::at(file, sheet)? else {
                    return Ok(None);
                };
                let grid = handle.eager_worksheet()?;
                for row in r..=end {
                    for col in c..=last {
                        let Some(cell) = grid.get_cell(row, col) else {
                            return Ok(None);
                        };
                        changed |= grid
                            .formatting()
                            .extended_format(cell.xf_index())
                            .is_some_and(|xf| xf.quote_prefix())
                            != on;
                        cells.push(CellTarget {
                            sheet,
                            reference: Reference::new(row, col).map_err(native_value_error)?,
                            present: true,
                            formula: false,
                        });
                    }
                }
            }
            (
                Action::Prefix(cells, on),
                Reference::new(r, c).map_err(native_value_error)?,
                changed,
                bytes,
            )
        },
        _ => return Ok(None),
    };
    file.admit_edit_for_write()?;
    Ok(Some(Plan {
        target: CellTarget {
            sheet,
            reference,
            present: false,
            formula: false,
        },
        action,
        changed,
        staged_bytes: bytes,
        patch_bytes: 0,
        original: CellProofState::Absent,
    }))
}

/// Apply the items to one feature edit, at one snapshot of the workbook.
#[inline(never)]
pub(super) fn apply(
    file: &Xls,
    items: &[super::Item],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let mut cells = Vec::new();
    let mut appearance = CellAppearance::default();
    for item in items {
        if let Action::Prefix(targets, on) = &item.plan.action {
            cells.extend_from_slice(targets);
            appearance.format.quote_prefix = Some(*on);
        }
    }
    let mut edit = file.feature_edit(limits.max_snapshot_bytes())?;
    let mut prior = None;
    if !cells.is_empty() {
        let stored: Vec<_> = cells.iter().map(|c| (c.sheet, c.reference)).collect();
        if edit.set_cell_appearance(&stored, &appearance).is_err() {
            // A worksheet layout the XF remap cannot represent.
            let commit = write::prefix::set(file, &cells, &appearance, limits)?;
            if items
                .iter()
                .all(|item| matches!(item.plan.action, Action::Prefix(..)))
            {
                return Ok(commit);
            }
            edit = commit.after.feature_edit(
                limits
                    .max_snapshot_bytes()
                    .saturating_sub(commit.snapshot_bytes),
            )?;
            prior = Some(commit);
        }
    }
    let mut next = items.iter().map(|item| item.plan.target.sheet).min();
    while let Some(sheet) = next {
        next = None;
        let mut formats = Vec::new();
        let mut areas = Vec::new();
        let mut added = true;
        for item in items {
            let other = item.plan.target.sheet;
            if other > sheet && next.is_none_or(|next| other < next) {
                next = Some(other);
            }
            if other != sheet {
                continue;
            }
            match &item.plan.action {
                Action::Column(change) => formats.push(change.clone()),
                Action::Merge(ranges, add) => {
                    areas.extend_from_slice(ranges);
                    added = *add;
                },
                _ => {},
            }
        }
        if !formats.is_empty() {
            edit.set_column_formats(sheet, &formats)
                .map_err(|e| native(e).with_property_wire("numberformat"))?;
        }
        if !areas.is_empty() {
            let change = if added {
                MergeChange::Add(&areas)
            } else {
                MergeChange::Remove(&areas)
            };
            edit.change_merges(sheet, change)
                .map_err(|e| native(e).with_property_wire("merge"))?;
        }
    }
    match prior {
        Some(commit) => commit.with_features(edit, limits),
        None => file.publish_features(edit.commit().map_err(native)?, limits),
    }
}
