//! Read each addressed column or cell against the original worksheet.
//! A second edit of the same coordinate starts a new run.

use super::super::super::{
    Nav,
    layout::{columns, number_format},
    node::Item,
    owner::SheetHandle,
    structure,
};
use super::{
    Action, CellAssignment, CellProofState, CellTarget, Plan, Props, Reference, Result,
    SemanticLimits, Xls, admit_cell_property, native_value_error,
};
use crate::format::xls::write::{self, WriteCommit};
use crate::path::PathArg;
use litchi_xls::sheet_features::edit::{CellAppearance, MergeChange};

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
    if !column && !prefix {
        return Ok(None);
    }
    let node = crate::path::resolve::get(&Nav::coordinates(file), path)?;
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
            // A pending value run can supply the cells. The transaction
            // resolves this plan again once that run has published.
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

pub(super) fn apply(
    file: &Xls,
    items: &[super::Item],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let sheet = items[0].plan.target.sheet;
    match items[0].plan.action {
        Action::Merge(_, add) => {
            let mut areas = Vec::with_capacity(items.len());
            for item in items {
                if let Action::Merge(area, _) = item.plan.action {
                    areas.push(area);
                }
            }
            write::merges::apply(
                file,
                sheet,
                if add {
                    MergeChange::Add(&areas)
                } else {
                    MergeChange::Remove(&areas)
                },
                None,
                limits,
            )
        },
        Action::Column(_) => {
            let mut formats = Vec::with_capacity(items.len());
            for item in items {
                if let Action::Column(change) = &item.plan.action {
                    formats.push(change.clone());
                }
            }
            columns::apply(file, sheet, &formats, limits)
        },
        Action::Prefix(_, on) => {
            let mut cells = Vec::new();
            for item in items {
                if let Action::Prefix(targets, _) = &item.plan.action {
                    cells.extend_from_slice(targets);
                }
            }
            let mut change = CellAppearance::default();
            change.format.quote_prefix = Some(on);
            write::prefix::set(file, &cells, &change, limits)
        },
        _ => unreachable!("worksheet features run separately"),
    }
}
