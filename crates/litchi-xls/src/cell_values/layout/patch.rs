//! Reversible layout commands and verification of the published rows and columns.

use crate::cell_values::{
    Edit, Selector, Snapshot, layout, patch_error, tabs, verify_semantic_sheet,
};
use crate::{Error, Result};
use litchi_core::Position;
use litchi_core::patch::{PatchLimits, PatchOperation, ReversibleOperation};
use std::collections::BTreeMap;

fn row_state_json(state: layout::RowState, outline: bool) -> serde_json::Value {
    let mut value = serde_json::json!({
        "present": state.present,
        "height": state.height,
        "custom": state.custom,
        "hidden": state.hidden,
    });
    if outline {
        value["level"] = state.outline.level.into();
        value["collapsed"] = state.outline.collapsed.into();
    }
    value
}

fn column_state_json(
    state: layout::ColumnState,
    outline: bool,
    best_fit: bool,
) -> serde_json::Value {
    let mut value = serde_json::json!({
        "present": state.present,
        "width": state.width,
        "user_set": state.user_set,
        "hidden": state.hidden,
    });
    if outline {
        value["level"] = state.outline.level.into();
        value["collapsed"] = state.outline.collapsed.into();
    }
    if best_fit {
        value["best_fit"] = state.best_fit.into();
    }
    value
}

fn json_bool(value: &serde_json::Value, key: &str) -> Result<bool> {
    value
        .get(key)
        .and_then(serde_json::Value::as_bool)
        .ok_or_else(|| Error::InvalidData("layout patch state is malformed".into()))
}

fn json_u16(value: &serde_json::Value, key: &str) -> Result<u16> {
    value
        .get(key)
        .and_then(serde_json::Value::as_u64)
        .and_then(|value| u16::try_from(value).ok())
        .ok_or_else(|| Error::InvalidData("layout patch state is malformed".into()))
}

// Layout operations written before outline editing leave both bits alone.
fn parse_outline(value: &serde_json::Value, current: layout::Outline) -> Result<layout::Outline> {
    if value.get("level").is_none() && value.get("collapsed").is_none() {
        return Ok(current);
    }
    let level = u8::try_from(json_u16(value, "level")?)
        .map_err(|_| Error::InvalidData("layout patch level exceeds u8".into()))?;
    layout::Outline::validate(Some(level))?;
    Ok(layout::Outline {
        level,
        collapsed: json_bool(value, "collapsed")?,
    })
}

fn parse_row_state(
    value: &serde_json::Value,
    current: layout::Outline,
) -> Result<layout::RowState> {
    Ok(layout::RowState {
        present: json_bool(value, "present")?,
        height: json_u16(value, "height")?,
        custom: json_bool(value, "custom")?,
        hidden: json_bool(value, "hidden")?,
        outline: parse_outline(value, current)?,
    })
}

fn parse_column_state(
    value: &serde_json::Value,
    current: layout::ColumnState,
) -> Result<layout::ColumnState> {
    Ok(layout::ColumnState {
        present: json_bool(value, "present")?,
        width: json_u16(value, "width")?,
        user_set: json_bool(value, "user_set")?,
        hidden: json_bool(value, "hidden")?,
        outline: parse_outline(value, current.outline)?,
        best_fit: if value.get("best_fit").is_some() {
            json_bool(value, "best_fit")?
        } else {
            current.best_fit
        },
    })
}

pub(in crate::cell_values) fn append_layout_semantic(
    snapshot: &Snapshot,
    change: &layout::LayoutChange,
    limits: PatchLimits,
    operations: &mut Vec<ReversibleOperation>,
) -> Result<()> {
    let sheet_data = &snapshot.inner.sheets[change.sheet()];
    // Omitted fields keep their current value on replay. A plain resize
    // retains only the original layout fields in both patch directions.
    let outline = change.changes_outline();
    let (op, target, before, after) = match change {
        layout::LayoutChange::Row {
            row, before, after, ..
        } => (
            "row.layout",
            format!("sheet/{}/row/{row}", sheet_data.workbook_index),
            row_state_json(*before, outline),
            row_state_json(*after, outline),
        ),
        layout::LayoutChange::Column {
            column,
            before,
            after,
            ..
        } => (
            "column.layout",
            format!("sheet/{}/column/{column}", sheet_data.workbook_index),
            column_state_json(*before, outline, before.best_fit != after.best_fit),
            column_state_json(*after, outline, before.best_fit != after.best_fit),
        ),
    };
    let preconditions = |state: serde_json::Value| {
        let mut map = BTreeMap::new();
        map.insert(
            "sheet_name".to_string(),
            serde_json::Value::String(sheet_data.name.clone()),
        );
        map.insert("state".to_string(), state);
        map
    };
    let forward = PatchOperation::new(
        limits,
        op,
        target.clone(),
        preconditions(before.clone()),
        after.clone(),
    )
    .map_err(patch_error)?;
    let inverse = PatchOperation::new(limits, op, target, preconditions(after), before)
        .map_err(patch_error)?;
    operations.push(ReversibleOperation::new(forward, inverse));
    Ok(())
}

pub(in crate::cell_values) fn apply_layout_semantic(
    source: &Snapshot,
    transaction: &mut Edit,
    operation: &PatchOperation,
    sheet_names: &[String],
) -> Result<()> {
    let mut parts = operation.target.split('/');
    let sheet_position = (parts.next() == Some("sheet"))
        .then(|| parts.next()?.parse::<usize>().ok())
        .flatten()
        .ok_or_else(|| Error::InvalidData("layout patch target is malformed".into()))?;
    let axis = parts.next();
    let index = parts
        .next()
        .and_then(|value| value.parse::<u16>().ok())
        .ok_or_else(|| Error::InvalidData("layout patch target is malformed".into()))?;
    if parts.next().is_some() {
        return Err(Error::InvalidData(
            "layout patch target has trailing data".into(),
        ));
    }
    let sheet = verify_semantic_sheet(source, sheet_names, sheet_position, operation)?;
    let expected = operation
        .preconditions
        .get("state")
        .ok_or_else(|| Error::InvalidData("layout patch has no state".into()))?;
    let stream = transaction.sheet_stream(sheet)?;
    let selector = Selector::Position(Position::new(sheet_position));
    match (operation.op.as_str(), axis) {
        ("row.layout", Some("row")) => {
            let observed = layout::row_state(stream, index)?;
            if observed != parse_row_state(expected, observed.outline)? {
                return Err(Error::PatchConflict {
                    operation: "edit cells",
                    reason: "row layout patch precondition is stale",
                });
            }
            let after = parse_row_state(&operation.value, observed.outline)?;
            if observed.outline != after.outline {
                transaction.require_editable_outline()?;
            }
            transaction.stage_row_layout(selector, index, |state| *state = after)
        },
        ("column.layout", Some("column")) => {
            let column = u8::try_from(index)
                .map_err(|_error| Error::InvalidData("layout patch column exceeds u8".into()))?;
            let observed = layout::column_state(stream, column)?;
            if observed != parse_column_state(expected, observed)? {
                return Err(Error::PatchConflict {
                    operation: "edit cells",
                    reason: "column layout patch precondition is stale",
                });
            }
            let after = parse_column_state(&operation.value, observed)?;
            if observed.outline != after.outline || observed.best_fit != after.best_fit {
                transaction.require_editable_outline()?;
            }
            transaction.stage_column_layout(selector, column, |state| *state = after)
        },
        _ => Err(Error::InvalidData(
            "layout patch target is malformed".into(),
        )),
    }
}

/// Every non-no-op layout change reads back from the published candidate.
pub(in crate::cell_values) fn verify_layout_readback(
    snapshot: &Snapshot,
    changes: &[&layout::LayoutChange],
) -> Result<()> {
    if changes.is_empty() {
        return Ok(());
    }
    let catalog = tabs::catalog(&snapshot.inner.workbook_stream)?;
    let mut cursor = None;
    for change in changes {
        let workbook_index = snapshot
            .inner
            .sheets
            .get(change.sheet())
            .ok_or(Error::Internal("layout worksheet disappeared"))?
            .workbook_index;
        let tab = catalog
            .get(workbook_index)
            .ok_or(Error::Internal("layout worksheet tab disappeared"))?;
        let stream = &snapshot.inner.workbook_stream[tab.start..tab.end];
        let matches = match change {
            layout::LayoutChange::Row { row, after, .. } => {
                if after.present {
                    // The rebuilt ROW records are sorted. Continue from
                    // the last verified row while the targets ascend.
                    let offset = match cursor {
                        Some((sheet, previous, end))
                            if sheet == workbook_index && previous < *row =>
                        {
                            end
                        },
                        _ => 0,
                    };
                    let (actual, end, _) = layout::find_row(stream, offset, *row)?;
                    cursor = Some((workbook_index, *row, end));
                    actual == *after
                } else {
                    let observed = layout::row_state(stream, *row)?;
                    !observed.present
                        || (!observed.custom
                            && !observed.hidden
                            && observed.outline == layout::Outline::default())
                }
            },
            layout::LayoutChange::Column { column, after, .. } => {
                layout::column_state(stream, *column)? == *after
            },
        };
        if !matches {
            return Err(Error::Internal(
                "row or column layout failed semantic readback",
            ));
        }
    }
    Ok(())
}
