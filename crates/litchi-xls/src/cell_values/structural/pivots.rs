//! Pivot tables hold the ranges and sheet names of their data outside formulas.
use super::{AxisShift, Error, Result, binary, patch_ref8};
use crate::consolidation::{ConsolidationSource, DCON_REF_RECORD_TYPE, parse_source};
use crate::pivot_table::{SXVIEW_TYPE, view_header};
use crate::sheet_name::equivalent;

/// Both records hold the range of a worksheet table.
pub(super) use crate::list_object::{
    FEATURE11_RECORD_TYPE as TABLE_11, FEATURE12_RECORD_TYPE as TABLE_12,
};

fn blocked(what: &str, name: &str) -> Error {
    Error::UnsupportedFeature(format!(
        "inserting or deleting here would break {what} {name:?}. Make this change in Excel"
    ))
}

/// Whether the shift starts at or before the end of `[first, last]` on its
/// axis, and whether it inserts or deletes inside.
#[inline(never)]
fn reach(rows: [u16; 2], columns: [u16; 2], shift: AxisShift) -> (bool, bool) {
    let ([first, last], start, count, insert) = match shift {
        AxisShift::Rows {
            start,
            count,
            insert,
        } => (rows, start, count, insert),
        AxisShift::Columns {
            start,
            count,
            insert,
        } => (columns, u16::from(start), u16::from(count), insert),
    };
    let reached = start <= last;
    let end = if insert {
        start
    } else {
        start.saturating_add(count)
    };
    (reached, reached && first < end)
}

/// Move a view or a cache source with the cells of the sheet `tab`. `on_tab`
/// says whether the record itself lies on that sheet, `named` whether a cache
/// finds its source by name, which can be the name of a table.
#[inline(never)]
pub(super) fn shift_record(
    kind: u16,
    payload: &mut [u8],
    tab: &str,
    on_tab: bool,
    named: bool,
    shift: AxisShift,
) -> Result<()> {
    match kind {
        SXVIEW_TYPE if on_tab => shift_view(payload, shift),
        DCON_REF_RECORD_TYPE => shift_source(payload, tab, shift),
        // Tables stay in place when their cells move.
        TABLE_11 | TABLE_12 if on_tab && named => {
            let last_row = binary::read_u16_le_at(payload, 6)?;
            let last_column = binary::read_u16_le_at(payload, 10)?;
            if reach([0, last_row], [0, last_column], shift).0 {
                return Err(blocked("a table that can feed a pivot table on sheet", tab));
            }
            Ok(())
        },
        _ => Ok(()),
    }
}

/// A view can move as a whole. Its records describe a fixed layout inside.
fn shift_view(payload: &mut [u8], shift: AxisShift) -> Result<()> {
    let (view, _) = view_header(payload, true)?;
    // The report filters and an empty row lie above the stored range.
    let (top, right) = match view.page_field_count {
        0 => (view.first_row, view.last_col),
        n => (
            view.first_row.saturating_sub(n.saturating_add(1)),
            view.last_col.max(view.first_col.saturating_add(1)),
        ),
    };
    if reach([top, view.last_row], [view.first_col, right], shift).1 {
        return Err(blocked("the pivot table", &view.name));
    }
    patch_ref8(&mut payload[..8], shift)?;
    let down = binary::read_u16_le_at(payload, 0)?.wrapping_sub(view.first_row);
    let aside = binary::read_u16_le_at(payload, 4)?.wrapping_sub(view.first_col);
    for (at, value) in [
        (8, view.first_header_row.wrapping_add(down)),
        (10, view.first_data_row.wrapping_add(down)),
        (12, view.first_data_col.wrapping_add(aside)),
    ] {
        payload[at..at + 2].copy_from_slice(&value.to_le_bytes());
    }
    Ok(())
}

/// Rows inserted within the data join it. Its columns are the pivot's fields.
fn shift_source(payload: &mut [u8], tab: &str, shift: AxisShift) -> Result<()> {
    match parse_source(DCON_REF_RECORD_TYPE, payload) {
        Ok(ConsolidationSource::CellRange { file, .. })
            if file
                .encoded_path()
                .strip_prefix('\u{2}')
                .is_some_and(|s| equivalent(s, tab)) => {},
        _ => return Ok(()),
    }
    let (left, right) = (payload[4], payload[5]);
    let mut area = [0; 8];
    area[..5].copy_from_slice(&payload[..5]);
    area[6] = right;
    // A source over all columns keeps its width.
    let fields = matches!(shift, AxisShift::Columns { .. })
        && (left, right) != (0, u8::MAX)
        && reach([0; 2], [left.into(), right.into()], shift).1;
    if fields || patch_ref8(&mut area, shift).is_err() {
        return Err(blocked("the source range of a pivot table on sheet", tab));
    }
    payload[..5].copy_from_slice(&area[..5]);
    payload[5] = area[6];
    Ok(())
}
