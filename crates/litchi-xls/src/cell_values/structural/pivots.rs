//! Pivot tables hold the ranges and sheet names of their data outside formulas.
use super::{AxisShift, Error, RawRecord, Result, binary};
use crate::consolidation::{
    ConsolidationSource, DCON_BIN_RECORD_TYPE, DCON_NAME_RECORD_TYPE, DCON_REF_RECORD_TYPE,
    parse_source,
};
use crate::pivot_table::{SXVIEW_TYPE, view_header};
use crate::sheet_name::equivalent;
use std::collections::BTreeSet;

/// Both records hold the range of a worksheet table.
pub(super) use crate::list_object::{
    FEATURE11_RECORD_TYPE as TABLE_11, FEATURE12_RECORD_TYPE as TABLE_12,
};

/// First row, last row, first column and last column.
type Area = [u16; 4];

#[cold]
#[inline(never)]
fn blocked(what: &str, name: &str) -> Error {
    Error::UnsupportedFeature(format!(
        "inserting or deleting here would break {what} {name:?}. Make this change in Excel"
    ))
}

/// Whether the shift starts at or before the end of the area on its axis, and
/// the area after the shift. There is none if a deletion erases an end, an
/// end leaves the grid, or `whole` is set and the change lies inside. Only an
/// area over the whole axis keeps its ends.
#[inline(never)]
fn moved(area: Area, shift: AxisShift, whole: bool) -> (bool, Option<Area>) {
    let (at, start, count, insert, max) = match shift {
        AxisShift::Rows {
            start,
            count,
            insert,
        } => (0, start, count, insert, u16::MAX),
        AxisShift::Columns {
            start,
            count,
            insert,
        } => (2, start.into(), count.into(), insert, 255),
    };
    let (first, last) = (area[at], area[at + 1]);
    if start > last || (first, last) == (0, max) {
        return (start <= last, Some(area));
    }
    let end = start.saturating_add(if insert { 0 } else { count });
    let point = |value: u16| {
        if value < start {
            Some(value)
        } else if insert {
            value.checked_add(count).filter(|v| *v <= max)
        } else {
            value.checked_sub(count).filter(|v| *v >= start)
        }
    };
    let result = point(first).zip(point(last)).filter(|&(a, b)| {
        first <= last && last <= max && (a, b) != (0, max) && !(whole && first < end)
    });
    let area = result.map(|(a, b)| {
        let mut area = area;
        (area[at], area[at + 1]) = (a, b);
        area
    });
    (true, area)
}

/// The names that the pivot caches use as sources, in lower case. A built-in
/// name is its code. Fails if a source cannot be read.
#[inline(never)]
pub(super) fn source_names(
    workbook: &[u8],
    globals: &[RawRecord],
    tab: &str,
) -> Result<BTreeSet<String>> {
    let mut names = BTreeSet::new();
    for record in globals {
        if !matches!(
            record.kind,
            DCON_REF_RECORD_TYPE | DCON_NAME_RECORD_TYPE | DCON_BIN_RECORD_TYPE
        ) {
            continue;
        }
        let Ok(source) = parse_source(record.kind, &workbook[record.start + 4..record.end]) else {
            return Err(blocked(
                "an unreadable pivot source, possibly on sheet",
                tab,
            ));
        };
        let (name, file) = match source {
            ConsolidationSource::CellRange { .. } => continue,
            ConsolidationSource::DefinedName { name, file } => (name.to_lowercase(), file),
            ConsolidationSource::BuiltInName { name, file } => {
                (char::from(name.code()).into(), file)
            },
        };
        if file.is_none_or(|f| f.is_self_reference()) {
            names.insert(name);
        }
    }
    Ok(names)
}

/// The defined name of the `Lbl` start `lbl`, if it can be a pivot source.
#[inline(never)]
pub(super) fn source_name(names: &BTreeSet<String>, lbl: &[u8]) -> Option<String> {
    if names.is_empty() {
        return None;
    }
    let name = crate::sheet_features::edit::defined_name(lbl).unwrap_or_default();
    // A name that cannot be read may be the source.
    (name.is_empty() || names.contains(&name.to_lowercase())).then_some(name)
}

/// Move the definition `tokens` of the pivot source `name`, which can reach the
/// changed sheet, like a direct source. The rule for other names keeps an end
/// at the last row or column in place, which would add a row or a field here,
/// and cannot delete the first line of whole rows or columns.
#[inline(never)]
pub(super) fn move_name(name: &str, tokens: &mut [u8], shift: AxisShift) -> Result<()> {
    let refusal = || blocked("the pivot source", name);
    if tokens.len() != 11 || !matches!(tokens[0], 0x3b | 0x5b | 0x7b) {
        return Err(refusal());
    }
    let fields = tokens[3..].as_chunks_mut::<2>().0;
    let area = [0, 1, 2, 3].map(|field| u16::from_le_bytes(fields[field]));
    let columns = matches!(shift, AxisShift::Columns { .. });
    let area = moved(area, shift, columns).1.ok_or_else(refusal)?;
    for (field, value) in fields.iter_mut().zip(area) {
        *field = value.to_le_bytes();
    }
    Ok(())
}

/// Move a view or a cache source with the cells of the sheet `tab`. `on_tab`
/// says whether the record itself lies on that sheet, `named` whether a cache
/// can find its source by the name of a table.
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
        SXVIEW_TYPE if on_tab => shift_view(payload, tab, shift),
        DCON_REF_RECORD_TYPE => shift_source(payload, tab, shift),
        // Tables stay in place when their cells move.
        TABLE_11 | TABLE_12 if on_tab && named => {
            let last_row = binary::read_u16_le_at(payload, 6)?;
            let last_column = binary::read_u16_le_at(payload, 10)?;
            if moved([0, last_row, 0, last_column], shift, true).0 {
                return Err(blocked("a table that can feed a pivot table on sheet", tab));
            }
            Ok(())
        },
        _ => Ok(()),
    }
}

/// A view can move as a whole. Its records describe a fixed layout inside.
fn shift_view(payload: &mut [u8], tab: &str, shift: AxisShift) -> Result<()> {
    let (view, _) = view_header(payload, true)
        .map_err(|_| blocked("an unreadable pivot table on sheet", tab))?;
    let area = [view.first_row, view.last_row, view.first_col, view.last_col];
    let mut outer = area;
    // The report filters and an empty row lie above the stored range.
    if view.page_field_count != 0 {
        outer[0] = area[0].saturating_sub(view.page_field_count.saturating_add(1));
        outer[3] = area[3].max(area[2].saturating_add(1));
    }
    let refusal = || blocked("the pivot table", &view.name);
    let (reached, after) = moved(outer, shift, true);
    // A report over the whole axis has no room to move.
    let after = after
        .filter(|after| !reached || *after != outer)
        .ok_or_else(refusal)?;
    if !reached {
        return Ok(());
    }
    let (at, max) = match shift {
        AxisShift::Rows { .. } => (0, u16::MAX),
        AxisShift::Columns { .. } => (2, 255),
    };
    // Both ends and the header cells move by the same distance.
    let delta = i32::from(after[at + 1]) - i32::from(outer[at + 1]);
    let heads: &[usize] = if at == 0 { &[0, 2, 8, 10] } else { &[4, 6, 12] };
    for &field in heads {
        let value = i32::from(binary::read_u16_le_at(payload, field)?) + delta;
        let value = u16::try_from(value)
            .ok()
            .filter(|v| *v <= max)
            .ok_or_else(refusal)?;
        payload[field..field + 2].copy_from_slice(&value.to_le_bytes());
    }
    Ok(())
}

/// Rows inserted within the data join it. Its columns are the pivot's fields.
fn shift_source(payload: &mut [u8], tab: &str, shift: AxisShift) -> Result<()> {
    let Ok(ConsolidationSource::CellRange { range, file }) =
        parse_source(DCON_REF_RECORD_TYPE, payload)
    else {
        return Ok(());
    };
    let sheet = file.encoded_path().strip_prefix('\u{2}');
    if !sheet.is_some_and(|s| equivalent(s, tab)) {
        return Ok(());
    }
    let area = [
        range.first_row(),
        range.last_row(),
        range.first_column().into(),
        range.last_column().into(),
    ];
    let columns = matches!(shift, AxisShift::Columns { .. });
    let after = moved(area, shift, columns)
        .1
        .ok_or_else(|| blocked("the source range of a pivot table on sheet", tab))?;
    payload[..2].copy_from_slice(&after[0].to_le_bytes());
    payload[2..4].copy_from_slice(&after[1].to_le_bytes());
    payload[4] = after[2] as u8;
    payload[5] = after[3] as u8;
    Ok(())
}
