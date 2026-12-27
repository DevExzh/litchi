//! Pivot tables hold the ranges and sheet names of their data outside formulas.
use super::{
    AxisShift, Error, ExternSheets, LBL, RawRecord, Result, Target3d, binary, patch_ref8, target_3d,
};
use crate::consolidation::{
    ConsolidationSource, DCON_BIN_RECORD_TYPE, DCON_NAME_RECORD_TYPE, DCON_REF_RECORD_TYPE,
    parse_source,
};
use crate::pivot_table::{SXVIEW_TYPE, view_header};
use crate::sheet_name::equivalent;
use std::collections::BTreeMap;

/// Both records hold the range of a worksheet table.
pub(super) use crate::list_object::{
    FEATURE11_RECORD_TYPE as TABLE_11, FEATURE12_RECORD_TYPE as TABLE_12,
};

/// First row, last row, first column and last column.
type Area = [u16; 4];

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

fn ref8(area: Area) -> [u8; 8] {
    let mut bytes = [0; 8];
    for (to, value) in bytes.as_chunks_mut::<2>().0.iter_mut().zip(area) {
        *to = value.to_le_bytes();
    }
    bytes
}

/// Check the sources of the pivot caches before anything moves. Returns
/// whether a source can be the name of a worksheet table.
pub(super) fn check_sources(
    workbook: &[u8],
    globals: &[RawRecord],
    sheets: &ExternSheets,
    tab: usize,
    tab_name: &str,
    shift: AxisShift,
) -> Result<bool> {
    // The value says whether a definition was found.
    let mut names = BTreeMap::new();
    for record in globals.iter().filter(|r| {
        matches!(
            r.kind,
            DCON_REF_RECORD_TYPE | DCON_NAME_RECORD_TYPE | DCON_BIN_RECORD_TYPE
        )
    }) {
        let source = parse_source(record.kind, &workbook[record.start + 4..record.end])
            .map_err(|_| blocked("an unreadable pivot source, possibly on sheet", tab_name))?;
        let (name, file) = match source {
            ConsolidationSource::CellRange { .. } => continue,
            ConsolidationSource::DefinedName { name, file } => (name.to_lowercase(), file),
            ConsolidationSource::BuiltInName { name, file } => {
                (char::from(name.code()).to_string(), file)
            },
        };
        if file.is_none_or(|f| f.is_self_reference()) {
            names.insert(name, false);
        }
    }
    if names.is_empty() {
        return Ok(false);
    }
    for record in globals.iter().filter(|r| r.kind == LBL) {
        // A malformed definition is reported when its references are moved.
        let payload = &workbook[record.start + 4..record.end];
        let Some((name, tokens)) = definition(payload) else {
            continue;
        };
        let Some(found) = names.get_mut(&name.to_lowercase()) else {
            continue;
        };
        *found = true;
        if !keeps_area(tokens, sheets, tab, shift)? {
            return Err(blocked("the pivot source", &name));
        }
    }
    Ok(names.values().any(|found| !found))
}

/// The name and the formula of an `Lbl` record.
fn definition(payload: &[u8]) -> Option<(String, &[u8])> {
    let count = usize::from(*payload.get(3)?);
    let length = usize::from(binary::read_u16_le_at(payload, 4).ok()?);
    let wide = payload.get(14)? & 1 != 0;
    let (text, rest) = payload
        .get(15..)?
        .split_at_checked(count * (1 + usize::from(wide)))?;
    let units: Vec<u16> = if wide {
        let units = text.as_chunks::<2>().0.iter();
        units.map(|unit| u16::from_le_bytes(*unit)).collect()
    } else {
        text.iter().map(|byte| u16::from(*byte)).collect()
    };
    Some((String::from_utf16_lossy(&units), rest.get(..length)?))
}

/// Whether the name still selects the fields of its pivot after the shift.
/// Its references move like those of every formula, so the result must agree.
fn keeps_area(tokens: &[u8], sheets: &ExternSheets, tab: usize, shift: AxisShift) -> Result<bool> {
    let shifted = |index| target_3d(sheets, index, tab).map(|t| matches!(t, Target3d::Shifted));
    if let [0x3b | 0x5b | 0x7b, sheet @ .., _, _, _, _, _, _, _, _] = tokens
        && let [low, high] = *sheet
    {
        if !shifted(u16::from_le_bytes([low, high]))? {
            return Ok(true);
        }
        let mut area = [0; 4];
        for (value, bytes) in area.iter_mut().zip(tokens[3..].as_chunks::<2>().0) {
            *value = u16::from_le_bytes(*bytes);
        }
        let columns = matches!(shift, AxisShift::Columns { .. });
        let (_, after) = moved(area, shift, columns);
        let Some(after) = after else {
            return Ok(false);
        };
        let mut patched = ref8(area);
        let same = patch_ref8(&mut patched, shift).is_ok() && patched == ref8(after);
        // At the last row or column the opposite edit would not restore it.
        let edge = if columns {
            after[3] == 255
        } else {
            after[1] == u16::MAX
        };
        return Ok(same && (after == area || !edge));
    }
    // A formula can reach the sheet through a reference, another name or
    // `INDIRECT` (function 148).
    if tokens
        .iter()
        .any(|b| matches!(b, 0x23 | 0x43 | 0x63 | 0x39 | 0x59 | 0x79))
        || tokens.windows(2).any(|w| w == [148, 0])
    {
        return Ok(false);
    }
    let Some(references) = crate::formula::formula_reference_spans(tokens) else {
        return Ok(false);
    };
    for reference in references.three_d {
        if shifted(reference.extern_sheet)? {
            return Ok(false);
        }
    }
    Ok(true)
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
    let after = ref8(after);
    payload[..4].copy_from_slice(&after[..4]);
    payload[4] = after[4];
    payload[5] = after[6];
    Ok(())
}
