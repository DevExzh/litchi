//! Pivot tables hold the ranges and sheet names of their data outside formulas.
use super::{
    AxisShift, Error, RawRecord, Result, binary, bound_sheets, encode_bound_name, patch_ref8,
    raw_records, replace_range_and_adjust_bounds,
};
use crate::consolidation::{
    ConsolidationSource, DCON_BIN_RECORD_TYPE, DCON_NAME_RECORD_TYPE, DCON_REF_RECORD_TYPE,
    parse_source,
};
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

/// Whether the shift inserts or deletes inside `first..=last` of its axis.
fn cuts(rows: (u16, u16), columns: (u16, u16), shift: AxisShift) -> bool {
    let ((first, last), start, count, insert) = match shift {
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
    start <= last
        && if insert {
            first < start
        } else {
            first < start.saturating_add(count)
        }
}

/// Move a view or a cache source with the cells of the sheet `tab`. `on_tab`
/// says whether the record itself lies on that sheet, `named` whether a cache
/// finds its source by name, which can be the name of a table.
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
            let affected = match shift {
                AxisShift::Rows { start, .. } => start <= last_row,
                AxisShift::Columns { start, .. } => u16::from(start) <= last_column,
            };
            if affected {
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
    if cuts((top, view.last_row), (view.first_col, right), shift) {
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
    if !sheet_of(DCON_REF_RECORD_TYPE, payload).is_some_and(|(_, s)| equivalent(&s, tab)) {
        return Ok(());
    }
    let (left, right) = (payload[4], payload[5]);
    let mut area = [0; 8];
    area[..5].copy_from_slice(&payload[..5]);
    area[6] = right;
    // A source over all columns keeps its width.
    let fields = matches!(shift, AxisShift::Columns { .. })
        && (left, right) != (0, u8::MAX)
        && cuts((0, 0), (left.into(), right.into()), shift);
    if fields || patch_ref8(&mut area, shift).is_err() {
        return Err(blocked("the source range of a pivot table on sheet", tab));
    }
    payload[..5].copy_from_slice(&area[..5]);
    payload[5] = area[6];
    Ok(())
}

/// The offset of a source's encoded sheet, and the name of that sheet.
fn sheet_of(kind: u16, payload: &[u8]) -> Option<(usize, String)> {
    let (at, file) = match parse_source(kind, payload).ok()? {
        ConsolidationSource::CellRange { file, .. } => (8, file),
        ConsolidationSource::DefinedName { file, .. } => {
            let count = usize::from(binary::read_u16_le_at(payload, 0).ok()?);
            (5 + count * (1 + usize::from(payload[2])), file?)
        },
        ConsolidationSource::BuiltInName { file, .. } => (6, file?),
    };
    let name = file.encoded_path().strip_prefix('\u{2}')?;
    Some((at, name.to_owned()))
}

/// Rename the sheet in the sources of all pivot caches. Returns the replaced
/// bytes, one character each, so that a stored inverse can restore them.
/// `restore` holds such text for the sources of a rename that is taken back.
pub(super) fn rename_sources(
    workbook: &mut Vec<u8>,
    before: &str,
    after: &str,
    restore: &str,
) -> Result<String> {
    let first_sheet = bound_sheets(workbook)?
        .iter()
        .map(|b| b.position as usize)
        .min()
        .unwrap_or(0);
    let records: Vec<RawRecord> = raw_records(&workbook[..first_sheet])?;
    let mut replaced = String::new();
    let mut forms = restore.split_terminator(' ');
    // Later records first, so that the offsets of the others stay valid.
    for record in records.iter().rev() {
        if !matches!(
            record.kind,
            DCON_REF_RECORD_TYPE | DCON_NAME_RECORD_TYPE | DCON_BIN_RECORD_TYPE
        ) {
            continue;
        }
        let payload = &workbook[record.start + 4..record.end];
        let Some((at, _)) = sheet_of(record.kind, payload).filter(|(_, s)| equivalent(s, before))
        else {
            continue;
        };
        replaced.extend(
            payload[at..]
                .iter()
                .map(|b| char::from_u32(0x100 + u32::from(*b)).unwrap_or(' ')),
        );
        replaced.push(' ');
        let text = match forms.next() {
            Some(form) => form.chars().map(|c| c as u8).collect(),
            None => encode_bound_name(&format!("\u{2}{after}"))?,
        };
        let mut data = payload[..at - 2].to_vec();
        let units = 1 + after.encode_utf16().count() as u16;
        data.extend_from_slice(&units.to_le_bytes());
        data.extend_from_slice(&text);
        if !sheet_of(record.kind, &data).is_some_and(|(_, s)| equivalent(&s, after)) {
            return Err(Error::PatchConflict {
                operation: "rename sheet",
                reason: "stale pivot source",
            });
        }
        let mut replacement = record.kind.to_le_bytes().to_vec();
        replacement.extend_from_slice(&(data.len() as u16).to_le_bytes());
        replacement.extend_from_slice(&data);
        replace_range_and_adjust_bounds(workbook, record.start, record.end, &replacement)?;
    }
    Ok(replaced)
}
