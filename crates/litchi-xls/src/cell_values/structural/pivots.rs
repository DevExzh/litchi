//! Pivot tables hold the ranges and sheet names of their data outside formulas.
use super::{
    AxisShift, Error, Result, binary, bound_sheets, encode_bound_name, patch_ref8, raw_records,
    replace_range_and_adjust_bounds,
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
    if !matches!(
        kind,
        DCON_REF_RECORD_TYPE | DCON_NAME_RECORD_TYPE | DCON_BIN_RECORD_TYPE
    ) {
        return None;
    }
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

/// A source's sheet as Excel writes it. Some producers omit the unused
/// character at the end.
fn encoded_sheet(name: &str, tail: bool) -> Result<Vec<u8>> {
    let mut text = encode_bound_name(&format!("\u{2}{name}"))?;
    let units = (text.len() - 1) / (1 + usize::from(text[0]));
    if tail {
        text.resize(text.len() + 1 + usize::from(text[0]), 0);
    }
    text.splice(..0, (units as u16).to_le_bytes());
    Ok(text)
}

/// Rename the sheet in the sources of all pivot caches. Only the common form
/// is changed, so that the opposite rename restores every byte.
pub(super) fn rename_sources(workbook: &mut Vec<u8>, before: &str, after: &str) -> Result<()> {
    let first_sheet = bound_sheets(workbook)?
        .iter()
        .map(|b| b.position as usize)
        .min()
        .unwrap_or(0);
    // One splice for all sources. They precede the shared strings.
    let mut span: Option<(usize, usize)> = None;
    let mut bytes = Vec::new();
    let mut strings = false;
    for record in raw_records(&workbook[..first_sheet])? {
        strings |= record.kind == super::super::SST;
        let payload = &workbook[record.start + 4..record.end];
        let Some((at, _)) = sheet_of(record.kind, payload).filter(|(_, s)| equivalent(s, before))
        else {
            continue;
        };
        let (head, text) = payload.split_at(at - 2);
        let tail = text != encoded_sheet(before, false)?;
        if strings || tail && text != encoded_sheet(before, true)? {
            return Err(Error::UnsupportedFeature(format!(
                "a pivot table reads sheet {before:?} through an unusual source record. Rename the sheet in Excel"
            )));
        }
        let text = encoded_sheet(after, tail)?;
        let (start, end) = span.unwrap_or((record.start, record.start));
        bytes.extend_from_slice(&workbook[end..record.start]);
        bytes.extend_from_slice(&record.kind.to_le_bytes());
        bytes.extend_from_slice(&((head.len() + text.len()) as u16).to_le_bytes());
        bytes.extend_from_slice(head);
        bytes.extend_from_slice(&text);
        span = Some((start, record.end));
    }
    if let Some((start, end)) = span {
        replace_range_and_adjust_bounds(workbook, start, end, &bytes)?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn record(kind: u16, data: &[u8]) -> Vec<u8> {
        let mut bytes = kind.to_le_bytes().to_vec();
        bytes.extend_from_slice(&(data.len() as u16).to_le_bytes());
        bytes.extend_from_slice(data);
        bytes
    }

    #[test]
    fn a_rename_reaches_every_source_and_can_be_taken_back() {
        let bof = record(0x0809, &[0, 6, 5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        let eof = record(0x000a, &[]);
        let source = |name: &[u8], tail: &[u8]| {
            let mut data = vec![0, 0, 3, 0, 1, 2, name.len() as u8 + 1, 0, 0, 2];
            data.extend_from_slice(name);
            data.extend_from_slice(tail);
            record(DCON_REF_RECORD_TYPE, &data)
        };
        let mut globals = [
            bof.clone(),
            record(0x0085, b"\0\0\0\0\0\0\x04\0Data"),
            source(b"Data", b"\0"),
            source(b"Other", b""),
            source(b"Data", b""),
            eof.clone(),
        ]
        .concat();
        let position = globals.len() as u32;
        let at = bof.len() + 4;
        globals[at..at + 4].copy_from_slice(&position.to_le_bytes());
        let original = [globals, bof, eof].concat();
        let mut workbook = original.clone();
        rename_sources(&mut workbook, "Data", "合同 2").unwrap();
        let names = |bytes: &[u8]| {
            raw_records(bytes)
                .unwrap()
                .iter()
                .filter_map(|r| sheet_of(r.kind, &bytes[r.start + 4..r.end]))
                .map(|(_, name)| name)
                .collect::<Vec<_>>()
        };
        assert_eq!(names(&workbook), ["合同 2", "Other", "合同 2"]);
        assert_eq!(names(&original), ["Data", "Other", "Data"]);
        rename_sources(&mut workbook, "合同 2", "Data").unwrap();
        assert!(workbook == original);
        // The stored spelling "Data" could not be restored from "DATA".
        let error = rename_sources(&mut workbook, "DATA", "Other name").unwrap_err();
        assert!(error.to_string().contains("pivot"), "{error}");
        assert!(workbook == original);
    }
}
