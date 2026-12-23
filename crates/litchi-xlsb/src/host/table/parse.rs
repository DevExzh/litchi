#![allow(
    clippy::map_err_ignore,
    reason = "legacy module confines normalization into the module's stable typed public error to this codec boundary"
)]

//! Record-walking parser for the XLSB Table (ListObject) stream
//! (MS-XLSB 2.1.7.51).
//!
//! The parser is strict about record payloads it fully understands and
//! tolerant about everything else: unknown record types are ignored, and
//! known begin/end record pairs that carry no modelled data (XML column
//! properties, FRT wrappers, ...) are skipped as balanced collections.

use crate::package::error::{Error, Result};
use crate::package::walker::{RecordWalker, malformed};
use crate::raw::{Cursor, kind as rt};

trait CursorExt {
    fn read_dxf_id(&mut self) -> Result<Option<u32>>;
}

impl CursorExt for Cursor<'_> {
    /// Read a `DXFId`, mapping `0xFFFFFFFF` to `None` (MS-XLSB 2.5.38).
    fn read_dxf_id(&mut self) -> Result<Option<u32>> {
        Ok(match self.read_u32()? {
            NO_DXF => None,
            id => Some(id),
        })
    }
}
use crate::package::table::model::*;

// `BrtBeginList` flags word (MS-XLSB 2.4.100).
const LIST_SHOWN_TOTAL_ROW: u32 = 1 << 0;
const LIST_SINGLE_CELL: u32 = 1 << 1;
const LIST_INSERT_ROW_VISIBLE: u32 = 1 << 2;
const LIST_INSERT_ROW_INSERTED_CELLS: u32 = 1 << 3;
const LIST_PUBLISHED: u32 = 1 << 4;

/// `DXFId` value meaning no differential formatting (MS-XLSB 2.5.38).
const NO_DXF: u32 = u32::MAX;

/// `dwConnID` value meaning no external connection (MS-XLSB 2.4.100).
const NO_CONNECTION: u32 = 0;

// `BrtListCCFmla` / `BrtListTrFmla` flags byte (MS-XLSB 2.4.706, 2.4.708).
const FORMULA_ARRAY: u8 = 1 << 1;

// `BrtTableStyleClient` flags word (MS-XLSB 2.4.847).
const STYLE_FIRST_COLUMN: u16 = 1 << 0;
const STYLE_LAST_COLUMN: u16 = 1 << 1;
const STYLE_ROW_STRIPES: u16 = 1 << 2;
const STYLE_COLUMN_STRIPES: u16 = 1 << 3;

/// Byte length of an `FRTBlank` header (MS-XLSB 2.5.55).
const FRT_BLANK_LEN: usize = 4;

/// Parse a Table part (`tables/table*.bin`) into a typed [`Table`].
///
/// The stream must start with `BrtBeginList`. Records after `BrtEndList` are
/// ignored. Unknown record types anywhere in the stream are skipped without
/// failing.
///
/// This standalone parser cannot report repairs, so it refuses every defect
/// an opened workbook repairs and records (see [`crate::leniency`]).
pub fn parse_table_part(data: &[u8], limits: crate::raw::Limits) -> Result<Table> {
    parse_table(data, RecordWalker::new(data, limits))
}

/// Parse a Table part, recording Excel-compatible repairs into `report`.
pub(crate) fn parse_table_part_recording(
    data: &[u8],
    report: &mut crate::leniency::ToleranceReport,
    limits: crate::raw::Limits,
) -> Result<Table> {
    parse_table(data, RecordWalker::recording(data, report, limits))
}

fn parse_table(data: &[u8], mut walker: RecordWalker<'_, '_>) -> Result<Table> {
    let walker = &mut walker;
    let first = walker.required_begin(rt::BEGIN_LIST, "BrtBeginList")?;
    let mut table = parse_list_payload(walker, first.payload())?;
    while let Some(record) = walker.next()? {
        match record.kind() {
            rt::END_LIST => return Ok(table),
            rt::BEGIN_A_FILTER => {
                if table.auto_filter.is_some() {
                    return Err(malformed("Table stream", "duplicate AutoFilter"));
                }
                table.auto_filter = Some(super::filters::read_filter(
                    data,
                    walker,
                    record,
                    table.range,
                )?);
            },
            rt::BEGIN_SORT_STATE => {
                if table.sort_state.is_some() {
                    return Err(malformed("Table stream", "duplicate sort state"));
                }
                table.sort_state = Some(super::filters::read_sort(
                    data,
                    walker,
                    record,
                    table.range,
                )?);
            },
            rt::BEGIN_LIST_COLS => parse_columns(walker, record.payload(), &mut table)?,
            rt::TABLE_STYLE_CLIENT => {
                table.style_info = Some(parse_style_client(walker, record.payload())?);
            },
            // FRTTABLE in [MS-XLSB] 2.1.7.51 wraps BrtList14 by itself.
            // Keep accepting the bare form emitted by earlier writers.
            rt::FRT_BEGIN => {
                let mut inner = crate::raw::Records::new(&data[walker.offset()..], walker.limits());
                if let Some(Ok(list)) = inner.next()
                    && list.kind() == rt::LIST14
                    && matches!(inner.next(), Some(Ok(end)) if end.kind() == rt::FRT_END)
                {
                    let list = walker.required("BrtList14")?;
                    // Unrecognized future payloads remain opaque.
                    if let Ok(text) = parse_list14(walker, list.payload()) {
                        (table.alternate_text, table.alternate_text_summary) = text;
                    }
                }
                walker.skip_unhandled(rt::FRT_BEGIN, "Table stream")?;
            },
            rt::LIST14 => {
                (table.alternate_text, table.alternate_text_summary) =
                    parse_list14(walker, record.payload())?;
            },
            other => walker.skip_unhandled(other, "Table stream")?,
        }
    }
    Err(Error::UnexpectedEndOfStream("BrtEndList"))
}

/// Extract the Table part relationship identifiers a worksheet declares in
/// its `BrtBeginListParts` collection (MS-XLSB 2.4.103, 2.4.707).
///
/// Records outside the collection are ignored; the identifiers are returned
/// verbatim and are never dereferenced.
pub fn parse_table_part_rel_ids(data: &[u8], limits: crate::raw::Limits) -> Result<Vec<String>> {
    parse_rel_ids(RecordWalker::new(data, limits))
}

/// [`parse_table_part_rel_ids`], recording Excel-compatible repairs into
/// `report`.
pub(crate) fn parse_table_part_rel_ids_recording(
    data: &[u8],
    report: &mut crate::leniency::ToleranceReport,
    limits: crate::raw::Limits,
) -> Result<Vec<String>> {
    parse_rel_ids(RecordWalker::recording(data, report, limits))
}

fn parse_rel_ids(mut walker: RecordWalker<'_, '_>) -> Result<Vec<String>> {
    let mut rel_ids = Vec::new();
    while let Some(record) = walker.next()? {
        if record.kind() == rt::BEGIN_LIST_PARTS {
            parse_list_parts(&mut walker, record.payload(), &mut rel_ids)?;
        } else {
            walker.skip_unhandled(record.kind(), "Worksheet stream")?;
        }
    }
    Ok(rel_ids)
}

/// `BrtBeginListParts` collection (MS-XLSB 2.4.103).
fn parse_list_parts(
    walker: &mut RecordWalker<'_, '_>,
    data: &[u8],
    rel_ids: &mut Vec<String>,
) -> Result<()> {
    let mut cursor = Cursor::new(data, "BrtBeginListParts", walker.limits());
    let declared = cursor.read_u32()?;
    walker.finish(&cursor)?;
    let mut found = 0u32;
    while let Some(record) = walker.next()? {
        match record.kind() {
            rt::END_LIST_PARTS => {
                if found != declared {
                    return Err(malformed(
                        "BrtBeginListParts",
                        "declared BrtListPart records, found",
                    ));
                }
                return Ok(());
            },
            rt::LIST_PART => {
                found = found
                    .checked_add(1)
                    .ok_or_else(|| malformed("BrtBeginListParts", "BrtListPart count overflow"))?;
                let mut cursor = Cursor::new(record.payload(), "BrtListPart", walker.limits());
                rel_ids.push(cursor.read_wide_string()?);
                walker.finish(&cursor)?;
            },
            other => walker.skip_unhandled(other, "BrtBeginListParts collection")?,
        }
    }
    Err(Error::UnexpectedEndOfStream("BrtEndListParts"))
}

/// `BrtBeginList` payload (MS-XLSB 2.4.100).
fn parse_list_payload(walker: &mut RecordWalker<'_, '_>, data: &[u8]) -> Result<Table> {
    let mut cursor = Cursor::new(data, "BrtBeginList", walker.limits());
    let range = Range {
        first_row: cursor.read_u32()?,
        last_row: cursor.read_u32()?,
        first_column: cursor.read_u32()?,
        last_column: cursor.read_u32()?,
    };
    let table_type = Type::try_from(cursor.read_u32()?)?;
    let id = cursor.read_u32()?;
    let header_row_count = u32::from(cursor.read_bool32()?);
    let totals_row_count = u32::from(cursor.read_bool32()?);
    let flags = cursor.read_u32()?;
    let header_dxf_id = cursor.read_dxf_id()?;
    let data_dxf_id = cursor.read_dxf_id()?;
    let totals_dxf_id = cursor.read_dxf_id()?;
    let border_dxf_id = cursor.read_dxf_id()?;
    let header_border_dxf_id = cursor.read_dxf_id()?;
    let totals_border_dxf_id = cursor.read_dxf_id()?;
    let connection_id = match cursor.read_u32()? {
        NO_CONNECTION => None,
        id => Some(id),
    };
    let name = cursor.read_nullable_wide_string()?;
    let display_name = cursor.read_nullable_wide_string()?;
    let comment = cursor.read_nullable_wide_string()?;
    let header_style = cursor.read_nullable_wide_string()?;
    let data_style = cursor.read_nullable_wide_string()?;
    let totals_style = cursor.read_nullable_wide_string()?;
    walker.finish(&cursor)?;
    Ok(Table {
        id,
        name,
        display_name,
        comment,
        range,
        table_type,
        header_row_count,
        totals_row_count,
        totals_row_shown: flags & LIST_SHOWN_TOTAL_ROW != 0,
        single_cell: flags & LIST_SINGLE_CELL != 0,
        insert_row_visible: flags & LIST_INSERT_ROW_VISIBLE != 0,
        insert_row_inserted_cells: flags & LIST_INSERT_ROW_INSERTED_CELLS != 0,
        published: flags & LIST_PUBLISHED != 0,
        header_dxf_id,
        data_dxf_id,
        totals_dxf_id,
        border_dxf_id,
        header_border_dxf_id,
        totals_border_dxf_id,
        connection_id,
        header_style,
        data_style,
        totals_style,
        ..Table::default()
    })
}

/// `BrtBeginListCols` collection (MS-XLSB 2.4.102).
fn parse_columns(walker: &mut RecordWalker<'_, '_>, data: &[u8], table: &mut Table) -> Result<()> {
    let mut cursor = Cursor::new(data, "BrtBeginListCols", walker.limits());
    let declared = cursor.read_u32()?;
    walker.finish(&cursor)?;
    while let Some(record) = walker.next()? {
        match record.kind() {
            rt::END_LIST_COLS => {
                let found = u32::try_from(table.columns.len())
                    .map_err(|_| malformed("BrtBeginListCols", "column count overflow"))?;
                if found != declared {
                    return Err(malformed("BrtBeginListCols", "declared columns, found"));
                }
                return Ok(());
            },
            rt::BEGIN_LIST_COL => {
                table.columns.push(parse_column(walker, record.payload())?);
            },
            other => walker.skip_unhandled(other, "BrtBeginListCols collection")?,
        }
    }
    Err(Error::UnexpectedEndOfStream("BrtEndListCols"))
}

/// `BrtBeginListCol` collection (MS-XLSB 2.4.101).
fn parse_column(walker: &mut RecordWalker<'_, '_>, data: &[u8]) -> Result<Column> {
    let mut column = parse_column_payload(walker, data)?;
    while let Some(record) = walker.next()? {
        match record.kind() {
            rt::END_LIST_COL => return Ok(column),
            rt::LIST_CC_FMLA => {
                column.calculated_column_formula = Some(parse_formula(walker, record.payload())?);
            },
            rt::LIST_TR_FMLA => {
                column.totals_row_formula = Some(parse_formula(walker, record.payload())?);
            },
            other => walker.skip_unhandled(other, "BrtBeginListCol collection")?,
        }
    }
    Err(Error::UnexpectedEndOfStream("BrtEndListCol"))
}

/// `BrtBeginListCol` payload (MS-XLSB 2.4.101).
fn parse_column_payload(walker: &mut RecordWalker<'_, '_>, data: &[u8]) -> Result<Column> {
    let mut cursor = Cursor::new(data, "BrtBeginListCol", walker.limits());
    let id = cursor.read_u32()?;
    let totals_row_function = TotalsRowFunction::try_from(cursor.read_u32()?)?;
    let header_dxf_id = cursor.read_dxf_id()?;
    let insert_row_dxf_id = cursor.read_dxf_id()?;
    let totals_dxf_id = cursor.read_dxf_id()?;
    let query_table_field_id = cursor.read_u32()?;
    let name = cursor.read_nullable_wide_string()?;
    let caption = cursor.read_nullable_wide_string()?;
    let totals_row_label = cursor.read_nullable_wide_string()?;
    let header_style = cursor.read_nullable_wide_string()?;
    let insert_row_style = cursor.read_nullable_wide_string()?;
    let totals_style = cursor.read_nullable_wide_string()?;
    walker.finish(&cursor)?;
    Ok(Column {
        id,
        totals_row_function,
        header_dxf_id,
        insert_row_dxf_id,
        totals_dxf_id,
        query_table_field_id,
        name,
        caption,
        totals_row_label,
        header_style,
        insert_row_style,
        totals_style,
        ..Column::default()
    })
}

/// `BrtListCCFmla`/`BrtListTrFmla` payload: a flag byte followed by a
/// `ListParsedFormula` (MS-XLSB 2.4.706, 2.4.708, 2.5.98.11), stored verbatim.
fn parse_formula(walker: &mut RecordWalker<'_, '_>, data: &[u8]) -> Result<Formula> {
    let mut cursor = Cursor::new(data, "BrtList formula", walker.limits());
    let flags = cursor.read_u8()?;
    let tokens = cursor.read_blob()?;
    let extra = cursor.read_blob()?;
    walker.finish(&cursor)?;
    Ok(Formula {
        array: flags & FORMULA_ARRAY != 0,
        tokens: tokens.to_vec(),
        extra: extra.to_vec(),
    })
}

/// `BrtTableStyleClient` payload (MS-XLSB 2.4.847).
fn parse_style_client(walker: &mut RecordWalker<'_, '_>, data: &[u8]) -> Result<StyleInfo> {
    let mut cursor = Cursor::new(data, "BrtTableStyleClient", walker.limits());
    let flags = cursor.read_u16()?;
    let name = cursor.read_nullable_wide_string()?;
    walker.finish(&cursor)?;
    Ok(StyleInfo {
        name,
        show_first_column: flags & STYLE_FIRST_COLUMN != 0,
        show_last_column: flags & STYLE_LAST_COLUMN != 0,
        show_row_stripes: flags & STYLE_ROW_STRIPES != 0,
        show_column_stripes: flags & STYLE_COLUMN_STRIPES != 0,
    })
}

/// `BrtList14` payload (MS-XLSB 2.4.705): table alternate text.
fn parse_list14(
    walker: &mut RecordWalker<'_, '_>,
    data: &[u8],
) -> Result<(Option<String>, Option<String>)> {
    let mut cursor = Cursor::new(data, "BrtList14", walker.limits());
    cursor.guard(FRT_BLANK_LEN)?;
    cursor.skip(FRT_BLANK_LEN)?;
    let text = cursor.read_nullable_wide_string()?;
    let summary = cursor.read_nullable_wide_string()?;
    walker.finish(&cursor)?;
    Ok((text, summary))
}
