//! The workbook-globals and worksheet substreams of a pre-BIFF8 stream.

use super::cells::{self, CellList};
use super::styles::StyleTables;
use super::{
    BOF_BIFF2, BOF_BIFF3, BOF_BIFF4, BOF_BIFF5, Class, DT_GLOBALS, DT_WORKSHEET, EOF, FILEPASS,
    Reading, encrypted, next_record, read_f64, read_u16, records, reserve_one,
};
use crate::error::{Error, Result};
use crate::records::BiffVersion;
use crate::writer::book::{
    Book, ColumnInfo, Margins, Note, Orientation, Pane, Range, RowInfo, Sheet, Value, Visibility,
};

/// `CONTINUE`.
const CONTINUE: u16 = 0x003C;

/// One `BOUNDSHEET` entry of an Excel 5.0/95 workbook.
struct Boundsheet {
    offset: usize,
    position: usize,
    visibility: Visibility,
    sheet_type: u8,
    name: String,
}

/// Workbook-level settings a substream can carry.
#[derive(Default)]
struct Globals {
    date1904: bool,
    structure_protected: bool,
    windows_protected: bool,
    password: Option<u16>,
    active_tab: usize,
    first_tab: usize,
}

impl Globals {
    /// Read one workbook-level record; `false` when `kind` is not one.
    fn record(&mut self, reading: &mut Reading, kind: u16, data: &[u8], offset: usize) -> bool {
        match kind {
            0x0042 => reading.set_codepage(data, offset),
            0x0022 => self.date1904 = read_u16(data, 0) == Some(1),
            0x0019 => self.windows_protected = read_u16(data, 0).is_some_and(|flag| flag != 0),
            0x003D => {
                // WINDOW1: the tab fields follow the window geometry; Excel
                // 4.0 has none.
                if let (Some(active), Some(first)) = (read_u16(data, 10), read_u16(data, 12)) {
                    self.active_tab = usize::from(active);
                    self.first_tab = usize::from(first);
                }
            },
            _ => return false,
        }
        true
    }
}

/// Whether a record carries no content the workbook model has: stream
/// structure, indexes, or derived and interface state.
fn is_structural(kind: u16) -> bool {
    matches!(
        kind,
        CONTINUE
            | 0x0200 // DIMENSIONS
            | 0x020B // INDEX
            | 0x00D7 // DBCELL
            | 0x0080 // GUTS
            | 0x0056 // BUILTINFMTCOUNT
            | 0x00E1 // INTERFACEHDR
            | 0x00E2 // INTERFACEEND
            | 0x00C1 // MMS
            | 0x00BF // TOOLBARHDR
            | 0x00C0 // TOOLBAREND
            | 0x013D // TABID
            | 0x0161 // DSF
    )
}

/// Whether a record carries drawing objects: `OBJ`, `TXO`, `IMDATA`, the
/// object coordinate list and the Office Drawing containers.
fn is_drawing(kind: u16) -> bool {
    matches!(
        kind,
        0x005D | 0x01B6 | 0x007F | 0x00A9 | 0x00EB | 0x00EC | 0x00ED
    )
}

/// Read an Excel 5.0/95 `Book` stream into a workbook description.
pub(super) fn read_workbook(reading: &mut Reading, stream: &[u8]) -> Result<Book> {
    let mut records = records(stream)?;
    let bof = next_record(&mut records, "Book stream BOF")?;
    let dt = read_u16(bof.payload(), 2).unwrap_or(0);
    if bof.kind().get() != BOF_BIFF5 {
        return Err(Error::UnexpectedRecordType {
            expected: BOF_BIFF5,
            found: bof.kind().get(),
        });
    }
    if dt == DT_WORKSHEET {
        return read_single_worksheet(reading, stream);
    }
    if dt != DT_GLOBALS {
        return Err(Error::UnsupportedBiffVersion(
            read_u16(bof.payload(), 0).unwrap_or(0),
        ));
    }
    let mut tables = StyleTables::default();
    let mut globals = Globals::default();
    let mut catalog: Vec<Boundsheet> = Vec::new();
    loop {
        let record = next_record(&mut records, "Book stream globals EOF")?;
        let (kind, data, offset) = (record.kind().get(), record.payload(), record.offset());
        match kind {
            EOF => break,
            FILEPASS => return Err(encrypted(reading.version)),
            0x0085 => match boundsheet(reading, data, offset)? {
                Some(entry) => {
                    reserve_one(
                        &mut reading.budget,
                        &mut catalog,
                        "reading the sheet catalog",
                    )?;
                    catalog.push(entry);
                },
                None => reading.malformed(kind, offset),
            },
            0x0012 => globals.structure_protected = read_u16(data, 0).is_some_and(|flag| flag != 0),
            0x0013 => globals.password = read_u16(data, 0).filter(|hash| *hash != 0),
            0x0018 => reading.note(Class::DefinedNames, offset),
            _ if globals.record(reading, kind, data, offset) => {},
            _ if tables.record(reading, kind, data, offset)? => {},
            _ if is_structural(kind) => {},
            _ => reading.note_record(kind, offset),
        }
    }
    reading.end_substream();
    let mut book = Book::default();
    let mut names = SheetNames::default();
    let mut lowered_index = Vec::new();
    lowered_index
        .try_reserve_exact(catalog.len())
        .map_err(|_error| Error::Allocation("reading the sheet catalog"))?;
    for entry in catalog {
        let sheet = match entry.sheet_type {
            0 => worksheet_at(reading, stream, &entry)?,
            other => {
                reading.record(Class::SheetContent, entry.offset, u32::from(other));
                None
            },
        };
        lowered_index.push(sheet.as_ref().map(|_| book.sheets.len()));
        if let Some(mut sheet) = sheet {
            sheet.name = names.admit(reading, &sheet.name, entry.offset)?;
            reserve_one(&mut reading.budget, &mut book.sheets, "reading worksheets")?;
            book.sheets.push(sheet);
        }
    }
    let tab = |index: usize| lowered_index.get(index).copied().flatten().unwrap_or(0);
    book.active_sheet = tab(globals.active_tab);
    book.first_visible_sheet = tab(globals.first_tab);
    finish_book(reading, book, tables, &globals)
}

/// The sheet names given so far, by their caseless identity.
#[derive(Default)]
struct SheetNames {
    keys: std::collections::HashSet<String>,
}

impl SheetNames {
    /// A unique name a later Excel version accepts for `name`: forbidden
    /// characters become `_`, edge apostrophes are dropped, an empty name
    /// becomes `Sheet` and a repeated one gains a ` (n)` suffix, all within
    /// 31 UTF-16 code units. A changed name is recorded as
    /// [`Class::SheetName`].
    fn admit(&mut self, reading: &mut Reading, name: &str, offset: usize) -> Result<String> {
        let units = crate::records::SHEET_NAME_UNITS;
        let mut base: String = name
            .chars()
            .map(|character| {
                if crate::records::is_forbidden_sheet_name_character(character) {
                    '_'
                } else {
                    character
                }
            })
            .collect();
        base = base.trim_matches('\'').to_owned();
        if base.is_empty() {
            base = "Sheet".to_owned();
        }
        let mut candidate = truncate(&base, units);
        let mut ordinal = 1_usize;
        while self.keys.contains(&crate::sheet_name::key(&candidate)) {
            ordinal += 1;
            let suffix = format!(" ({ordinal})");
            let room = units.saturating_sub(suffix.encode_utf16().count());
            candidate = format!("{}{suffix}", truncate(&base, room));
        }
        if candidate != name {
            reading.record(Class::SheetName, offset, 1);
        }
        reading.budget.charge(candidate.len().saturating_mul(2))?;
        self.keys.insert(crate::sheet_name::key(&candidate));
        Ok(candidate)
    }
}

/// The longest prefix of `text` within `units` UTF-16 code units.
fn truncate(text: &str, units: usize) -> String {
    let mut used = 0;
    text.chars()
        .take_while(|character| {
            used += character.len_utf16();
            used <= units
        })
        .collect()
}

/// The worksheet a `BOUNDSHEET` entry points at, or `None` (recorded) when
/// it points elsewhere or at a sheet this reader does not read.
fn worksheet_at(reading: &mut Reading, stream: &[u8], entry: &Boundsheet) -> Result<Option<Sheet>> {
    let bof = stream
        .get(entry.position..)
        .filter(|rest| rest.len() >= 8)
        .map(|rest| {
            (
                u16::from_le_bytes([rest[0], rest[1]]),
                u16::from_le_bytes([rest[6], rest[7]]),
            )
        });
    match bof {
        Some((BOF_BIFF5, DT_WORKSHEET)) => {},
        Some((BOF_BIFF5, dt)) => {
            reading.record(Class::SheetContent, entry.offset, u32::from(dt));
            return Ok(None);
        },
        _ => {
            reading.record(Class::SheetPosition, entry.offset, 0);
            return Ok(None);
        },
    }
    let mut sheet = Sheet::new(entry.name.clone());
    sheet.visibility = entry.visibility;
    let mut globals = Globals::default();
    let read = read_worksheet(
        reading,
        &stream[entry.position..],
        entry.position,
        &mut sheet,
        None,
        &mut globals,
    )?;
    if read.dialog {
        reading.record(Class::SheetContent, entry.offset, 0);
        return Ok(None);
    }
    Ok(Some(sheet))
}

/// A `BOUNDSHEET` (0x0085): stream position, visibility, sheet type and
/// name.
fn boundsheet(reading: &mut Reading, data: &[u8], offset: usize) -> Result<Option<Boundsheet>> {
    let Some(position) = data
        .get(..4)
        .map(|bytes| u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
    else {
        return Ok(None);
    };
    let (Some(&state), Some(&sheet_type)) = (data.get(4), data.get(5)) else {
        return Ok(None);
    };
    let Some(name) = reading.short_text(data, 6, offset)? else {
        return Ok(None);
    };
    Ok(Some(Boundsheet {
        offset,
        position: usize::try_from(position).unwrap_or(usize::MAX),
        visibility: match state & 0x03 {
            1 => Visibility::Hidden,
            2 => Visibility::VeryHidden,
            _ => Visibility::Visible,
        },
        sheet_type,
        name,
    }))
}

/// Read a stream that holds one worksheet with its formatting inline: an
/// Excel 4.0 worksheet file, or an Excel 5.0/95 single-sheet `Book`
/// stream.
pub(super) fn read_single_worksheet(reading: &mut Reading, stream: &[u8]) -> Result<Book> {
    let mut tables = StyleTables::default();
    let mut globals = Globals::default();
    let mut sheet = Sheet::new("Sheet1");
    let read = read_worksheet(
        reading,
        stream,
        0,
        &mut sheet,
        Some(&mut tables),
        &mut globals,
    )?;
    if read.end < stream.len() {
        reading.record(
            Class::TrailingData,
            read.end,
            u32::try_from(stream.len() - read.end).unwrap_or(u32::MAX),
        );
    }
    let mut book = Book::default();
    book.sheets.push(sheet);
    finish_book(reading, book, tables, &globals)
}

/// Complete the workbook description with its style tables and settings.
fn finish_book(
    reading: &mut Reading,
    mut book: Book,
    tables: StyleTables,
    globals: &Globals,
) -> Result<Book> {
    book.date1904 = globals.date1904;
    book.protection.structure = globals.structure_protected;
    book.protection.windows = globals.windows_protected;
    book.protection.password_hash = globals.password;
    book.palette = tables.custom_palette();
    let xf_count = tables.xf_count();
    book.styles = tables.finish(reading)?;
    if xf_count > 0 {
        // A cell, row or column format outside the XF table falls back to
        // the default cell format, as Excel renders it.
        let fallback = if xf_count > 15 { 15 } else { 0 };
        let mut check = |xf: &mut u32| {
            if usize::try_from(*xf).is_ok_and(|index| index >= xf_count) {
                reading
                    .report_mut()
                    .record(crate::leniency::CellFormatDefect::XfReference, 0, *xf);
                *xf = fallback;
            }
        };
        for sheet in &mut book.sheets {
            for cell in &mut sheet.cells {
                check(&mut cell.xf);
            }
            for row in sheet.rows.values_mut() {
                if let Some(xf) = &mut row.xf {
                    check(xf);
                }
            }
            for column in &mut sheet.columns {
                if let Some(xf) = &mut column.xf {
                    check(xf);
                }
            }
        }
    } else {
        for sheet in &mut book.sheets {
            for cell in &mut sheet.cells {
                cell.xf = 0;
            }
            for row in sheet.rows.values_mut() {
                row.xf = None;
            }
            for column in &mut sheet.columns {
                column.xf = None;
            }
        }
    }
    Ok(book)
}

/// Where a worksheet substream ended and what it was.
struct WorksheetRead {
    /// The offset just past its `EOF`, relative to the stream it was read
    /// from.
    end: usize,
    /// The sheet is a dialog sheet (`WSBOOL.fDialog`).
    dialog: bool,
}

/// A note being assembled from its `NOTE` records.
struct PendingNote {
    row: u16,
    column: u16,
    remaining: usize,
    bytes: Vec<u8>,
    offset: usize,
}

/// Page and view state collected from a worksheet.
#[derive(Default)]
struct PageState {
    margins: [Option<f64>; 6],
    header_footer_margins: Option<(f64, f64)>,
    frozen: bool,
    pane: Option<(u16, u16, u16, u16, u8)>,
    selections: Vec<(u8, (u32, u32), Vec<Range>)>,
}

/// Read one worksheet substream (starting at its `BOF`) of `stream`, whose
/// first byte is at `base` in the file. `tables` receives inline formatting
/// records (Excel 4.0); `globals` inline workbook settings.
#[allow(
    clippy::too_many_lines,
    reason = "one match over the worksheet records keeps the single pass auditable"
)]
fn read_worksheet(
    reading: &mut Reading,
    stream: &[u8],
    base: usize,
    sheet: &mut Sheet,
    mut tables: Option<&mut StyleTables>,
    globals: &mut Globals,
) -> Result<WorksheetRead> {
    let mut records = records(stream)?;
    let bof = next_record(&mut records, "worksheet BOF")?;
    let expected = if reading.version == BiffVersion::Biff4 {
        BOF_BIFF4
    } else {
        BOF_BIFF5
    };
    if bof.kind().get() != expected {
        return Err(Error::UnexpectedRecordType {
            expected,
            found: bof.kind().get(),
        });
    }
    let mut cells = CellList::new();
    let mut pending_formula: Option<(u16, u16, u16, usize)> = None;
    let mut pending_note: Option<PendingNote> = None;
    let mut page = PageState::default();
    let mut dialog = false;
    let mut standard_width: Option<f64> = None;
    let end = loop {
        let record = next_record(&mut records, "worksheet EOF")?;
        let (kind, data) = (record.kind().get(), record.payload());
        let offset = base + record.offset();
        if let Some((row, column, xf, formula_offset)) = pending_formula {
            match kind {
                0x0207 => {
                    pending_formula = None;
                    let value = match reading.long_text(data, 0, offset)? {
                        Some(text) => cells::text(text),
                        None => {
                            reading.malformed(kind, offset);
                            cells::text(String::new())
                        },
                    };
                    cells.add(reading, row, column, xf, value, formula_offset)?;
                    continue;
                },
                // ARRAY, SHRFMLA and TABLE stand between a formula and its
                // STRING result.
                0x0221 | 0x04BC | 0x0236 => {},
                _ => {
                    pending_formula = None;
                    reading.record(Class::MissingStringResult, formula_offset, 1);
                    cells.add(
                        reading,
                        row,
                        column,
                        xf,
                        cells::text(String::new()),
                        formula_offset,
                    )?;
                },
            }
        }
        if kind != 0x001C && kind != CONTINUE {
            finish_note(reading, sheet, &mut pending_note)?;
        }
        match kind {
            EOF => break record.offset() + record.encoded().len(),
            FILEPASS => return Err(encrypted(reading.version)),
            BOF_BIFF5 | BOF_BIFF4 | BOF_BIFF3 | BOF_BIFF2 => {
                reading.note(Class::EmbeddedChart, offset);
                skip_substream(&mut records)?;
            },
            0x0201 => match cells::position(data) {
                Some((row, column, xf)) => {
                    cells.add(reading, row, column, xf, Value::Blank, offset)?
                },
                None => reading.malformed(kind, offset),
            },
            0x0203 => match (cells::position(data), read_f64(data, 6)) {
                (Some((row, column, xf)), Some(number)) => {
                    cells.add(reading, row, column, xf, Value::Number(number), offset)?;
                },
                _ => reading.malformed(kind, offset),
            },
            0x027E => match (cells::position(data), data.get(6..10)) {
                (Some((row, column, xf)), Some(raw)) => {
                    let raw = u32::from_le_bytes([raw[0], raw[1], raw[2], raw[3]]);
                    cells.add(
                        reading,
                        row,
                        column,
                        xf,
                        Value::Number(cells::rk(raw)),
                        offset,
                    )?;
                },
                _ => reading.malformed(kind, offset),
            },
            0x0205 => {
                let value = data
                    .get(6..8)
                    .and_then(|bytes| cells::bool_or_error(bytes[0], bytes[1]));
                match (cells::position(data), value) {
                    (Some((row, column, xf)), Some(value)) => {
                        cells.add(reading, row, column, xf, value, offset)?;
                    },
                    _ => reading.malformed(kind, offset),
                }
            },
            0x0204 | 0x00D6 => {
                let text = reading.long_text(data, 6, offset)?;
                match (cells::position(data), text) {
                    (Some((row, column, xf)), Some(text)) => {
                        if kind == 0x00D6 {
                            reading.note(Class::RichTextRuns, offset);
                        }
                        cells.add(reading, row, column, xf, cells::text(text), offset)?;
                    },
                    _ => reading.malformed(kind, offset),
                }
            },
            0x00BD | 0x00BE => packed_cells(reading, &mut cells, kind, data, offset)?,
            0x0006 | 0x0406 => {
                reading.note(Class::FormulaText, base);
                match (cells::position(data), cells::formula_result(data)) {
                    (Some((row, column, xf)), Some(Some(value))) => {
                        cells.add(reading, row, column, xf, value, offset)?;
                    },
                    (Some((row, column, xf)), Some(None)) => {
                        pending_formula = Some((row, column, xf, offset));
                    },
                    _ => reading.malformed(kind, offset),
                }
            },
            // A STRING without a formula before it, and the array, shared
            // and table formulas whose cells keep their cached results.
            0x0207 => reading.malformed(kind, offset),
            0x0221 | 0x04BC | 0x0236 => reading.note(Class::FormulaText, base),
            0x0208 => match row_info(data) {
                Some((row, info)) => {
                    reading.budget.charge(2 * size_of::<RowInfo>() + 16)?;
                    sheet.rows.insert(u32::from(row), info);
                },
                None => reading.malformed(kind, offset),
            },
            0x007D => match column_info(data) {
                Some(info) => {
                    reserve_one(
                        &mut reading.budget,
                        &mut sheet.columns,
                        "reading column formats",
                    )?;
                    sheet.columns.push(info);
                },
                None => reading.malformed(kind, offset),
            },
            0x0055 => match read_u16(data, 0) {
                Some(width) => sheet.default_column_width = Some(f64::from(width)),
                None => reading.malformed(kind, offset),
            },
            0x0099 => match read_u16(data, 0) {
                Some(width) => standard_width = Some(f64::from(width) / 256.0),
                None => reading.malformed(kind, offset),
            },
            0x0225 => match read_u16(data, 2) {
                Some(height) => sheet.default_row_height = Some(height & 0x7FFF),
                None => reading.malformed(kind, offset),
            },
            0x00E5 => merges(reading, sheet, data, offset)?,
            0x001C => note(reading, sheet, &mut pending_note, data, offset)?,
            0x023E => match read_u16(data, 0) {
                Some(flags) => {
                    let view = &mut sheet.view;
                    view.formulas = flags & 0x0001 != 0;
                    view.gridlines = flags & 0x0002 != 0;
                    view.headers = flags & 0x0004 != 0;
                    page.frozen = flags & 0x0008 != 0;
                    view.zeros = flags & 0x0010 != 0;
                    view.right_to_left = flags & 0x0040 != 0;
                    view.selected = flags & 0x0200 != 0;
                    view.page_layout_break = flags & 0x0400 != 0;
                    view.top_row = u32::from(read_u16(data, 2).unwrap_or(0));
                    view.left_column = u32::from(read_u16(data, 4).unwrap_or(0));
                },
                None => reading.malformed(kind, offset),
            },
            0x0041 => match (
                read_u16(data, 0),
                read_u16(data, 2),
                read_u16(data, 4),
                read_u16(data, 6),
                data.get(8),
            ) {
                (Some(x), Some(y), Some(top), Some(left), Some(&active)) => {
                    page.pane = Some((x, y, top, left, active));
                },
                _ => reading.malformed(kind, offset),
            },
            0x001D => selection(reading, &mut page, data, offset)?,
            0x00A0 => match (read_u16(data, 0), read_u16(data, 2)) {
                (Some(numerator), Some(denominator)) if denominator != 0 => {
                    let zoom = u32::from(numerator) * 100 / u32::from(denominator);
                    sheet.view.zoom = u16::try_from(zoom).ok();
                },
                _ => reading.malformed(kind, offset),
            },
            0x0012 => sheet.protection.protected = read_u16(data, 0).is_some_and(|flag| flag != 0),
            0x0013 => sheet.protection.password_hash = read_u16(data, 0).filter(|hash| *hash != 0),
            0x0063 => sheet.protection.objects = read_u16(data, 0).is_some_and(|flag| flag != 0),
            0x00DD => sheet.protection.scenarios = read_u16(data, 0).is_some_and(|flag| flag != 0),
            0x0081 => match read_u16(data, 0) {
                Some(flags) => {
                    dialog = flags & 0x0010 != 0;
                    sheet.outline_below = flags & 0x0040 != 0;
                    sheet.outline_right = flags & 0x0080 != 0;
                    sheet.page_setup.fit_to_page = flags & 0x0100 != 0;
                },
                None => reading.malformed(kind, offset),
            },
            0x0014 | 0x0015 => {
                let text = if data.is_empty() {
                    None
                } else {
                    match reading.short_text(data, 0, offset)? {
                        Some(text) => Some(text),
                        None => {
                            reading.malformed(kind, offset);
                            None
                        },
                    }
                };
                if kind == 0x0014 {
                    sheet.page_setup.header = text;
                } else {
                    sheet.page_setup.footer = text;
                }
            },
            0x0026..=0x0029 => match read_f64(data, 0) {
                Some(margin) => page.margins[usize::from(kind - 0x0026)] = Some(margin),
                None => reading.malformed(kind, offset),
            },
            0x002A => {
                sheet.page_setup.print_headings = read_u16(data, 0).is_some_and(|flag| flag != 0)
            },
            0x002B => {
                sheet.page_setup.print_gridlines = read_u16(data, 0).is_some_and(|flag| flag != 0)
            },
            0x0083 => {
                sheet.page_setup.center_horizontally =
                    read_u16(data, 0).is_some_and(|flag| flag != 0)
            },
            0x0084 => {
                sheet.page_setup.center_vertically = read_u16(data, 0).is_some_and(|flag| flag != 0)
            },
            0x00A1 => setup(reading, sheet, &mut page, data, offset),
            0x001A | 0x001B => breaks(reading, sheet, kind, data, offset)?,
            0x0018 | 0x0218 => reading.note(Class::DefinedNames, offset),
            _ if is_drawing(kind) => reading.note(Class::DrawingObjects, offset),
            _ if globals.record(reading, kind, data, offset) => {},
            _ if match tables.as_deref_mut() {
                Some(tables) => tables.record(reading, kind, data, offset)?,
                None => false,
            } => {},
            _ if is_structural(kind) => {},
            _ => reading.note_record(kind, offset),
        }
    };
    finish_note(reading, sheet, &mut pending_note)?;
    if let Some((row, column, xf, formula_offset)) = pending_formula {
        reading.record(Class::MissingStringResult, formula_offset, 1);
        cells.add(
            reading,
            row,
            column,
            xf,
            cells::text(String::new()),
            formula_offset,
        )?;
    }
    if let Some(width) = standard_width {
        sheet.default_column_width = Some(width);
    }
    finish_page(reading, sheet, page, base);
    sheet.cells = cells.finish(reading)?;
    reading.end_substream();
    Ok(WorksheetRead { end, dialog })
}

/// Skip an embedded substream up to its matching `EOF`.
fn skip_substream(records: &mut litchi_biff::Records<'_>) -> Result<()> {
    let mut depth = 1_usize;
    while depth > 0 {
        let record = next_record(records, "embedded substream EOF")?;
        match record.kind().get() {
            BOF_BIFF5 | BOF_BIFF4 | BOF_BIFF3 | BOF_BIFF2 => depth += 1,
            EOF => depth -= 1,
            _ => {},
        }
    }
    Ok(())
}

/// `MULRK` (0x00BD) or `MULBLANK` (0x00BE): a run of cells in one row.
fn packed_cells(
    reading: &mut Reading,
    cells: &mut CellList,
    kind: u16,
    data: &[u8],
    offset: usize,
) -> Result<()> {
    let entry = if kind == 0x00BD { 6 } else { 2 };
    let layout = (|| {
        let row = read_u16(data, 0)?;
        let first = read_u16(data, 2)?;
        let body = data.len().checked_sub(6)?;
        if body % entry != 0 {
            return None;
        }
        let count = body / entry;
        let last = read_u16(data, data.len() - 2)?;
        (usize::from(last) + 1 == usize::from(first) + count).then_some((row, first, count))
    })();
    let Some((row, first, count)) = layout else {
        reading.malformed(kind, offset);
        return Ok(());
    };
    cells.reserve(reading, count)?;
    for index in 0..count {
        let at = 4 + index * entry;
        let xf = read_u16(data, at).unwrap_or(0);
        let value = if kind == 0x00BD {
            let raw = data.get(at + 2..at + 6).map_or(0, |raw| {
                u32::from_le_bytes([raw[0], raw[1], raw[2], raw[3]])
            });
            Value::Number(cells::rk(raw))
        } else {
            Value::Blank
        };
        let column = first.saturating_add(u16::try_from(index).unwrap_or(u16::MAX));
        cells.push(row, column, xf, value, offset);
    }
    Ok(())
}

/// A `ROW` record (0x0208): its row and properties.
fn row_info(data: &[u8]) -> Option<(u16, RowInfo)> {
    let row = read_u16(data, 0)?;
    let height = read_u16(data, 6)?;
    let flags = read_u16(data, 12)?;
    let xf = read_u16(data, 14)?;
    Some((
        row,
        RowInfo {
            height: (height & 0x8000 == 0).then_some(height & 0x7FFF),
            hidden: flags & 0x0020 != 0,
            outline: u8::try_from(flags & 0x0007).unwrap_or(0),
            collapsed: flags & 0x0010 != 0,
            xf: (flags & 0x0080 != 0).then_some(u32::from(xf & 0x0FFF)),
        },
    ))
}

/// A `COLINFO` record (0x007D).
fn column_info(data: &[u8]) -> Option<ColumnInfo> {
    let first = read_u16(data, 0)?;
    let last = read_u16(data, 2)?;
    let width = read_u16(data, 4)?;
    let xf = read_u16(data, 6)?;
    let flags = read_u16(data, 8)?;
    if first > last || first > 255 {
        return None;
    }
    Some(ColumnInfo {
        first: u32::from(first),
        last: u32::from(last.min(255)),
        width: Some(f64::from(width) / 256.0),
        hidden: flags & 0x0001 != 0,
        outline: u8::try_from((flags >> 8) & 0x0007).unwrap_or(0),
        collapsed: flags & 0x1000 != 0,
        xf: Some(u32::from(xf)),
    })
}

/// `MERGECELLS` (0x00E5): a count and the merged ranges.
fn merges(reading: &mut Reading, sheet: &mut Sheet, data: &[u8], offset: usize) -> Result<()> {
    let Some(count) = read_u16(data, 0).map(usize::from) else {
        reading.malformed(0x00E5, offset);
        return Ok(());
    };
    if data.len() != 2 + count * 8 {
        reading.malformed(0x00E5, offset);
        return Ok(());
    }
    reading.budget.charge(count * size_of::<Range>())?;
    sheet
        .merges
        .try_reserve(count)
        .map_err(|_error| Error::Allocation("reading merged cells"))?;
    for entry in data[2..].chunks_exact(8) {
        let field = |at: usize| u32::from(u16::from_le_bytes([entry[at], entry[at + 1]]));
        sheet
            .merges
            .push(Range::new(field(0), field(4), field(2), field(6)));
    }
    Ok(())
}

/// `NOTE` (0x001C): a note's first record, or (row 0xFFFF) a continuation
/// of the text.
fn note(
    reading: &mut Reading,
    sheet: &mut Sheet,
    pending: &mut Option<PendingNote>,
    data: &[u8],
    offset: usize,
) -> Result<()> {
    let (Some(row), Some(column), Some(length)) =
        (read_u16(data, 0), read_u16(data, 2), read_u16(data, 4))
    else {
        reading.malformed(0x001C, offset);
        return Ok(());
    };
    let Some(part) = data.get(6..) else {
        reading.malformed(0x001C, offset);
        return Ok(());
    };
    if row == 0xFFFF {
        let Some(note) = pending.as_mut() else {
            reading.malformed(0x001C, offset);
            return Ok(());
        };
        let take = part.len().min(usize::from(length)).min(note.remaining);
        reading.budget.charge(take)?;
        note.bytes
            .try_reserve(take)
            .map_err(|_error| Error::Allocation("reading cell notes"))?;
        note.bytes.extend_from_slice(&part[..take]);
        note.remaining -= take;
        return Ok(());
    }
    finish_note(reading, sheet, pending)?;
    let total = usize::from(length);
    let take = part.len().min(total);
    reading.budget.charge(take)?;
    let mut bytes = Vec::new();
    bytes
        .try_reserve(take)
        .map_err(|_error| Error::Allocation("reading cell notes"))?;
    bytes.extend_from_slice(&part[..take]);
    *pending = Some(PendingNote {
        row,
        column,
        remaining: total - take,
        bytes,
        offset,
    });
    Ok(())
}

/// Decode and store the note being assembled, if any.
fn finish_note(
    reading: &mut Reading,
    sheet: &mut Sheet,
    pending: &mut Option<PendingNote>,
) -> Result<()> {
    let Some(note) = pending.take() else {
        return Ok(());
    };
    if note.remaining > 0 {
        reading.malformed(0x001C, note.offset);
    }
    let text = reading.text(&note.bytes, note.offset)?;
    reserve_one(&mut reading.budget, &mut sheet.notes, "reading cell notes")?;
    sheet.notes.push(Note {
        row: u32::from(note.row),
        column: u32::from(note.column),
        author: String::new(),
        text,
    });
    Ok(())
}

/// `SELECTION` (0x001D): the pane, active cell and selected ranges.
fn selection(
    reading: &mut Reading,
    page: &mut PageState,
    data: &[u8],
    offset: usize,
) -> Result<()> {
    let parsed = (|| {
        let pane = *data.first()?;
        let row = read_u16(data, 1)?;
        let column = read_u16(data, 3)?;
        let count = usize::from(read_u16(data, 7)?);
        let refs = data.get(9..9 + count * 6)?;
        Some((pane, row, column, count, refs))
    })();
    let Some((pane, row, column, count, refs)) = parsed else {
        reading.malformed(0x001D, offset);
        return Ok(());
    };
    reading.budget.charge(count * size_of::<Range>())?;
    let mut ranges = Vec::new();
    ranges
        .try_reserve_exact(count)
        .map_err(|_error| Error::Allocation("reading selections"))?;
    for entry in refs.chunks_exact(6) {
        let first_row = u32::from(u16::from_le_bytes([entry[0], entry[1]]));
        let last_row = u32::from(u16::from_le_bytes([entry[2], entry[3]]));
        ranges.push(Range::new(
            first_row,
            u32::from(entry[4]),
            last_row,
            u32::from(entry[5]),
        ));
    }
    reserve_one(
        &mut reading.budget,
        &mut page.selections,
        "reading selections",
    )?;
    page.selections
        .push((pane, (u32::from(row), u32::from(column)), ranges));
    Ok(())
}

/// `SETUP` (0x00A1): paper size, scale, fit and orientation, and (Excel
/// 5.0/95) the header and footer margins.
fn setup(
    reading: &mut Reading,
    sheet: &mut Sheet,
    page: &mut PageState,
    data: &[u8],
    offset: usize,
) {
    let (Some(paper), Some(scale), Some(fit_width), Some(fit_height), Some(flags)) = (
        read_u16(data, 0),
        read_u16(data, 2),
        read_u16(data, 6),
        read_u16(data, 8),
        read_u16(data, 10),
    ) else {
        reading.malformed(0x00A1, offset);
        return;
    };
    let setup = &mut sheet.page_setup;
    setup.fit_width = Some(fit_width);
    setup.fit_height = Some(fit_height);
    // fNoPls: the printer fields are not set.
    if flags & 0x0004 == 0 {
        setup.paper_size = Some(paper);
        setup.scale = Some(scale);
        // fNoOrient: the orientation is not set.
        if flags & 0x0040 == 0 {
            setup.orientation = Some(if flags & 0x0002 != 0 {
                Orientation::Portrait
            } else {
                Orientation::Landscape
            });
        }
    }
    if let (Some(header), Some(footer)) = (read_f64(data, 16), read_f64(data, 24)) {
        page.header_footer_margins = Some((header, footer));
    }
}

/// `VERTICALPAGEBREAKS` (0x001A) or `HORIZONTALPAGEBREAKS` (0x001B): a
/// count and one column or row per break.
fn breaks(
    reading: &mut Reading,
    sheet: &mut Sheet,
    kind: u16,
    data: &[u8],
    offset: usize,
) -> Result<()> {
    let Some(count) = read_u16(data, 0).map(usize::from) else {
        reading.malformed(kind, offset);
        return Ok(());
    };
    if data.len() < 2 + count * 2 {
        reading.malformed(kind, offset);
        return Ok(());
    }
    let target = if kind == 0x001B {
        &mut sheet.page_setup.row_breaks
    } else {
        &mut sheet.page_setup.column_breaks
    };
    reading.budget.charge(count * size_of::<u32>())?;
    target
        .try_reserve(count)
        .map_err(|_error| Error::Allocation("reading page breaks"))?;
    for entry in data[2..2 + count * 2].chunks_exact(2) {
        target.push(u32::from(u16::from_le_bytes([entry[0], entry[1]])));
    }
    // Excel lists breaks in ascending order once each.
    target.sort_unstable();
    target.dedup();
    Ok(())
}

/// Apply the collected page and view state: margins, panes and the
/// selection of the active pane. Selections of other panes are recorded as
/// [`Class::CellSelection`].
fn finish_page(reading: &mut Reading, sheet: &mut Sheet, page: PageState, base: usize) {
    if page.margins.iter().any(Option::is_some) || page.header_footer_margins.is_some() {
        let [left, right, top, bottom] = [
            page.margins[0].unwrap_or(0.75),
            page.margins[1].unwrap_or(0.75),
            page.margins[2].unwrap_or(1.0),
            page.margins[3].unwrap_or(1.0),
        ];
        let (header, footer) = page.header_footer_margins.unwrap_or((0.5, 0.5));
        sheet.page_setup.margins = Some(Margins {
            left,
            right,
            top,
            bottom,
            header,
            footer,
        });
    }
    let mut active_pane = 3;
    if let Some((x, y, top, left, active)) = page.pane {
        active_pane = active;
        let (top_row, left_column) = (u32::from(top), u32::from(left));
        if page.frozen {
            sheet.view.pane = Some(Pane::Frozen {
                rows: u32::from(y),
                columns: u32::from(x),
                top_row,
                left_column,
            });
        } else if x != 0 || y != 0 {
            sheet.view.pane = Some(Pane::Split {
                x: f64::from(x),
                y: f64::from(y),
                top_row,
                left_column,
            });
        }
    }
    for (pane, active_cell, ranges) in page.selections {
        if pane == active_pane {
            sheet.view.active_cell = Some(active_cell);
            sheet.view.selection = ranges;
        } else {
            reading.note(Class::CellSelection, base);
        }
    }
}
