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
    /// The offset of the `WINDOW1` record.
    window_offset: usize,
}

impl Globals {
    /// Read one workbook-level record; `false` when `kind` is not one.
    fn record(&mut self, reading: &mut Reading, kind: u16, data: &[u8], offset: usize) -> bool {
        match kind {
            0x0042 => reading.set_codepage(data, offset),
            0x0022 => self.date1904 = read_u16(data, 0) == Some(1),
            0x0019 => self.windows_protected = read_u16(data, 0).is_some_and(|flag| flag != 0),
            0x003D => {
                if reading.audit.is_some() {
                    // The BIFF8 writer emits its standard window geometry, options and tab width.
                    let defaults = [0x0168, 0x001e, 0x4000, 0x2000, 0x0038];
                    if defaults
                        .iter()
                        .enumerate()
                        .any(|(i, &v)| read_u16(data, i * 2).is_some_and(|x| x != v))
                        || read_u16(data, 16).is_some_and(|v| v != 600)
                    {
                        reading.record(Class::WindowSettings, offset, 1);
                    }
                }
                // WINDOW1: the tab fields follow the window geometry; Excel
                // 4.0 has none.
                if let (Some(active), Some(first)) = (read_u16(data, 10), read_u16(data, 12)) {
                    self.active_tab = usize::from(active);
                    self.first_tab = usize::from(first);
                    self.window_offset = offset;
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

fn drawing_record(reading: &mut Reading, kind: u16, data: &[u8], offset: usize) -> Result<()> {
    let change = match kind {
        0x007f if reading.audit.is_some() => Class::Picture,
        0x005d if reading.audit.is_some() => {
            // The BIFF4/5 OBJ common header ends in the anchor and macro byte count.
            if read_u16(data, 26).is_some_and(|n| n != 0) {
                reading.note(Class::ObjectMacro, offset)?;
            }
            match read_u16(data, 4) {
                Some(7 | 11..=20) => Class::Control,
                Some(8)
                    if reading.version == BiffVersion::Biff5
                        && read_u16(data, 50).is_some_and(|n| n >= 6) =>
                {
                    Class::OleObject
                },
                Some(8) => Class::Picture,
                _ => Class::DrawingObjects,
            }
        },
        _ => Class::DrawingObjects,
    };
    reading.note(change, offset)
}

/// Read an Excel 5.0/95 `Book` stream into a workbook description.
pub(crate) fn read_workbook(reading: &mut Reading, stream: &[u8]) -> Result<Book> {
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
    let globals_end = loop {
        let record = next_record(&mut records, "Book stream globals EOF")?;
        let (kind, data, offset) = (record.kind().get(), record.payload(), record.offset());
        match kind {
            EOF => break offset + record.encoded().len(),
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
            0x0018 => reading.note(Class::DefinedNames, offset)?,
            _ if globals.record(reading, kind, data, offset) => {},
            _ if tables.record(reading, kind, data, offset)? => {},
            _ if is_structural(kind) => {
                if reading.audit.is_some() && matches!(kind, 0x0080 | 0x00BF | 0x00C0) {
                    reading.note_record(kind, offset)?;
                }
            },
            _ => reading.note_record(kind, offset)?,
        }
    };
    reading.budget.charge(globals_end)?;
    reading.end_substream();
    let mut book = Book::default();
    let mut names = SheetNames::default();
    let mut lowered_index = Vec::new();
    lowered_index
        .try_reserve_exact(catalog.len())
        .map_err(|_error| Error::Allocation("reading the sheet catalog"))?;
    let mut substreams = Substreams::new(reading, &catalog, globals_end, stream)?;
    for entry in catalog {
        let pending = reading
            .audit
            .as_mut()
            .map(|audit| audit.formulas.start_sheet(book.sheets.len()));
        let sheet = match entry.sheet_type {
            0 => match substreams.claim(entry.position) {
                Ok(end) => worksheet_at(reading, &stream[..end], &entry, tables.xf_count())?,
                Err(reason) => {
                    reading.record(Class::SheetPosition, entry.offset, reason);
                    None
                },
            },
            kind @ (1 | 2 | 6) if reading.audit.is_some() => {
                let change = if kind == 2 {
                    Class::ChartSheet
                } else {
                    Class::MacroSheet
                };
                reading.record(change, entry.offset, u32::from(kind));
                if let Some(audit) = &mut reading.audit {
                    audit
                        .formulas
                        .placeholder(&mut reading.budget, book.sheets.len())?;
                }
                let mut sheet = Sheet::new(entry.name.clone());
                sheet.visibility = entry.visibility;
                Some(sheet)
            },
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
        } else if let (Some(audit), Some(pending)) = (&mut reading.audit, pending) {
            audit.formulas.discard_sheet(pending);
        }
    }
    unlisted_substreams(reading, stream, globals_end, &substreams);
    // A tab that is not read falls back to the first visible worksheet, as
    // the active and first visible tab must be visible.
    let first_visible = match book
        .sheets
        .iter()
        .position(|sheet| sheet.visibility == Visibility::Visible)
    {
        Some(index) => index,
        None => {
            // Every worksheet read is hidden (the visible ones were not
            // read); a workbook shows at least one, so the first is shown.
            if let Some(first) = book.sheets.first_mut() {
                first.visibility = Visibility::Visible;
                reading.record(Class::NoVisibleSheet, 0, 0);
            }
            0
        },
    };
    // A tab naming a hidden worksheet moves to the first visible one, as
    // LibreOffice moves it ([Class::HiddenTab]).
    let mut tab = |index: usize| match lowered_index.get(index).copied().flatten() {
        Some(lowered) if book.sheets[lowered].visibility == Visibility::Visible => lowered,
        Some(_) => {
            reading.record(
                Class::HiddenTab,
                globals.window_offset,
                u32::try_from(index).unwrap_or(u32::MAX),
            );
            first_visible
        },
        None => first_visible,
    };
    book.active_sheet = tab(globals.active_tab);
    book.first_visible_sheet = tab(globals.first_tab);
    super::formulas::translate(reading, &mut book, stream, &lowered_index)?;
    finish_book(reading, book, tables, &globals)
}

/// Why a `BOUNDSHEET` position is not read, the observed value of its
/// [`Class::SheetPosition`] entry.
const POSITION_OUTSIDE: u32 = 0;
const POSITION_IN_GLOBALS: u32 = 1;
const POSITION_REPEATED: u32 = 2;
const POSITION_UNTERMINATED: u32 = 3;

/// Whether a substream `BOF` record starts at `position`: a BIFF5 `BOF`
/// whose payload of 4 to 16 bytes fits in the stream. Only such positions
/// bound the window of the worksheet before them, so a catalog entry
/// pointing into a worksheet does not cut it short.
fn starts_substream(stream: &[u8], position: usize) -> bool {
    stream.get(position..position + 4).is_some_and(|header| {
        let length = usize::from(u16::from_le_bytes([header[2], header[3]]));
        u16::from_le_bytes([header[0], header[1]]) == BOF_BIFF5
            && (4..=16).contains(&length)
            && position + 4 + length <= stream.len()
    })
}

/// The worksheet positions of the sheet catalog, each read at most once.
///
/// A worksheet starting at a position is read up to the next listed
/// position (or the end of the stream), so the substreams read never
/// overlap and the whole stream is read at most once.
struct Substreams {
    /// The distinct listed positions past the globals where a `BOF` starts,
    /// ascending.
    starts: Vec<usize>,
    /// Whether the substream at each start was read.
    read: Vec<bool>,
    globals_end: usize,
    stream_len: usize,
}

impl Substreams {
    fn new(
        reading: &mut Reading,
        catalog: &[Boundsheet],
        globals_end: usize,
        stream: &[u8],
    ) -> Result<Self> {
        let stream_len = stream.len();
        reading
            .budget
            .charge(catalog.len().saturating_mul(size_of::<usize>() + 1))?;
        let mut starts = Vec::new();
        starts
            .try_reserve_exact(catalog.len())
            .map_err(|_error| Error::Allocation("reading the sheet catalog"))?;
        starts.extend(
            catalog
                .iter()
                .map(|entry| entry.position)
                .filter(|position| {
                    (globals_end..stream_len).contains(position)
                        && starts_substream(stream, *position)
                }),
        );
        starts.sort_unstable();
        starts.dedup();
        let mut read = Vec::new();
        read.try_reserve_exact(starts.len())
            .map_err(|_error| Error::Allocation("reading the sheet catalog"))?;
        read.resize(starts.len(), false);
        Ok(Self {
            starts,
            read,
            globals_end,
            stream_len,
        })
    }

    /// The end of the window the substream at `position` is read in, or
    /// why it is not read.
    fn claim(&mut self, position: usize) -> std::result::Result<usize, u32> {
        if position < self.globals_end {
            return Err(POSITION_IN_GLOBALS);
        }
        let index = self
            .starts
            .binary_search(&position)
            .map_err(|_| POSITION_OUTSIDE)?;
        if std::mem::replace(&mut self.read[index], true) {
            return Err(POSITION_REPEATED);
        }
        Ok(self
            .starts
            .get(index + 1)
            .copied()
            .unwrap_or(self.stream_len))
    }

    /// Whether a `BOUNDSHEET` entry names `position`.
    fn is_listed(&self, position: usize) -> bool {
        self.starts.binary_search(&position).is_ok()
    }
}

/// Record the top-level substreams after the globals that no `BOUNDSHEET`
/// entry points at ([`Class::UnlistedSubstream`]), and the
/// bytes after the last one ([`Class::TrailingData`]), in one linear pass.
fn unlisted_substreams(
    reading: &mut Reading,
    stream: &[u8],
    globals_end: usize,
    substreams: &Substreams,
) {
    let Some(rest) = stream.get(globals_end..) else {
        return;
    };
    let Ok(records) = records(rest) else {
        return;
    };
    let mut depth = 0_usize;
    let mut end = globals_end;
    for record in records {
        let Ok(record) = record else {
            break;
        };
        let offset = globals_end + record.offset();
        match record.kind().get() {
            BOF_BIFF5 | BOF_BIFF4 | BOF_BIFF3 | BOF_BIFF2 => {
                if depth == 0 && !substreams.is_listed(offset) {
                    let dt = read_u16(record.payload(), 2).unwrap_or(0);
                    reading.record(Class::UnlistedSubstream, offset, u32::from(dt));
                }
                depth += 1;
            },
            EOF if depth > 0 => {
                depth -= 1;
                if depth == 0 {
                    end = offset + record.encoded().len();
                }
            },
            _ if depth == 0 => break,
            _ => {},
        }
    }
    record_trailing(reading, stream, end);
}

/// Record the bytes after `end` as [`Class::TrailingData`], unless they are
/// zero padding.
fn record_trailing(reading: &mut Reading, stream: &[u8], end: usize) {
    let Some(rest) = stream.get(end..) else {
        return;
    };
    if rest.iter().any(|byte| *byte != 0) {
        reading.record(
            Class::TrailingData,
            end,
            u32::try_from(rest.len()).unwrap_or(u32::MAX),
        );
    }
}

/// The sheet names given so far, by their caseless identity, and the next
/// suffix to try for each repeated base name.
#[derive(Default)]
struct SheetNames {
    keys: std::collections::HashSet<String>,
    suffixes: std::collections::HashMap<String, usize>,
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
        let base_key = crate::sheet_name::key(&candidate);
        if self.keys.contains(&base_key) {
            // Each base name keeps its next suffix, so every suffix is
            // tried at most once per base name and the names are given in
            // linear time.
            let ordinal = self.suffixes.entry(base_key).or_insert(1);
            loop {
                *ordinal += 1;
                let suffix = format!(" ({ordinal})");
                let room = units.saturating_sub(suffix.encode_utf16().count());
                candidate = format!("{}{suffix}", truncate(&base, room));
                if !self.keys.contains(&crate::sheet_name::key(&candidate)) {
                    break;
                }
            }
        }
        if candidate != name {
            reading.record(Class::SheetName, offset, sheet_name_fault(name));
        }
        reading
            .budget
            .charge(candidate.len().saturating_mul(4).saturating_add(64))?;
        self.keys.insert(crate::sheet_name::key(&candidate));
        Ok(candidate)
    }
}

/// What a repaired sheet name had wrong, the observed value of its
/// [`Class::SheetName`] entry: the first forbidden character, 0x27 for an
/// edge apostrophe, zero for an empty name, and the number of UTF-16 code
/// units of a repeated name.
fn sheet_name_fault(name: &str) -> u32 {
    match crate::records::sheet_name_fault(name) {
        Some(crate::records::SheetNameFault::ForbiddenCharacter(character)) => u32::from(character),
        Some(crate::records::SheetNameFault::EdgeApostrophe) => 0x27,
        Some(crate::records::SheetNameFault::Empty) => 0,
        Some(crate::records::SheetNameFault::TooLong { utf16_units }) => {
            u32::try_from(utf16_units).unwrap_or(u32::MAX)
        },
        None => u32::try_from(name.encode_utf16().count()).unwrap_or(u32::MAX),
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
fn worksheet_at(
    reading: &mut Reading,
    stream: &[u8],
    entry: &Boundsheet,
    xf_count: usize,
) -> Result<Option<Sheet>> {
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
    let window = &stream[entry.position..];
    reading.budget.charge(window.len())?;
    let read = match read_worksheet(
        reading,
        window,
        entry.position,
        &mut sheet,
        None,
        &mut globals,
        xf_count,
    ) {
        Ok(read) => read,
        // The substream does not end before the next listed one.
        Err(Error::Eof(_)) => {
            reading.end_substream();
            reading.record(Class::SheetPosition, entry.offset, POSITION_UNTERMINATED);
            return Ok(None);
        },
        Err(error) => return Err(error),
    };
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
pub(crate) fn read_single_worksheet(reading: &mut Reading, stream: &[u8]) -> Result<Book> {
    let mut tables = StyleTables::default();
    let mut globals = Globals::default();
    let mut sheet = Sheet::new("Sheet1");
    reading.budget.charge(stream.len())?;
    let read = read_worksheet(
        reading,
        stream,
        0,
        &mut sheet,
        Some(&mut tables),
        &mut globals,
        0,
    )?;
    record_trailing(reading, stream, read.end);
    let mut book = Book::default();
    book.sheets.push(sheet);
    super::formulas::translate(reading, &mut book, stream, &[Some(0)])?;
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
    // Without any XF record every cell, row and column uses the default
    // format; references past a known table were repaired while reading.
    if xf_count == 0 {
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
    selections: Vec<Selection>,
    /// A `SETUP` record was read.
    setup: bool,
}

/// One `SELECTION` record.
struct Selection {
    pane: u8,
    active_cell: (u32, u32),
    active_range: usize,
    ranges: Vec<Range>,
    offset: usize,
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
    xf_count: usize,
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
    let mut cells = CellList::new(xf_count);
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
                reading.note(Class::EmbeddedChart, offset)?;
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
                            reading.note(Class::RichTextRuns, offset)?;
                        }
                        cells.add(reading, row, column, xf, cells::text(text), offset)?;
                    },
                    _ => reading.malformed(kind, offset),
                }
            },
            0x00BD | 0x00BE => packed_cells(reading, &mut cells, kind, data, offset)?,
            0x0006 | 0x0406 => {
                if reading.audit.is_none() {
                    reading.note(Class::FormulaText, base)?;
                }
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
            // An upgrade expands SHRFMLA when it translates the member cells.
            0x04BC if reading.audit.is_some() => {},
            0x0221 | 0x04BC | 0x0236 => reading.note(
                Class::FormulaText,
                if reading.audit.is_some() {
                    offset
                } else {
                    base
                },
            )?,
            0x0208 => match row_info(data) {
                Some((row, mut info)) => {
                    info.xf = info.xf.map(|xf| {
                        let xf = u16::try_from(xf).unwrap_or(u16::MAX);
                        u32::from(cells::checked_xf(reading, xf, cells.xf_count, offset))
                    });
                    reading.budget.charge(2 * size_of::<RowInfo>() + 16)?;
                    sheet.rows.insert(u32::from(row), info);
                },
                None => reading.malformed(kind, offset),
            },
            0x007D => match column_info(data) {
                Some(mut info) => {
                    info.xf = info.xf.map(|xf| {
                        let xf = u16::try_from(xf).unwrap_or(u16::MAX);
                        u32::from(cells::checked_xf(reading, xf, cells.xf_count, offset))
                    });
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
                    // 0x0400 says the sheet is the one displayed, which the
                    // active tab carries; the page-break preview flag
                    // (0x0800) is later than these formats.
                    // Outline symbols (0x0080) shown, the default gridline
                    // colour (0x0020) and a frozen pane without a split
                    // (0x0100) are what the model writes.
                    // Bit 0x0800, page-break preview in later versions, is
                    // not one these formats define.
                    if flags & 0x0080 == 0
                        || flags & 0x0020 == 0
                        || flags & 0x0800 != 0
                        || (flags & 0x0008 != 0 && flags & 0x0100 == 0)
                    {
                        reading.record(Class::ViewFlags, offset, u32::from(flags));
                    }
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
                    // Automatic page breaks shown (0x0001) and outline
                    // symbols shown (0x0400), without applied outline styles
                    // (0x0020), window synchronisation (0x3000) or the
                    // alternate expression and formula entry (0xC000), are
                    // what the model writes.
                    if flags & 0x0001 == 0 || flags & 0x0400 == 0 || flags & 0xF020 != 0 {
                        reading.record(Class::ViewFlags, offset, u32::from(flags));
                    }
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
            0x0018 | 0x0218 => reading.note(Class::DefinedNames, offset)?,
            _ if is_drawing(kind) => drawing_record(reading, kind, data, offset)?,
            _ if globals.record(reading, kind, data, offset) => {},
            _ if match tables.as_deref_mut() {
                Some(tables) => {
                    let formatting = tables.record(reading, kind, data, offset)?;
                    cells.xf_count = tables.xf_count();
                    formatting
                },
                None => false,
            } => {},
            _ if is_structural(kind) => {
                if reading.audit.is_some() && matches!(kind, 0x0080 | 0x00BF | 0x00C0) {
                    reading.note_record(kind, offset)?;
                }
            },
            crate::pivot_table::SXVIEW_TYPE => {
                reading.pivot_table_count += 1;
                reading.note_record(kind, offset)?;
            },
            _ => reading.note_record(kind, offset)?,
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
    finish_page(reading, sheet, page, base)?;
    sheet.cells = cells.finish(reading, stream, base)?;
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
        cells.push(reading, row, column, xf, value, offset);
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
        let active_range = usize::from(read_u16(data, 5)?);
        let count = usize::from(read_u16(data, 7)?);
        let refs = data.get(9..9 + count * 6)?;
        Some((pane, row, column, active_range, count, refs))
    })();
    let Some((pane, row, column, active_range, count, refs)) = parsed else {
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
    page.selections.push(Selection {
        pane,
        active_cell: (u32::from(row), u32::from(column)),
        active_range,
        ranges,
        offset,
    });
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
    page.setup = true;
    let no_printer_settings = flags & 0x0004 != 0;
    if !no_printer_settings && (118..=255).contains(&paper) {
        // A printer driver's own paper identifier, kept as stored.
        reading.record(Class::PaperSize, offset, u32::from(paper));
    }
    // The fields the model does not hold, as the bits of
    // `PAGE_SETUP_*`; the resolution and copies only count with the printer
    // settings.
    let mut dropped = 0_u32;
    for (set, bit) in [
        (flags & 0x0001 != 0, PAGE_SETUP_ORDER),
        (flags & 0x0008 != 0, PAGE_SETUP_BLACK_AND_WHITE),
        (flags & 0x0010 != 0, PAGE_SETUP_DRAFT),
        (flags & 0x0020 != 0, PAGE_SETUP_NOTES),
        (flags & 0x0080 != 0, PAGE_SETUP_FIRST_PAGE),
        (
            !no_printer_settings
                && (read_u16(data, 12).is_some_and(|resolution| resolution != 600)
                    || read_u16(data, 14).is_some_and(|resolution| resolution != 600)),
            PAGE_SETUP_RESOLUTION,
        ),
        (
            !no_printer_settings && read_u16(data, 32).is_some_and(|copies| copies > 1),
            PAGE_SETUP_COPIES,
        ),
    ] {
        if set {
            dropped |= bit;
        }
    }
    if dropped != 0 {
        reading.record(Class::PageSetupFields, offset, dropped);
    }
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

/// The observed bits of a [`Class::PageSetupFields`] entry: the `SETUP`
/// fields that are not read.
const PAGE_SETUP_ORDER: u32 = 0x01;
const PAGE_SETUP_BLACK_AND_WHITE: u32 = 0x02;
const PAGE_SETUP_DRAFT: u32 = 0x04;
const PAGE_SETUP_NOTES: u32 = 0x08;
const PAGE_SETUP_FIRST_PAGE: u32 = 0x10;
const PAGE_SETUP_RESOLUTION: u32 = 0x20;
const PAGE_SETUP_COPIES: u32 = 0x40;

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
    Ok(())
}

/// Apply the collected page and view state: margins, panes and the
/// selection of the active pane. Selections of other panes are recorded as
/// [`Class::CellSelection`].
fn finish_page(
    reading: &mut Reading,
    sheet: &mut Sheet,
    page: PageState,
    base: usize,
) -> Result<()> {
    // Excel lists page breaks in ascending order once each.
    for breaks in [
        &mut sheet.page_setup.row_breaks,
        &mut sheet.page_setup.column_breaks,
    ] {
        breaks.sort_unstable();
        breaks.dedup();
    }
    // The model writes the printer settings with the margins, so a SETUP
    // record gives margins (Excel's defaults where none are stored).
    if page.setup
        || page.margins.iter().any(Option::is_some)
        || page.header_footer_margins.is_some()
    {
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
    for selection in page.selections {
        if selection.pane != active_pane {
            reading.note(Class::CellSelection, base)?;
            continue;
        }
        let (row, column) = selection.active_cell;
        let inside = selection
            .ranges
            .get(selection.active_range)
            .is_some_and(|range| range.contains(row, column));
        if !inside {
            reading.record(
                Class::ActiveCell,
                selection.offset,
                (row & 0xFFFF) | (column & 0xFFFF) << 16,
            );
        }
        sheet.view.active_cell = Some(selection.active_cell);
        sheet.view.selection = selection.ranges;
    }
    Ok(())
}
