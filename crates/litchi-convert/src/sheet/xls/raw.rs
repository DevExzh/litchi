//! A narrow scan of the BIFF8 Workbook stream for the records the typed
//! `litchi-xls` reader does not expose in token form: the formula token
//! streams of cells, shared and array formulas and defined names, and the
//! SUPBOOK / EXTERNSHEET / EXTERNNAME tables their 3-D references and name
//! operands resolve through, and the STYLE records of named cell styles.
//!
//! The scan is best effort: an encrypted or malformed stream yields `None`
//! and the reader falls back to the rendered formula text of the typed
//! reader.

use std::collections::HashMap;

/// The token stream of one formula: `cce` bytes of `rgce`, then the
/// `rgcb` extra data (array constants).
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub(crate) struct Tokens {
    pub(crate) cce: usize,
    pub(crate) bytes: Vec<u8>,
}

impl Tokens {
    pub(crate) fn rgce(&self) -> &[u8] {
        self.bytes.get(..self.cce).unwrap_or(&[])
    }

    pub(crate) fn extra(&self) -> &[u8] {
        self.bytes.get(self.cce..).unwrap_or(&[])
    }
}

/// A shared or array formula with the range it covers.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Group {
    pub(crate) first_row: u16,
    pub(crate) last_row: u16,
    pub(crate) first_column: u16,
    pub(crate) last_column: u16,
    pub(crate) tokens: Tokens,
}

/// The formula records of one worksheet substream.
#[derive(Debug, Clone, Default)]
pub(crate) struct RawSheet {
    pub(crate) formulas: HashMap<(u16, u16), Tokens>,
    pub(crate) shared: Vec<Group>,
    pub(crate) arrays: Vec<Group>,
}

impl RawSheet {
    /// The shared formula a `PtgExp` anchored at `anchor` points at.
    pub(crate) fn shared_at(&self, row: u16, column: u16, anchor: (u16, u16)) -> Option<&Group> {
        self.shared
            .iter()
            .find(|group| (group.first_row, group.first_column) == anchor)
            .or_else(|| {
                self.shared.iter().find(|group| {
                    (group.first_row..=group.last_row).contains(&row)
                        && (group.first_column..=group.last_column).contains(&column)
                })
            })
    }

    /// The array formula anchored at `anchor`.
    pub(crate) fn array_at(&self, anchor: (u16, u16)) -> Option<&Group> {
        self.arrays
            .iter()
            .find(|group| (group.first_row, group.first_column) == anchor)
    }
}

/// A supporting workbook (SUPBOOK).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum SupBook {
    /// This workbook.
    Internal,
    /// The add-in function table.
    AddIn,
    /// Another workbook, by its encoded path, with its sheet names.
    External { path: String, sheets: Vec<String> },
    /// A DDE or OLE link.
    Other,
}

/// One EXTERNSHEET entry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Xti {
    pub(crate) sup_book: u16,
    pub(crate) first: i16,
    pub(crate) last: i16,
}

/// One NAME (Lbl) record.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct RawName {
    pub(crate) name: String,
    pub(crate) builtin: Option<u8>,
    pub(crate) hidden: bool,
    pub(crate) function: bool,
    /// One-based sheet (tab) index, 0 for workbook scope.
    pub(crate) itab: u16,
    pub(crate) tokens: Tokens,
}

/// One STYLE record.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct RawStyle {
    pub(crate) xf: u16,
    /// Built-in style id and outline level.
    pub(crate) builtin: Option<(u8, u8)>,
    pub(crate) name: Option<String>,
}

/// The scanned records.
#[derive(Debug, Clone, Default)]
pub(crate) struct RawWorkbook {
    /// Worksheet substreams in BOUNDSHEET order (every sheet kind).
    pub(crate) sheets: Vec<RawSheet>,
    pub(crate) sup_books: Vec<SupBook>,
    /// External names per SUPBOOK, in record order.
    pub(crate) extern_names: Vec<Vec<String>>,
    pub(crate) xti: Vec<Xti>,
    pub(crate) names: Vec<RawName>,
    pub(crate) styles: Vec<RawStyle>,
    pub(crate) codepage: Option<u16>,
}

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000A;
const CONTINUE: u16 = 0x003C;
const FILEPASS: u16 = 0x002F;
const BOUNDSHEET: u16 = 0x0085;
const SUPBOOK: u16 = 0x01AE;
const EXTERNNAME: u16 = 0x0023;
const EXTERNSHEET: u16 = 0x0017;
const NAME: u16 = 0x0018;
const STYLE: u16 = 0x0293;
const CODEPAGE: u16 = 0x0042;
const FORMULA: u16 = 0x0006;
const SHRFMLA: u16 = 0x04BC;
const ARRAY: u16 = 0x0221;

/// The ceiling on the Workbook stream the scan reads.
const MAX_STREAM: u64 = 1 << 31;

/// Scans the Workbook stream of an XLS compound file.
pub(crate) fn scan(compound: &[u8]) -> Option<RawWorkbook> {
    let mut file = litchi_cfb::OleFile::open(
        std::io::Cursor::new(compound),
        litchi_cfb::OleFileLimits::default(),
    )
    .ok()?;
    let path: &[&str] = if file.exists(&["Workbook"]) {
        &["Workbook"]
    } else {
        &["Book"]
    };
    if file.stream_len(path).ok()? > MAX_STREAM {
        return None;
    }
    let stream = file.open_stream(path).ok()?;
    scan_stream(&stream)
}

/// One logical record: its type and payload with CONTINUE payloads
/// appended.
struct Record<'a> {
    kind: u16,
    offset: usize,
    payload: std::borrow::Cow<'a, [u8]>,
}

fn records(stream: &[u8]) -> impl Iterator<Item = Record<'_>> + '_ {
    let mut position = 0usize;
    std::iter::from_fn(move || {
        let header = stream.get(position..position + 4)?;
        let kind = u16::from_le_bytes([header[0], header[1]]);
        let length = usize::from(u16::from_le_bytes([header[2], header[3]]));
        let offset = position;
        let mut payload =
            std::borrow::Cow::Borrowed(stream.get(position + 4..position + 4 + length)?);
        position += 4 + length;
        while let Some(next) = stream.get(position..position + 4) {
            if u16::from_le_bytes([next[0], next[1]]) != CONTINUE || kind == BOF {
                break;
            }
            let length = usize::from(u16::from_le_bytes([next[2], next[3]]));
            let Some(more) = stream.get(position + 4..position + 4 + length) else {
                break;
            };
            payload.to_mut().extend_from_slice(more);
            position += 4 + length;
        }
        Some(Record {
            kind,
            offset,
            payload,
        })
    })
}

fn u16_at(data: &[u8], offset: usize) -> Option<u16> {
    Some(u16::from_le_bytes([
        *data.get(offset)?,
        *data.get(offset + 1)?,
    ]))
}

fn u32_at(data: &[u8], offset: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        data.get(offset..offset + 4)?.try_into().ok()?,
    ))
}

/// Reads `count` characters stored compressed (one byte each) or as
/// UTF-16, returning the text and the bytes consumed.
fn chars(data: &[u8], offset: usize, count: usize, wide: bool) -> Option<(String, usize)> {
    if wide {
        let bytes = data.get(offset..offset + count * 2)?;
        let units: Vec<u16> = bytes
            .chunks_exact(2)
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect();
        Some((String::from_utf16_lossy(&units), count * 2))
    } else {
        let bytes = data.get(offset..offset + count)?;
        Some((bytes.iter().map(|byte| char::from(*byte)).collect(), count))
    }
}

/// An `XLUnicodeString` (16-bit count), returning the text and the bytes
/// consumed.
pub(crate) fn unicode_string(data: &[u8], offset: usize) -> Option<(String, usize)> {
    let count = usize::from(u16_at(data, offset)?);
    let flags = *data.get(offset + 2)?;
    let (text, used) = chars(data, offset + 3, count, flags & 1 != 0)?;
    Some((text, 3 + used))
}

/// A `ShortXLUnicodeString` (8-bit count).
fn short_string(data: &[u8], offset: usize) -> Option<(String, usize)> {
    let count = usize::from(*data.get(offset)?);
    let flags = *data.get(offset + 1)?;
    let (text, used) = chars(data, offset + 2, count, flags & 1 != 0)?;
    Some((text, 2 + used))
}

fn scan_stream(stream: &[u8]) -> Option<RawWorkbook> {
    let mut workbook = RawWorkbook::default();
    let mut sheet_offsets: Vec<usize> = Vec::new();
    let mut in_globals = true;
    for record in records(stream) {
        if !in_globals {
            break;
        }
        let data = &record.payload[..];
        match record.kind {
            FILEPASS => return None,
            EOF => in_globals = false,
            CODEPAGE => workbook.codepage = u16_at(data, 0),
            BOUNDSHEET => sheet_offsets.push(usize::try_from(u32_at(data, 0)?).ok()?),
            SUPBOOK => {
                let sup_book = parse_sup_book(data).unwrap_or(SupBook::Other);
                workbook.sup_books.push(sup_book);
                workbook.extern_names.push(Vec::new());
            },
            EXTERNNAME => {
                let name = short_string(data, 6)
                    .map(|(text, _)| text)
                    .unwrap_or_default();
                if let Some(names) = workbook.extern_names.last_mut() {
                    names.push(name);
                }
            },
            EXTERNSHEET => {
                let count = usize::from(u16_at(data, 0)?);
                for index in 0..count {
                    let base = 2 + index * 6;
                    let (Some(sup_book), Some(first), Some(last)) = (
                        u16_at(data, base),
                        u16_at(data, base + 2),
                        u16_at(data, base + 4),
                    ) else {
                        break;
                    };
                    workbook.xti.push(Xti {
                        sup_book,
                        first: i16::from_le_bytes(first.to_le_bytes()),
                        last: i16::from_le_bytes(last.to_le_bytes()),
                    });
                }
            },
            NAME => {
                if let Some(name) = parse_name(data) {
                    workbook.names.push(name);
                }
            },
            STYLE => {
                if let Some(style) = parse_style(data) {
                    workbook.styles.push(style);
                }
            },
            _ => {},
        }
    }
    for offset in sheet_offsets {
        workbook
            .sheets
            .push(scan_sheet(stream.get(offset..).unwrap_or(&[])).unwrap_or_default());
    }
    Some(workbook)
}

fn parse_sup_book(data: &[u8]) -> Option<SupBook> {
    let sheet_count = usize::from(u16_at(data, 0)?);
    let marker = u16_at(data, 2)?;
    match marker {
        0x0401 => return Some(SupBook::Internal),
        0x3A01 => return Some(SupBook::AddIn),
        _ => {},
    }
    let count = usize::from(marker);
    let flags = *data.get(4)?;
    let (path, used) = chars(data, 5, count, flags & 1 != 0)?;
    let mut offset = 5 + used;
    let mut sheets = Vec::with_capacity(sheet_count.min(256));
    for _ in 0..sheet_count {
        let (sheet, used) = unicode_string(data, offset)?;
        sheets.push(sheet);
        offset += used;
    }
    if path.starts_with('\u{1}') || path.starts_with('\u{2}') || !path.is_empty() {
        Some(SupBook::External { path, sheets })
    } else {
        Some(SupBook::Other)
    }
}

fn parse_name(data: &[u8]) -> Option<RawName> {
    let flags = u16_at(data, 0)?;
    let count = usize::from(*data.get(3)?);
    let cce = usize::from(u16_at(data, 4)?);
    let itab = u16_at(data, 8)?;
    let wide = *data.get(14)? & 1 != 0;
    let (name, used) = chars(data, 15, count, wide)?;
    let builtin = if flags & 0x0020 != 0 {
        name.chars()
            .next()
            .and_then(|code| u8::try_from(u32::from(code)).ok())
    } else {
        None
    };
    let start = 15 + used;
    let bytes = data.get(start..)?.to_vec();
    if bytes.len() < cce {
        return None;
    }
    Some(RawName {
        name,
        builtin,
        hidden: flags & 0x0001 != 0,
        function: flags & 0x0002 != 0,
        itab,
        tokens: Tokens { cce, bytes },
    })
}

fn parse_style(data: &[u8]) -> Option<RawStyle> {
    let field = u16_at(data, 0)?;
    let xf = field & 0x0FFF;
    if field & 0x8000 != 0 {
        return Some(RawStyle {
            xf,
            builtin: Some((*data.get(2)?, *data.get(3)?)),
            name: None,
        });
    }
    let (name, _) = unicode_string(data, 2)?;
    Some(RawStyle {
        xf,
        builtin: None,
        name: Some(name),
    })
}

fn scan_sheet(stream: &[u8]) -> Option<RawSheet> {
    let mut sheet = RawSheet::default();
    let mut depth = 0usize;
    for record in records(stream) {
        let data = &record.payload[..];
        let _ = record.offset;
        match record.kind {
            BOF => depth += 1,
            EOF => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    break;
                }
            },
            FORMULA if depth == 1 => {
                let row = u16_at(data, 0)?;
                let column = u16_at(data, 2)?;
                let cce = usize::from(u16_at(data, 20)?);
                let bytes = data.get(22..)?.to_vec();
                if bytes.len() >= cce {
                    sheet.formulas.insert((row, column), Tokens { cce, bytes });
                }
            },
            SHRFMLA | ARRAY if depth == 1 => {
                let first_row = u16_at(data, 0)?;
                let last_row = u16_at(data, 2)?;
                let first_column = u16::from(*data.get(4)?);
                let last_column = u16::from(*data.get(5)?);
                let (cce_at, start) = if record.kind == SHRFMLA {
                    (8, 10)
                } else {
                    (12, 14)
                };
                let cce = usize::from(u16_at(data, cce_at)?);
                let bytes = data.get(start..)?.to_vec();
                if bytes.len() < cce {
                    continue;
                }
                let group = Group {
                    first_row,
                    last_row,
                    first_column,
                    last_column,
                    tokens: Tokens { cce, bytes },
                };
                if record.kind == SHRFMLA {
                    sheet.shared.push(group);
                } else {
                    sheet.arrays.push(group);
                }
            },
            _ => {},
        }
    }
    Some(sheet)
}
