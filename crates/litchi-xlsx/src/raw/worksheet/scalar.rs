//! Compact, explicitly addressed rows containing only independent scalar cells.
//!
//! Admission matches the complete envelope and every byte of every row. A
//! namespace change, implicit coordinate, extra attribute, entity, style,
//! formula, merge or trailing worksheet feature leaves the ordinary codec in
//! charge. This makes a row a self-contained parse and edit unit.

use crate::cell::{Cell, Number, Store, Stored, Value};
use crate::{Outline, row};
use litchi_sheet::{Cell as Address, Rect, Row};
use std::ops::Range;
use std::sync::OnceLock;

const DECL: &[u8] = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const ROOT: &[u8] =
    br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#;
const DATA: &[u8] = b"<sheetData>";
const END: &[u8] = b"</sheetData></worksheet>";

// At most seven XML events per populated scalar cell, two per row, and a
// fixed envelope. Reserve room for the empty declaration/dimension and EOF.
const MAX_RECORDS: usize = (super::model::MAX_XML_EVENTS - 16) / 9;

fn take(bytes: &mut &[u8], prefix: &[u8]) -> Option<()> {
    *bytes = bytes.strip_prefix(prefix)?;
    Some(())
}

fn until<'a>(bytes: &mut &'a [u8], delimiter: u8) -> Option<&'a str> {
    let at = memchr::memchr(delimiter, bytes)?;
    let (value, rest) = bytes.split_at(at);
    *bytes = &rest[1..];
    std::str::from_utf8(value).ok()
}

struct Envelope<'a> {
    rows: &'a [u8],
    dimension: Option<Rect>,
    start: usize,
}

impl<'a> Envelope<'a> {
    fn read(xml: &'a [u8]) -> Option<Self> {
        if xml.len() > crate::raw::web::MAX_XML_BYTES {
            return None;
        }
        let mut rest = xml.strip_prefix(DECL).unwrap_or(xml).strip_prefix(ROOT)?;
        let dimension = if take(&mut rest, br#"<dimension ref=""#).is_some() {
            let reference = until(&mut rest, b'"')?;
            take(&mut rest, b"/>")?;
            if reference.len() > 21
                || !reference
                    .bytes()
                    .all(|byte| byte.is_ascii_uppercase() || byte.is_ascii_digit() || byte == b':')
            {
                return None;
            }
            Some(Rect::from_a1(reference).ok()?)
        } else {
            None
        };
        take(&mut rest, DATA)?;
        Some(Self {
            start: xml.len() - rest.len(),
            rows: rest.strip_suffix(END)?,
            dimension,
        })
    }
}

enum Scalar<'a> {
    Number(&'a str),
    Bool(bool),
    Text(&'a str),
}

impl Scalar<'_> {
    fn stored(self, address: Address) -> Option<Stored> {
        let value = match self {
            Self::Number(text) => Value::Number(Number::new(text).ok()?),
            Self::Bool(value) => Value::Bool(value),
            Self::Text(text) => Value::text(text),
        };
        Some(Stored {
            address,
            cell: Cell::Value(value),
            style: None,
            shared_string: None,
            inline_rich: false,
            formula_range: None,
            shared_formula: None,
            cell_metadata: None,
            value_metadata: None,
        })
    }
}

fn scan_row(
    rest: &mut &[u8],
    mut visit: impl FnMut(Address, Scalar<'_>) -> Option<()>,
) -> Option<(Row, usize)> {
    take(rest, br#"<row r=""#)?;
    let number = until(rest, b'"')?;
    if number.len() > 7
        || number.starts_with('0')
        || !number.as_bytes().iter().all(u8::is_ascii_digit)
    {
        return None;
    }
    let row = Row::new(number.parse::<u32>().ok()?.checked_sub(1)?).ok()?;
    take(rest, b">")?;
    let mut previous = None;
    let mut cells = 0;
    while take(rest, br#"<c r=""#).is_some() {
        let reference = until(rest, b'"')?;
        if reference.len() > 10 || !reference.as_bytes().first()?.is_ascii_uppercase() {
            return None;
        }
        let (r, c) = super::parse_a1(reference).ok()?;
        let address = Address::at(r - 1, c - 1).ok()?;
        if address.row() != row || previous.is_some_and(|last| c <= last) {
            return None;
        }
        previous = Some(c);
        let scalar = if take(rest, b"><v>").is_some() || take(rest, br#" t="n"><v>"#).is_some() {
            let value = until(rest, b'<')?;
            if value.len() > super::model::MAX_CELL_CHARACTERS
                || !value
                    .bytes()
                    .all(|b| b.is_ascii_digit() || b"+-.Ee".contains(&b))
                || Number::validate_lexical(value).is_err()
            {
                return None;
            }
            take(rest, b"/v></c>")?;
            Scalar::Number(value)
        } else if take(rest, br#" t="b"><v>"#).is_some() {
            let value = match until(rest, b'<')? {
                "1" => true,
                "0" => false,
                _ => return None,
            };
            take(rest, b"/v></c>")?;
            Scalar::Bool(value)
        } else {
            take(rest, br#" t="inlineStr"><is>"#)?;
            if take(rest, b"<t>").is_none() {
                take(rest, br#"<t xml:space="preserve">"#)?;
            }
            let value = until(rest, b'<')?;
            if value.is_empty()
                || value.len() > super::model::MAX_CELL_CHARACTERS
                || value.trim() != value
                // References and SpreadsheetML escapes require a separate
                // decoding pass. The narrow grammar accepts literal XML text.
                || value.chars().any(|ch| ch.is_control()
                    || matches!(ch, '&' | '<' | '>' | '_' | '\u{fffe}' | '\u{ffff}'))
            {
                return None;
            }
            take(rest, b"/t></is></c>")?;
            Scalar::Text(value)
        };
        visit(address, scalar)?;
        cells += 1;
    }
    take(rest, b"</row>")?;
    Some((row, cells))
}

fn scan(
    envelope: &Envelope<'_>,
    mut visit_cell: impl FnMut(Address, Scalar<'_>) -> Option<()>,
    mut visit_row: impl FnMut(Row, usize) -> Option<()>,
) -> Option<usize> {
    let mut rest = envelope.rows;
    let mut previous = None;
    let mut rows = 0;
    let mut cells = 0;
    while !rest.is_empty() {
        let offset = envelope.start + envelope.rows.len() - rest.len();
        let (row, len) = scan_row(&mut rest, |at, value| {
            if envelope.dimension.is_some_and(|rect| !rect.contains(at)) {
                return None;
            }
            visit_cell(at, value)
        })?;
        if previous.is_some_and(|last| row <= last) {
            return None;
        }
        previous = Some(row);
        cells += len;
        rows += 1;
        if rows > MAX_RECORDS || cells > MAX_RECORDS {
            return None;
        }
        visit_row(row, offset)?;
    }
    Some(cells)
}

pub(crate) fn parse(xml: &[u8]) -> Option<Store> {
    let envelope = Envelope::read(xml)?;
    let mut rows = Vec::new();
    // Count only admitted records before allocating the large cell array.
    // Geometric growth otherwise pins spare capacity alongside earlier
    // sheets' cached grids while reading a workbook.
    let count = scan(
        &envelope,
        |_, _| Some(()),
        |row, _| {
            rows.try_reserve(1).ok()?;
            rows.push(row::Stored::new(
                row,
                row::Properties {
                    height: None,
                    descent: None,
                    style: None,
                    outline: Outline::NONE,
                    flags: row::Flags::empty(),
                },
            ));
            Some(())
        },
    )?;
    let mut cells = Vec::new();
    cells.try_reserve_exact(count).ok()?;
    scan(
        &envelope,
        |at, value| {
            cells.push(value.stored(at)?);
            Some(())
        },
        |_, _| Some(()),
    )?;
    Store::from_unsorted(
        cells,
        rows,
        Box::new([]),
        None,
        Vec::new(),
        envelope.dimension,
    )
    .ok()
}

/// Offsets in one immutable worksheet part. Every row has an explicit,
/// increasing index. Replacing a row preserves the surrounding bytes.
#[derive(Debug)]
pub(crate) struct RowIndex {
    offsets: Vec<(Row, u32)>,
    end: usize,
    cells: usize,
    row: OnceLock<(Row, Store)>,
}

impl RowIndex {
    pub(crate) fn build(xml: &[u8]) -> Option<Self> {
        let envelope = Envelope::read(xml)?;
        let mut offsets = Vec::new();
        let cells = scan(
            &envelope,
            |_, _| Some(()),
            |row, start| {
                offsets.try_reserve(1).ok()?;
                offsets.push((row, u32::try_from(start).ok()?));
                Some(())
            },
        )?;
        Some(Self {
            offsets,
            cells,
            end: envelope.start + envelope.rows.len(),
            row: OnceLock::new(),
        })
    }

    pub(crate) fn cells(&self) -> usize {
        self.cells
    }

    pub(crate) fn range(&self, row: Row) -> Option<Range<usize>> {
        let pos = self
            .offsets
            .binary_search_by_key(&row, |(row, _)| *row)
            .ok()?;
        let start = self.offsets[pos].1 as usize;
        let end = self
            .offsets
            .get(pos + 1)
            .map_or(self.end, |(_, next)| *next as usize);
        Some(start..end)
    }

    /// A direct read may pin one bounded row of this immutable part.
    pub(crate) fn row_store(&self, xml: &[u8], row: Row, maximum: usize) -> Option<&Store> {
        if self.row.get().is_none() {
            let range = self.range(row)?;
            if range.len() > maximum {
                return None;
            }
            let store = parse(&Self::row_document(xml.get(range)?))?;
            let _ = self.row.set((row, store));
        }
        let (cached, store) = self.row.get()?;
        (*cached == row).then_some(store)
    }

    /// Translate row offsets across ordered, nonoverlapping replacements.
    pub(crate) fn replaced(&self, replacements: &[(Range<usize>, Vec<u8>)]) -> Option<Self> {
        let mut offsets = Vec::new();
        offsets.try_reserve_exact(self.offsets.len()).ok()?;
        let mut changed = replacements.iter().peekable();
        let mut removed = 0;
        let mut added = 0;
        for &(row, start) in &self.offsets {
            while let Some((span, bytes)) = changed.next_if(|(span, _)| span.end <= start as usize)
            {
                removed += span.len();
                added += bytes.len();
            }
            let new_start = start as usize - removed + added;
            offsets.push((row, u32::try_from(new_start).ok()?));
        }
        for (span, bytes) in changed {
            removed += span.len();
            added += bytes.len();
        }
        Some(Self {
            offsets,
            end: self.end - removed + added,
            cells: self.cells,
            row: OnceLock::new(),
        })
    }

    pub(crate) fn row_document(row: &[u8]) -> Vec<u8> {
        [ROOT, DATA, row, END].concat()
    }

    pub(crate) fn row_bytes(xml: &[u8]) -> Option<&[u8]> {
        xml.strip_prefix(ROOT)?
            .strip_prefix(DATA)?
            .strip_suffix(END)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn admitted_rows_match_the_namespace_aware_reader() {
        for decl in [b"".as_slice(), DECL] {
            for dimension in [b"".as_slice(), br#"<dimension ref="A1:Z20"/>"#] {
                let rows = br#"<row r="3"><c r="A3"><v>-012</v></c><c r="B3" t="n"><v>-2.5E+3</v></c><c r="C3" t="b"><v>1</v></c><c r="Z3" t="inlineStr"><is><t>cell text (10%)</t></is></c></row><row r="20"><c r="C20" t="inlineStr"><is><t xml:space="preserve">42</t></is></c></row>"#;
                let xml = [decl, ROOT, dimension, DATA, rows, END].concat();
                let fast = parse(&xml).unwrap();
                let reference = super::super::parse_refusing_repairs(&xml, || Ok(None)).unwrap();
                assert_eq!(format!("{fast:?}"), format!("{reference:?}"));
                let index = RowIndex::build(&xml).unwrap();
                assert_eq!(
                    &xml[index.range(Row::new(19).unwrap()).unwrap()],
                    &rows[rows
                        .windows(br#"<row r="20""#.len())
                        .position(|s| s == br#"<row r="20""#)
                        .unwrap()..]
                );
            }
        }
    }

    #[test]
    fn unsupported_content_cannot_supply_row_offsets() {
        for body in [
            r#"<row r="2"><c r="A3"><v>2</v></c></row>"#,
            r#"<row r="2"><c r="A2"><v>2</v></c><c r="A2"><v>3</v></c></row>"#,
            r#"<row r="2"></row><row r="1"></row>"#,
            r#"<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>"#,
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t>_x0041_</t></is></c></row>"#,
            r#"<row r="1"><c xmlns="other" r="A1"><v>2</v></c></row>"#,
            r#"<row r="1"><c r="A1" s="1"><v>2</v></c></row>"#,
        ] {
            assert!(
                RowIndex::build(&RowIndex::row_document(body.as_bytes())).is_none(),
                "{body}"
            );
        }
        let xml = [
            ROOT,
            DATA,
            b"</sheetData><sheetProtection sheet=\"1\"/></worksheet>",
        ]
        .concat();
        assert!(RowIndex::build(&xml).is_none());
    }
}
