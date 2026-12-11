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

const DECL: &[u8] = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const ROOT: &[u8] =
    br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#;
const DATA: &[u8] = b"<sheetData>";
const END: &[u8] = b"</sheetData></worksheet>";

// At most seven XML events per populated scalar cell, two per row, and a
// fixed envelope. Reserve room for the empty declaration/dimension and EOF.
const MAX_RECORDS: usize = (super::model::MAX_XML_EVENTS - 16) / 9;

fn take<'a>(bytes: &mut &'a [u8], prefix: &[u8]) -> Option<()> {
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
    Integer(&'a str),
    Text(&'a str),
}

impl Scalar<'_> {
    fn stored(self, address: Address) -> Option<Stored> {
        let value = match self {
            Self::Integer(text) => Value::Number(Number::new(text).ok()?),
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
        let scalar = if take(rest, b"><v>").is_some() {
            let value = until(rest, b'<')?;
            let digits = value.strip_prefix('-').unwrap_or(value).as_bytes();
            if digits.is_empty() || digits.len() > 18 || !digits.iter().all(u8::is_ascii_digit) {
                return None;
            }
            take(rest, b"/v></c>")?;
            Scalar::Integer(value)
        } else {
            take(rest, br#" t="inlineStr"><is>"#)?;
            if take(rest, b"<t>").is_none() {
                take(rest, br#"<t xml:space="preserve">"#)?;
            }
            let value = until(rest, b'<')?;
            if value.is_empty()
                || value.len() > super::model::MAX_CELL_CHARACTERS
                || !value
                    .bytes()
                    .all(|b| b.is_ascii_alphanumeric() || b" .,-".contains(&b))
                || value.starts_with(' ')
                || value.ends_with(' ')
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
) -> Option<()> {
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
    Some(())
}

pub(crate) fn parse(xml: &[u8]) -> Option<Store> {
    let envelope = Envelope::read(xml)?;
    let mut rows = Vec::new();
    let mut cells = Vec::new();
    scan(
        &envelope,
        |at, value| {
            cells.try_reserve(1).ok()?;
            cells.push(value.stored(at)?);
            Some(())
        },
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
/// increasing index; the compact bytes outside a replaced row copy verbatim.
#[derive(Debug)]
pub(crate) struct RowIndex {
    offsets: Vec<(Row, u32)>,
    end: usize,
}

impl RowIndex {
    pub(crate) fn build(xml: &[u8]) -> Option<Self> {
        let envelope = Envelope::read(xml)?;
        let mut offsets = Vec::new();
        scan(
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
            end: envelope.start + envelope.rows.len(),
        })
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

    /// Carry offsets forward only for a single-row replacement that kept
    /// every coordinate. The caller checks the row grammar on the readback.
    pub(crate) fn replaced(&self, range: Range<usize>, length: usize) -> Option<Self> {
        let mut offsets = Vec::new();
        offsets.try_reserve_exact(self.offsets.len()).ok()?;
        offsets.extend_from_slice(&self.offsets);
        let first = offsets.partition_point(|(_, at)| (*at as usize) < range.end);
        for (_, at) in &mut offsets[first..] {
            *at = u32::try_from(*at as usize - range.len() + length).ok()?;
        }
        Some(Self {
            offsets,
            end: self.end - range.len() + length,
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
