//! Compact, explicitly addressed rows containing only independent scalar cells.
//!
//! Admission matches the complete envelope and every byte of every row. A
//! namespace change, implicit coordinate, unrecognized attribute, entity,
//! shared formula or unsupported worksheet feature leaves the ordinary codec in
//! charge. Only reads admit plain formulas with numeric caches. The row
//! index for edits continues to require independent cells.

use crate::cell::{Cell, Number, Store, Stored, Text, Value};
use crate::{Outline, row};
use litchi_sheet::{Cell as Address, Rect, Row};
use std::ops::Range;
use std::sync::{Arc, OnceLock};

mod metadata;
pub(crate) mod read;

const DECL: &[u8] = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const ROOT: &[u8] =
    br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#;
const DATA: &[u8] = b"<sheetData>";
const END: &[u8] = b"</sheetData></worksheet>";

// Start/end worksheet and sheetData, and the reader's final EOF event.
const DOCUMENT_EVENTS: usize = 5;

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
    events: usize,
    shell: Option<Arc<metadata::Shell>>,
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
            shell: None,
            events: DOCUMENT_EVENTS
                + usize::from(xml.starts_with(DECL))
                + usize::from(dimension.is_some()),
        })
    }
}

enum Scalar<'a> {
    Empty {
        events: usize,
    },
    Number(&'a str),
    Date(&'a str),
    Formula {
        expression: &'a str,
        cached: &'a str,
    },
    Shared(usize),
    Bool(bool),
    Text(&'a str),
}

impl Scalar<'_> {
    fn stored(self, address: Address) -> Option<Stored> {
        let value = match self {
            Self::Number(text) => Value::Number(Number::new(text).ok()?),
            Self::Empty { .. } | Self::Shared(_) | Self::Date(_) | Self::Formula { .. } => {
                return None;
            },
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

fn scan_row<'a, const READ: bool>(
    rest: &mut &'a [u8],
    shell: Option<&metadata::Shell>,
    mut visit: impl FnMut(Address, Scalar<'a>, Option<u32>) -> Option<()>,
) -> Option<(Row, usize, usize)> {
    let number = if let Some(shell) = shell {
        metadata::row_header(rest, shell.descent)?
    } else {
        take(rest, br#"<row r=""#)?;
        let number = until(rest, b'"')?;
        if number.len() > 7
            || number.starts_with('0')
            || !number.as_bytes().iter().all(u8::is_ascii_digit)
        {
            return None;
        }
        // Spans are advisory. Only skip literal digit ranges on reads.
        if READ && take(rest, br#" spans=""#).is_some() {
            let spans = until(rest, b'"')?;
            if !spans.bytes().all(|b| b.is_ascii_digit() || b == b':') {
                return None;
            }
        }
        take(rest, b">")?;
        number.parse::<u32>().ok()?
    };
    let row = Row::new(number.checked_sub(1)?).ok()?;
    let mut previous = None;
    let mut cells = 0;
    let mut events = 2;
    while take(rest, b"<c ").is_some() {
        let mut reference = None;
        let mut style = None;
        let mut kind = None;
        loop {
            if reference.is_none() && take(rest, br#"r=""#).is_some() {
                reference = Some(until(rest, b'"')?);
            } else if style.is_none() && take(rest, br#"s=""#).is_some() {
                let digits = until(rest, b'"')?;
                if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
                    return None;
                }
                style = Some(
                    digits
                        .parse::<u32>()
                        .ok()
                        .filter(|i| *i <= super::model::MAX_CELL_STYLE)?,
                );
            } else if kind.is_none() && take(rest, br#"t=""#).is_some() {
                kind = Some(until(rest, b'"')?);
            } else {
                return None;
            }
            if take(rest, b" ").is_none() {
                break;
            }
        }
        let reference = reference?;
        if reference.len() > 10 || !reference.as_bytes().first()?.is_ascii_uppercase() {
            return None;
        }
        let (r, c) = super::parse_a1(reference).ok()?;
        let address = Address::at(r - 1, c - 1).ok()?;
        if address.row() != row || previous.is_some_and(|last| c <= last) {
            return None;
        }
        previous = Some(c);
        let scalar = if matches!(kind, None | Some("n"))
            && (rest.starts_with(b"><v>") || (READ && rest.starts_with(b"><f>")))
        {
            let expression = if READ && take(rest, b"><f>").is_some() {
                let expression = until(rest, b'<')?;
                if expression.is_empty()
                    || expression.len() > super::model::MAX_FORMULA_CHARACTERS
                    || expression.trim_start().starts_with('=')
                    || !expression
                        .bytes()
                        .all(|b| (b' '..=b'~').contains(&b) && !matches!(b, b'&' | b'>'))
                {
                    return None;
                }
                take(rest, b"/f><v>")?;
                Some(expression)
            } else {
                take(rest, b"><v>")?;
                None
            };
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
            match expression {
                Some(expression) => Scalar::Formula {
                    expression,
                    cached: value,
                },
                None => Scalar::Number(value),
            }
        } else if READ && kind == Some("d") && take(rest, b"><v>").is_some() {
            let date = until(rest, b'<')?;
            if date.len() > super::model::MAX_CELL_CHARACTERS
                || !date
                    .bytes()
                    .all(|b| b.is_ascii_digit() || b"+-.:TZ".contains(&b))
            {
                return None;
            }
            take(rest, b"/v></c>")?;
            Scalar::Date(date)
        } else if kind == Some("s") && take(rest, b"><v>").is_some() {
            let value = until(rest, b'<')?;
            if value.is_empty()
                || value.len() > super::model::MAX_CELL_CHARACTERS
                || !value.as_bytes().iter().all(u8::is_ascii_digit)
            {
                return None;
            }
            let index = value.parse::<usize>().ok()?;
            take(rest, b"/v></c>")?;
            Scalar::Shared(index)
        } else if kind == Some("b") && take(rest, b"><v>").is_some() {
            let value = match until(rest, b'<')? {
                "1" => true,
                "0" => false,
                _ => return None,
            };
            take(rest, b"/v></c>")?;
            Scalar::Bool(value)
        } else if kind.is_none() && take(rest, b"/>").is_some() {
            Scalar::Empty { events: 1 }
        } else if kind.is_none() && take(rest, b"></c>").is_some() {
            Scalar::Empty { events: 2 }
        } else {
            if kind != Some("inlineStr") {
                return None;
            }
            take(rest, b"><is>")?;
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
                    || matches!(ch, '&' | '<' | '>' | '\u{fffe}' | '\u{ffff}') || (!READ && ch == '_'))
                || (READ && value.contains("_x"))
            {
                return None;
            }
            take(rest, b"/t></is></c>")?;
            Scalar::Text(value)
        };
        events += match scalar {
            Scalar::Empty { events } => events,
            Scalar::Formula { .. } => 8, // c, f, text, /f, v, text, /v, /c
            Scalar::Text(_) => 7,        // c, is, t, text, /t, /is, /c
            Scalar::Number(_) | Scalar::Date(_) | Scalar::Bool(_) | Scalar::Shared(_) => 5, // c, v, text, /v, /c
        };
        visit(address, scalar, style)?;
        cells += 1;
    }
    take(rest, b"</row>")?;
    Some((row, cells, events))
}

fn scan<'a, const READ: bool>(
    envelope: &Envelope<'a>,
    mut visit_cell: impl FnMut(Address, Scalar<'a>, Option<u32>) -> Option<()>,
    mut visit_row: impl FnMut(Row, usize, usize) -> Option<()>,
) -> Option<(usize, usize)> {
    let mut rest = envelope.rows;
    let mut previous = None;
    let mut events = envelope.events;
    let mut cells = 0;
    while !rest.is_empty() {
        let offset = envelope.start + envelope.rows.len() - rest.len();
        let (row, len, row_events) =
            scan_row::<READ>(&mut rest, envelope.shell.as_deref(), |at, value, style| {
                if envelope.dimension.is_some_and(|rect| !rect.contains(at)) {
                    return None;
                }
                visit_cell(at, value, style)
            })?;
        if previous.is_some_and(|last| row <= last) {
            return None;
        }
        previous = Some(row);
        cells += len;
        events += row_events;
        if events > super::model::MAX_XML_EVENTS {
            return None;
        }
        visit_row(row, offset, row_events)?;
    }
    Some((cells, events))
}

pub(crate) fn parse(xml: &[u8]) -> Option<Store> {
    let envelope = Envelope::read(xml)?;
    let mut rows = Vec::new();
    // Count only admitted records before allocating the large cell array.
    // Geometric growth otherwise pins spare capacity alongside earlier
    // sheets' cached grids while reading a workbook.
    let (count, _) = scan::<false>(
        &envelope,
        |_, value, style| {
            (style.is_none() && !matches!(value, Scalar::Shared(_) | Scalar::Empty { .. }))
                .then_some(())
        },
        |row, _, _| {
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
    scan::<false>(
        &envelope,
        |at, value, _| {
            cells.push(value.stored(at)?);
            Some(())
        },
        |_, _, _| Some(()),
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
    offsets: Vec<IndexedRow>,
    shell: Option<Arc<metadata::Shell>>,
    events: usize,
    end: usize,
    cells: usize,
    pub(crate) shared_references: usize,
    max_style: Option<u32>,
    row: OnceLock<(Row, Store)>,
}

#[derive(Debug, Clone, Copy)]
struct IndexedRow {
    row: Row,
    start: u32,
    events: usize,
}

pub(crate) struct RowReplacement {
    pub(crate) span: Range<usize>,
    pub(crate) bytes: Vec<u8>,
    pub(crate) events: usize,
    pub(crate) shared_delta: isize,
}

impl RowIndex {
    #[cfg(test)]
    pub(crate) fn build(xml: &[u8]) -> Option<Self> {
        Self::build_checked(xml, |_, style| style.is_none())
    }

    pub(crate) fn build_checked(
        xml: &[u8],
        valid_dependencies: impl FnOnce(Option<usize>, Option<u32>) -> bool,
    ) -> Option<Self> {
        let (index, maximum) = Envelope::read(xml)
            .and_then(|envelope| Self::build_with(xml, envelope))
            .or_else(|| Self::build_with(xml, metadata::envelope(xml)?))?;
        valid_dependencies(maximum, index.max_style).then_some(index)
    }

    fn build_with(xml: &[u8], envelope: Envelope<'_>) -> Option<(Self, Option<usize>)> {
        let mut shared_references = 0;
        let mut max_shared_index = None;
        let mut max_style = None;
        let mut headers = Vec::new();
        let mut offsets = Vec::new();
        let (cells, events) = scan::<false>(
            &envelope,
            |_, value, style| {
                max_style = std::cmp::max(max_style, style);
                if let Scalar::Shared(index) = value {
                    shared_references += 1;
                    max_shared_index =
                        Some(max_shared_index.map_or(index, |old: usize| old.max(index)));
                }
                Some(())
            },
            |row, start, events| {
                if envelope.shell.is_some() {
                    let tag_end = start + memchr::memchr(b'>', &xml[start..])? + 1;
                    headers.extend_from_slice(&xml[start..tag_end]);
                    headers.extend_from_slice(b"</row>");
                }
                offsets.try_reserve(1).ok()?;
                offsets.push(IndexedRow {
                    row,
                    start: u32::try_from(start).ok()?,
                    events,
                });
                Some(())
            },
        )?;
        if envelope.shell.is_some() {
            let document = [
                &xml[..envelope.start],
                &headers,
                &xml[envelope.start + envelope.rows.len()..],
            ]
            .concat();
            let header = super::parse_refusing_repairs(&document, || Ok(None)).ok()?;
            max_style = max_style
                .max(
                    header
                        .row_entries()
                        .iter()
                        .filter_map(|r| r.properties.style)
                        .max(),
                )
                .max(
                    header
                        .column_entries()
                        .iter()
                        .filter_map(|c| c.properties.style)
                        .max(),
                );
            super::edit::validate_scalar_layout(&document).ok()?;
        }
        Some((
            Self {
                shell: envelope.shell,
                offsets,
                cells,
                shared_references,
                max_style,
                events,
                end: envelope.start + envelope.rows.len(),
                row: OnceLock::new(),
            },
            max_shared_index,
        ))
    }

    pub(crate) fn cells(&self) -> usize {
        self.cells
    }

    pub(crate) fn range(&self, row: Row) -> Option<Range<usize>> {
        if self.shell.as_ref().is_some_and(|shell| {
            shell
                .merges
                .iter()
                .any(|range| range.start().row() <= row && row.get() < range.end().0)
        }) {
            return None;
        }
        let pos = self
            .offsets
            .binary_search_by_key(&row, |entry| entry.row)
            .ok()?;
        let start = self.offsets[pos].start as usize;
        let end = self
            .offsets
            .get(pos + 1)
            .map_or(self.end, |next| next.start as usize);
        Some(start..end)
    }

    /// A direct read may pin one bounded row of this immutable part.
    pub(crate) fn row_store<'a>(
        &self,
        xml: &[u8],
        row: Row,
        maximum: usize,
        strings: impl FnOnce() -> crate::Result<Option<&'a [Text]>>,
    ) -> Option<&Store> {
        if self.row.get().is_none() {
            let store = self.read_row(xml, row, maximum, strings)?;
            let _ = self.row.set((row, store));
        }
        let (cached, store) = self.row.get()?;
        (*cached == row).then_some(store)
    }

    /// Read an independently validated row without pinning any additional
    /// state in the immutable worksheet.
    pub(crate) fn read_row<'a>(
        &self,
        xml: &[u8],
        row: Row,
        maximum: usize,
        strings: impl FnOnce() -> crate::Result<Option<&'a [Text]>>,
    ) -> Option<Store> {
        let range = self.range(row)?;
        if range.len() > maximum {
            return None;
        }
        self.parse_row(xml.get(range)?, strings)
    }

    /// Translate row offsets across ordered, nonoverlapping replacements.
    pub(crate) fn replaced(&self, replacements: &[RowReplacement]) -> Option<Self> {
        let mut offsets = Vec::new();
        offsets.try_reserve_exact(self.offsets.len()).ok()?;
        let mut pending = replacements.iter().peekable();
        let (mut removed, mut added) = self
            .shell
            .as_ref()
            .map_or((0, 0), |s| (self.start(), s.prefix.len()));
        let mut total_events = self.events;
        let mut shared_references = self.shared_references;
        if let Some(shell) = &self.shell {
            total_events = self.offsets.iter().map(|r| r.events).sum::<usize>() + shell.events;
        }
        for row in &self.offsets {
            let start = row.start as usize;
            let translated = u32::try_from(start - removed + added).ok()?;
            let events = if let Some(replacement) = pending.next_if(|r| r.span.start == start) {
                removed += replacement.span.len();
                added += replacement.bytes.len();
                total_events = total_events - row.events + replacement.events;
                shared_references =
                    shared_references.checked_add_signed(replacement.shared_delta)?;
                replacement.events
            } else {
                row.events
            };
            offsets.push(IndexedRow {
                row: row.row,
                start: translated,
                events,
            });
        }
        if pending.next().is_some() || total_events > super::model::MAX_XML_EVENTS {
            return None;
        }
        Some(Self {
            offsets,
            end: self.end - removed + added,
            cells: self.cells,
            shared_references,
            max_style: self.max_style,
            shell: self.shell.clone(),
            events: total_events,
            row: OnceLock::new(),
        })
    }

    fn start(&self) -> usize {
        self.offsets
            .first()
            .map_or(self.end, |row| row.start as usize)
    }

    pub(crate) fn publication_bounds<'a>(
        &'a self,
        xml: &'a [u8],
    ) -> (&'a [u8], Range<usize>, &'a [u8]) {
        let range = self.start()..self.end;
        if let Some(shell) = &self.shell {
            (&shell.prefix, range, &shell.suffix)
        } else {
            (&xml[..range.start], range.clone(), &xml[range.end..])
        }
    }

    pub(crate) fn fragment(&self, row: &[u8]) -> Vec<u8> {
        if let Some(shell) = &self.shell {
            [shell.root.as_slice(), DATA, row, END].concat()
        } else {
            Self::row_document(row)
        }
    }

    fn parse_row<'a>(
        &self,
        row: &[u8],
        strings: impl FnOnce() -> crate::Result<Option<&'a [Text]>>,
    ) -> Option<Store> {
        let doc = self.fragment(row);
        if self.shell.is_none()
            && self.shared_references == 0
            && self.max_style.is_none()
            && let Some(store) = parse(&doc)
        {
            return Some(store);
        }
        super::parse_refusing_repairs(&doc, strings).ok()
    }

    pub(crate) fn replacement_events(&self, mut bytes: &[u8], expected: Row) -> Option<usize> {
        let (row, _, events) =
            scan_row::<false>(&mut bytes, self.shell.as_deref(), |_, _, _| Some(()))?;
        (row == expected && bytes.is_empty()).then_some(events)
    }

    pub(crate) fn row_document(row: &[u8]) -> Vec<u8> {
        [ROOT, DATA, row, END].concat()
    }

    pub(crate) fn row_bytes<'a>(&self, xml: &'a [u8]) -> Option<&'a [u8]> {
        xml.strip_prefix(self.shell.as_ref().map_or(ROOT, |s| s.root.as_slice()))?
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
    fn row_replacements_respect_the_complete_document_event_limit() {
        let mut body = Vec::new();
        // A numeric cell has five events. Rows supply two more.
        for row in 1..=142_856 {
            use std::io::Write;
            write!(body, r#"<row r="{row}"><c r="A{row}"><v>1</v></c></row>"#).unwrap();
        }
        let index = RowIndex::build(&RowIndex::row_document(&body)).unwrap();
        assert_eq!(index.events, 999_997);
        let replace = |index: &RowIndex, n| RowReplacement {
            shared_delta: 0,
            span: index.range(Row::new(n).unwrap()).unwrap(),
            bytes: format!(
                r#"<row r="{}"><c r="A{}" t="inlineStr"><is><t>x</t></is></c></row>"#,
                n + 1,
                n + 1
            )
            .into_bytes(),
            events: 9,
        };
        let first = index.replaced(&[replace(&index, 0)]).unwrap();
        assert_eq!(first.events, 999_999);
        assert!(first.replaced(&[replace(&first, 1)]).is_none());
    }

    #[test]
    fn oversized_zero_padded_shared_reference_declines_indexing() {
        let value = "0".repeat(super::super::model::MAX_CELL_CHARACTERS + 1);
        let row = format!(r#"<row r="1"><c r="A1" t="s"><v>{value}</v></c></row>"#);
        assert!(RowIndex::build(&RowIndex::row_document(row.as_bytes())).is_none());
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
