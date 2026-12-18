//! Positions of DrawingML table cells in the semantic slide text.

use std::ops::Range;

use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::{BytesStart, Event};

use super::MAX_SEMANTIC_TEXT_OBJECTS;
use crate::{Error, Result};

/// A DrawingML table in the text returned by [a slide](super::SlidePart::text_with_tables).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TextTable {
    /// Byte range in the slide text, including any separator before the table.
    pub range: Range<usize>,
    /// Index range in the slide's explicit line breaks.
    pub line_breaks: Range<usize>,
    /// Physical rows in document order, including empty and covered cells.
    pub rows: Vec<Vec<TextCell>>,
}

/// A cell of a [slide table](TextTable). Spans belong to the top left cell.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TextCell {
    /// Byte range in the slide text, excluding the preceding cell separator.
    pub range: Range<usize>,
    /// Index range in the slide's explicit line breaks.
    pub line_breaks: Range<usize>,
    /// Height in grid rows, one for an unmerged cell.
    pub row_span: usize,
    /// Width in grid columns, one for an unmerged cell.
    pub column_span: usize,
}

impl TextCell {
    fn new(element: &BytesStart<'_>, start: usize, breaks: usize) -> Self {
        let mut cell = Self {
            range: start..start,
            line_breaks: breaks..breaks,
            row_span: 1,
            column_span: 1,
        };
        // Attribute syntax has already been checked by the semantic reader.
        for attribute in element.unchecked_attributes().flatten() {
            let Ok(raw) = std::str::from_utf8(attribute.value.as_ref()) else {
                continue;
            };
            let Ok(value) = quick_xml::escape::unescape(raw) else {
                continue;
            };
            let span = || value.trim().parse::<usize>().unwrap_or(1).max(1);
            match attribute.key.as_ref() {
                b"rowSpan" => cell.row_span = span(),
                b"gridSpan" => cell.column_span = span(),
                b"hMerge" | b"vMerge" if matches!(value.trim(), "1" | "true") => {
                    // A continuation may repeat the other axis's span.
                    cell.row_span = 0;
                    cell.column_span = 0;
                    break;
                },
                _ => {},
            }
        }
        cell
    }
}

impl TextTable {
    fn check_spans(&mut self) {
        // A span cannot manufacture a grid or obscure an occupied cell.
        // Valid spans are disjoint, so their total inspection cost is at
        // most the physical cell count, even for untrusted dimensions.
        let mut remaining = self.rows.iter().map(Vec::len).sum::<usize>();
        for r in 0..self.rows.len() {
            for c in 0..self.rows[r].len() {
                let cell = &self.rows[r][c];
                let (height, width) = (cell.row_span, cell.column_span);
                if (height, width) == (1, 1) {
                    continue;
                }
                let area = height.saturating_mul(width);
                if area > 0 && area <= remaining {
                    remaining -= area;
                    if let Some(rows) = self.rows.get(r..r + height)
                        && rows.iter().enumerate().all(|(i, row)| {
                            row.get(c + usize::from(i == 0)..c + width)
                                .is_some_and(|cells| {
                                    cells.iter().all(|cell| {
                                        cell.row_span == 0
                                            && cell.range.is_empty()
                                            && cell.line_breaks.is_empty()
                                    })
                                })
                        })
                    {
                        // Claim these continuations now. Otherwise a vertical
                        // and a horizontal span can share the same empty cell.
                        for (i, row) in self.rows[r..r + height].iter_mut().enumerate() {
                            for covered in &mut row[c + usize::from(i == 0)..c + width] {
                                covered.row_span = 1;
                                covered.column_span = 1;
                            }
                        }
                        continue;
                    }
                }
                let cell = &mut self.rows[r][c];
                cell.row_span = 1;
                cell.column_span = 1;
            }
        }
    }
}

/// A cheap superset test on the raw qualified name, so most events skip
/// namespace resolution and local-name splitting. A local name is a suffix
/// of the qualified name; testing the last byte first rejects most names
/// with one comparison.
pub(super) fn may_be_table_element(event: &Event<'_>) -> bool {
    let name = match event {
        Event::Start(e) | Event::Empty(e) => e.name().into_inner(),
        Event::End(e) => e.name().into_inner(),
        _ => return false,
    };
    match name.last() {
        Some(b'l') => name.ends_with(b"tbl"),
        Some(b'r') => name.ends_with(b"tr"),
        Some(b'c') => name.ends_with(b"tc"),
        _ => false,
    }
}

/// Optional metadata for the text reader. No second XML scan or copy of
/// the decoded text is needed. Malformed tables retain their flat text.
#[derive(Default)]
pub(super) struct Collector {
    pub(super) tables: Vec<TextTable>,
    open: Option<(usize, TextTable)>,
    objects: usize,
}

fn push<T>(values: &mut Vec<T>, value: T) -> Result<()> {
    values.try_reserve(1).map_err(|source| Error::Allocation {
        resource: "slide table positions",
        source,
    })?;
    values.push(value);
    Ok(())
}

impl Collector {
    pub(super) fn observe(
        &mut self,
        event: &Event<'_>,
        depth: usize,
        text: &str,
        breaks: usize,
    ) -> Result<()> {
        let (name, start, depth) = match event {
            Event::Start(e) | Event::Empty(e) => (e.local_name(), Some(e), depth + 1),
            Event::End(e) => (e.local_name(), None, depth),
            _ => return Ok(()),
        };
        if !matches!(name.as_ref(), b"tbl" | b"tr" | b"tc") {
            return Ok(());
        }
        // Empty cells and rows do not consume the text reader's object
        // budget. Cap position tracking separately and keep the flat text
        // if the table is too large to describe.
        if start.is_some() {
            if self.objects == MAX_SEMANTIC_TEXT_OBJECTS {
                self.open = None;
                return Ok(());
            }
            self.objects += 1;
        }
        let end = text.len();
        if name.as_ref() == b"tbl" {
            if start.is_some() {
                if self.open.take().is_none() && !matches!(event, Event::Empty(_)) {
                    self.open = Some((
                        depth,
                        TextTable {
                            range: end..end,
                            line_breaks: breaks..breaks,
                            rows: Vec::new(),
                        },
                    ));
                }
            } else if let Some((level, mut table)) = self.open.take()
                && level == depth
                && table.range.end == end
                && table.line_breaks.end == breaks
                && table.rows.iter().any(|row| !row.is_empty())
                && table
                    .rows
                    .len()
                    .saturating_mul(table.rows.iter().map(Vec::len).max().unwrap_or(0))
                    <= MAX_SEMANTIC_TEXT_OBJECTS
            {
                table.check_spans();
                push(&mut self.tables, table)?;
            }
            return Ok(());
        }
        let Some((level, table)) = &mut self.open else {
            return Ok(());
        };
        match (name.as_ref(), start) {
            (b"tr", Some(_)) if depth == *level + 1 => push(&mut table.rows, Vec::new())?,
            (b"tc", Some(element)) if depth == *level + 2 => {
                if let Some(row) = table.rows.last_mut()
                    && table.range.end == end
                    && table.line_breaks.end == breaks
                {
                    push(row, TextCell::new(element, end, breaks))?;
                } else {
                    self.open = None;
                }
            },
            (b"tc", None) if depth == *level + 2 => {
                if let Some(cell) = table.rows.last_mut().and_then(|row| row.last_mut()) {
                    if cell.range.start > 0 && text[cell.range.start..].starts_with('\n') {
                        cell.range.start += 1;
                    }
                    cell.range.end = end;
                    cell.line_breaks.end = breaks;
                    table.range.end = end;
                    table.line_breaks.end = breaks;
                }
            },
            _ => {},
        }
        Ok(())
    }
}
