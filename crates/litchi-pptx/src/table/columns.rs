//! Lexical table-column and table-row edits of a slide graphic frame.
//!
//! A column is one `a:gridCol` of the table's `a:tblGrid` and the cell at
//! its position in every `a:tr`; a row is one `a:tr`. The editor rewrites
//! only the bytes of the column or row it changes (the `w` attribute, an
//! inserted or removed `a:gridCol` and its row cells, an inserted or removed
//! `a:tr`), the merge attributes of the cells a merge moves to, and the
//! frame's `p:xfrm/a:ext` `cx` or `cy`, which it keeps equal to the sum of
//! the column widths or row heights (OfficeCLI's frame sync).
//!
//! Every row holds one `a:tc` per grid column, merged ones included
//! (`gridSpan` on a merge's first cell, `hMerge` on the cells it covers to
//! the right, `rowSpan` and `vMerge` likewise downwards), so a cell's grid
//! column is its position in its row. Merges stay consistent where that is
//! safe:
//!
//! - a column is inserted at a boundary no horizontal merge crosses;
//! - removing a column shrinks the horizontal merges it is part of (the
//!   merge's next cell becomes its first when the first goes); cells that
//!   take part in a merge spanning both rows and columns are refused;
//! - a row is inserted at a boundary no vertical merge crosses;
//! - removing a row shrinks the vertical merges it is part of the same way.
//!
//! Tables whose rows do not hold one cell per grid column are refused for
//! every structural edit.

use std::ops::Range;

use crate::namespace::NsReader;
use litchi_core::xml::ReaderOrigin;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};

use super::GridNode;
use crate::{Error, Result};

const DML: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DML: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";
const PML: &[u8] = b"http://schemas.openxmlformats.org/presentationml/2006/main";
const STRICT_PML: &[u8] = b"http://purl.oclc.org/ooxml/presentationml/main";
const MAX_DEPTH: usize = 256;

/// The largest column width written, the `ST_PositiveCoordinate` bound.
pub(crate) const MAX_COLUMN_WIDTH: i64 = 27_273_042_316_900;

/// One column change.
#[derive(Debug, Clone, Copy)]
pub(crate) enum Change<'a> {
    /// Set the width of the column at a zero-based position.
    Width {
        column: usize,
        width: i64,
    },
    Widths(&'a [i64]),
    UniformRowHeight(i64),
    /// Insert a column before a zero-based position (the column count
    /// appends), with a width (`None`: the average of the existing columns,
    /// else one inch) and seed text for every new cell.
    Insert {
        position: usize,
        width: Option<i64>,
        text: &'a str,
    },
    /// Remove the column at a zero-based position.
    Remove {
        column: usize,
    },
    /// Insert a row before a zero-based position (the row count appends),
    /// with a height (`None`: the first row's, else 370,840 EMU) and seed
    /// text for its cells, by column (missing columns are empty).
    InsertRow {
        position: usize,
        height: Option<i64>,
        texts: &'a [&'a str],
    },
    /// Remove the row at a zero-based position.
    RemoveRow {
        row: usize,
    },
    /// Set the height of the row at a zero-based position.
    RowHeight {
        row: usize,
        height: i64,
    },
}

impl Change<'_> {
    pub(crate) fn height_only(self) -> bool {
        matches!(self, Self::UniformRowHeight(_) | Self::RowHeight { .. })
    }
}

fn invalid(message: &str) -> Error {
    Error::Invalid(format!("table column edit: {message}"))
}

/// One `a:tc` of a row: its element span, start-tag span and merge
/// attributes.
#[derive(Clone)]
struct CellInfo {
    span: Range<usize>,
    tag: Range<usize>,
    grid_span: u32,
    row_span: u32,
    h_merge: bool,
    v_merge: bool,
}

impl CellInfo {
    /// Whether the cell is a horizontal merge's first or covered cell.
    const fn horizontal(&self) -> bool {
        self.grid_span > 1 || self.h_merge
    }

    /// Whether the cell is a vertical merge's first or covered cell.
    const fn vertical(&self) -> bool {
        self.row_span > 1 || self.v_merge
    }
}

/// Keep the source byte range for splicing and the decoded EMU value for
/// comparison. A bad dimension is reported when that axis is requested.
struct Dimension {
    span: Range<usize>,
    value: Option<i64>,
    physical: bool,
}
fn frame_total(values: &[i64], operation: &'static str) -> Result<i64> {
    let total: i128 = values.iter().copied().map(i128::from).sum();
    if !(0..=i128::from(MAX_COLUMN_WIDTH)).contains(&total) {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::InvalidValue,
            operation,
            "the requested dimensions exceed the DrawingML frame extent",
        ));
    }
    Ok(total as i64)
}

impl Dimension {
    fn read(
        tag: &quick_xml::events::BytesStart<'_>,
        raw: &[u8],
        start: usize,
        name: &[u8],
    ) -> Result<Option<Self>> {
        let Some(decoded) =
            litchi_ooxml_common::xml::unqualified_attribute_value(tag, name, tag.decoder())?
        else {
            return Ok(None);
        };
        let value = crate::shape::transform_coordinate(name, &decoded).ok();
        let relative =
            attribute_value(raw, name).ok_or_else(|| invalid("missing coordinate value span"))?;
        Ok(Some(Self {
            span: start + relative.start..start + relative.end,
            physical: decoded
                .trim_end()
                .ends_with(|c: char| c.is_ascii_alphabetic()),
            value,
        }))
    }
    fn emu(&self) -> Result<i64> {
        self.value
            .ok_or_else(|| invalid("invalid DrawingML table dimension"))
    }

    fn assign(
        &self,
        value: i64,
        edits: &mut Vec<(Range<usize>, Vec<u8>)>,
        measures: &mut Vec<(Range<usize>, i64)>,
    ) -> Result<()> {
        if self.emu()? != value {
            edits.push((self.span.clone(), value.to_string().into_bytes()));
        } else if self.physical {
            // Office renderers do not consistently interpret physical units in a
            // rewritten grid. Normalize assigned measures only if the grid changes.
            measures.push((self.span.clone(), value));
        }
        Ok(())
    }
}

/// The row element and opening tag, its height and its direct cells.
struct RowInfo {
    span: Range<usize>,
    tag: Range<usize>,
    height: Option<Dimension>,
    cells: Vec<CellInfo>,
}

#[derive(Default)]
struct Grid {
    /// The `a:tblGrid` element: its start-tag span and, when it is not
    /// empty, the start of its end tag.
    grid: Option<(Range<usize>, Option<usize>)>,
    /// `(element span, w value span)` of each `a:gridCol`.
    columns: Vec<(Range<usize>, Option<Dimension>)>,
    /// The table's direct rows.
    rows: Vec<RowInfo>,
    /// The start of the `a:tbl` end tag, where an appended row goes.
    table_end: Option<usize>,
    /// The frame's `p:xfrm/a:ext` `cx` value span.
    extent: Option<Dimension>,
    /// The frame's `p:xfrm/a:ext` `cy` value span.
    extent_height: Option<Dimension>,
    /// The DrawingML prefix the table spells (`a`), empty for a default
    /// namespace.
    prefix: Option<Vec<u8>>,
}

impl Grid {
    /// Whether any cell spans or continues a horizontal merge.
    fn merged(&self) -> bool {
        self.rows
            .iter()
            .any(|row| row.cells.iter().any(CellInfo::horizontal))
    }

    /// Whether any cell spans or continues a vertical merge.
    fn vertically_merged(&self) -> bool {
        self.rows
            .iter()
            .any(|row| row.cells.iter().any(CellInfo::vertical))
    }

    /// Refuse a merged table whose rows do not hold one cell per column.
    fn require_regular(&self, operation: &'static str) -> Result<()> {
        if (self.merged() || self.vertically_merged())
            && self
                .rows
                .iter()
                .any(|row| row.cells.len() != self.columns.len())
        {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                operation,
                "a merged table's rows do not hold one cell per grid column",
            ));
        }
        Ok(())
    }
}

/// Rewrite a raw start tag, setting (`Some`) or removing (`None`) unprefixed
/// attributes; every other attribute keeps its bytes, and set attributes
/// that were absent are appended.
fn set_attributes(tag: &[u8], changes: &[(&[u8], Option<String>)]) -> Vec<u8> {
    let mut out = tag.to_vec();
    // Apply from the last existing attribute to the first so earlier spans
    // stay valid.
    let mut present: Vec<(Range<usize>, Option<&String>)> = Vec::new();
    let mut appended: Vec<(&[u8], &String)> = Vec::new();
    for (name, value) in changes {
        match attribute_span(tag, name) {
            Some(span) => present.push((span, value.as_ref())),
            None => {
                if let Some(value) = value {
                    appended.push((name, value));
                }
            },
        }
    }
    litchi_core::sort::by_key(&mut present, |(span, _)| std::cmp::Reverse(span.start));
    for (span, value) in present {
        match value {
            Some(value) => {
                let name_end = tag[span.clone()]
                    .iter()
                    .position(|byte| *byte == b'=')
                    .unwrap_or(0);
                let name = tag[span.start..span.start + name_end].to_vec();
                let mut replacement = name;
                replacement.extend_from_slice(b"=\"");
                replacement.extend_from_slice(value.as_bytes());
                replacement.push(b'"');
                out.splice(span, replacement);
            },
            None => {
                // Drop the attribute with the whitespace before it.
                let mut start = span.start;
                while start > 0 && tag[start - 1].is_ascii_whitespace() {
                    start -= 1;
                }
                out.splice(start..span.end, std::iter::empty());
            },
        }
    }
    if !appended.is_empty() {
        let close = if out.ends_with(b"/>") {
            out.len() - 2
        } else {
            out.len() - 1
        };
        let mut extra = Vec::new();
        for (name, value) in appended {
            extra.push(b' ');
            extra.extend_from_slice(name);
            extra.extend_from_slice(b"=\"");
            extra.extend_from_slice(value.as_bytes());
            extra.push(b'"');
        }
        out.splice(close..close, extra);
    }
    out
}

/// The span of a whole attribute (`name="value"`) of a raw start tag.
fn attribute_span(tag: &[u8], name: &[u8]) -> Option<Range<usize>> {
    let mut at = 1;
    while at < tag.len() && !tag[at].is_ascii_whitespace() && tag[at] != b'>' && tag[at] != b'/' {
        at += 1;
    }
    loop {
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let start = at;
        while at < tag.len() && tag[at] != b'=' && !tag[at].is_ascii_whitespace() {
            if tag[at] == b'>' || tag[at] == b'/' {
                return None;
            }
            at += 1;
        }
        let key = &tag[start..at];
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        if tag.get(at) != Some(&b'=') {
            return None;
        }
        at += 1;
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let quote = *tag.get(at)?;
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        at += 1;
        while at < tag.len() && tag[at] != quote {
            at += 1;
        }
        if at >= tag.len() {
            return None;
        }
        at += 1;
        if key == name {
            return Some(start..at);
        }
    }
}

fn is_ns(namespace: &ResolveResult<'_>, wanted: [&[u8]; 2]) -> bool {
    matches!(namespace, ResolveResult::Bound(Namespace(value)) if wanted.contains(value))
}

/// The value span of attribute `name` in one raw start tag, relative to the
/// tag.
pub(crate) fn attribute_value(tag: &[u8], name: &[u8]) -> Option<Range<usize>> {
    let mut at = 1;
    while at < tag.len() && !tag[at].is_ascii_whitespace() && tag[at] != b'>' && tag[at] != b'/' {
        at += 1;
    }
    loop {
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let start = at;
        while at < tag.len() && tag[at] != b'=' && !tag[at].is_ascii_whitespace() {
            if tag[at] == b'>' || tag[at] == b'/' {
                return None;
            }
            at += 1;
        }
        let key = &tag[start..at];
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        if tag.get(at) != Some(&b'=') {
            return None;
        }
        at += 1;
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let quote = *tag.get(at)?;
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        at += 1;
        let value = at;
        while at < tag.len() && tag[at] != quote {
            at += 1;
        }
        if at >= tag.len() {
            return None;
        }
        if key == name {
            return Some(value..at);
        }
        at += 1;
    }
}

/// Each row borrows the table's bindings. Only a row that declares a
/// namespace needs its own start tag when resolving a selected cell.
pub(crate) struct CellIndex {
    pub(crate) rows: Vec<CellRow>,
    table_scope: quick_xml::name::NamespaceResolver,
}

pub(crate) struct CellRow {
    pub(crate) cells: Vec<Range<usize>>,
    declarations: Option<Range<usize>>,
}

impl CellIndex {
    pub(crate) fn row_scope(
        &self,
        frame: &[u8],
        row: &CellRow,
    ) -> Result<std::borrow::Cow<'_, quick_xml::name::NamespaceResolver>> {
        let Some(tag) = &row.declarations else {
            return Ok(std::borrow::Cow::Borrowed(&self.table_scope));
        };
        let mut reader = quick_xml::Reader::from_reader(&frame[tag.clone()]);
        let mut scope = self.table_scope.clone();
        if let Event::Start(tag) = reader.read_event()? {
            scope.push(&tag).map_err(|e| Error::Xml(e.to_string()))?;
        }
        Ok(std::borrow::Cow::Owned(scope))
    }
}

pub(crate) fn cell_index(xml: &[u8], frame: Range<usize>) -> Result<CellIndex> {
    super::shape::check_table_target(xml, frame.clone())?;
    crate::opened::property_guard::table(xml, frame.clone(), false)?;
    let scope = super::shape::navigation_scope(xml, frame.start)?;
    let fragment = &xml[frame];
    let origin = ReaderOrigin::of(fragment);
    let offset = |position| {
        origin
            .offset(position)
            .ok_or_else(|| invalid("table cell offset overflow"))
    };
    let mut reader = quick_xml::reader::NsReader::from_reader(fragment);
    *reader.resolver_mut() = scope;
    let mut table_scope = None;
    let mut rows = Vec::new();
    let mut stack = Vec::new();
    loop {
        let start = offset(reader.buffer_position())?;
        let (ns, event) = reader.read_resolved_event()?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let kind = GridNode::child(
                    stack.last().copied(),
                    tag.local_name().as_ref(),
                    is_ns(&ns, [DML, STRICT_DML]),
                    is_ns(&ns, [PML, STRICT_PML]),
                );
                match kind {
                    GridNode::Table if table_scope.is_none() => {
                        table_scope = Some(reader.resolver().clone())
                    },
                    GridNode::Frame | GridNode::Graphic | GridNode::Data => {},
                    GridNode::Row => {
                        if rows.len() >= super::shape::MAX_ROWS {
                            return Err(super::shape::limit(
                                crate::error::CodecLimitKind::TableRows,
                                rows.len() + 1,
                                super::shape::MAX_ROWS,
                            ));
                        }
                        let end = offset(reader.buffer_position())?;
                        rows.push(CellRow {
                            cells: Vec::new(),
                            declarations: memchr::memmem::find(tag.attributes_raw(), b"xmlns")
                                .map(|_| start..end),
                        });
                    },
                    GridNode::Cell => {
                        if !empty {
                            reader.read_to_end(tag.name())?;
                        }
                        let row = rows
                            .last_mut()
                            .ok_or_else(|| invalid("a table cell has no row"))?;
                        if row.cells.len() >= super::shape::MAX_CELLS {
                            return Err(super::shape::limit(
                                crate::error::CodecLimitKind::TableCells,
                                row.cells.len() + 1,
                                super::shape::MAX_CELLS,
                            ));
                        }
                        row.cells.push(start..offset(reader.buffer_position())?);
                        continue;
                    },
                    _ => {
                        if !empty {
                            reader.read_to_end(tag.name())?;
                        }
                        continue;
                    },
                }
                if !empty {
                    stack.push(kind);
                }
            },
            Event::End(_) => {
                stack.pop();
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(CellIndex {
        rows,
        table_scope: table_scope
            .ok_or_else(|| invalid("the graphic frame has no DrawingML table"))?,
    })
}

fn read_grid(xml: &[u8], frame: Range<usize>) -> Result<Grid> {
    read_physical_grid(xml, frame, NsReader::strict(xml))
}

/// Measurements for a native grid edit. Use the identity scan on both
/// sides of the transaction. A document projection may see fewer columns
/// if a producer used character references in a namespace declaration.
pub(crate) struct EditGrid {
    physical: Grid,
    pub(crate) widths: Vec<i64>,
    pub(crate) cells: Vec<usize>,
    pub(crate) heights: Vec<i64>,
}

pub(crate) fn edit_grid(
    xml: &[u8],
    frame: Range<usize>,
    change: Change<'_>,
    staged: bool,
) -> Result<EditGrid> {
    if !staged && matches!(change, Change::UniformRowHeight(_) | Change::Widths(_)) {
        crate::opened::property_guard::table(
            xml,
            frame.clone(),
            matches!(change, Change::Widths(_)),
        )?;
        crate::opened::property_guard::bounds(xml, frame.clone())?;
    }
    if !staged {
        super::shape::check_table_target(xml, frame.clone())?;
    }
    if !staged && !matches!(change, Change::UniformRowHeight(_) | Change::Widths(_)) {
        crate::namespace::positions::check(
            xml,
            frame.clone(),
            if matches!(change, Change::Insert { .. } | Change::InsertRow { .. }) {
                crate::namespace::positions::Selection::InsertGrid
            } else {
                crate::namespace::positions::Selection::Grid
            },
            "edit_table",
        )?;
    }
    let grid = read_grid(xml, frame.clone())?;
    if !staged
        && matches!(
            change,
            Change::Width { .. } | Change::Remove { .. } | Change::Insert { .. }
        )
    {
        let projected = projected_columns(xml, frame, false)?;
        if projected
            .iter()
            .map(|c| c.0)
            .ne(grid.columns.iter().map(|c| c.0.start))
        {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "edit_table",
                "column navigation and the direct table grid select different columns",
            ));
        }
    }
    let widths = if change.height_only() {
        Vec::new()
    } else {
        grid.columns
            .iter()
            .map(|(_, width)| parse_width(width))
            .collect::<Result<_>>()?
    };
    let cells = grid.rows.iter().map(|row| row.cells.len()).collect();
    let heights = if staged && matches!(change, Change::UniformRowHeight(_)) {
        row_heights(&grid)?
    } else {
        Vec::new()
    };
    Ok(EditGrid {
        physical: grid,
        widths,
        cells,
        heights,
    })
}

fn read_physical_grid(
    xml: &[u8],
    frame: Range<usize>,
    mut reader: NsReader<&[u8]>,
) -> Result<Grid> {
    let origin = ReaderOrigin::of(xml);
    reader.config_mut().check_end_names = true;
    let mut stack: Vec<(GridNode, usize)> = Vec::new();
    let mut grid = Grid::default();
    loop {
        let before = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("offset overflow"))?;
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        let dml = is_ns(&namespace, [DML, STRICT_DML]);
        let pml = is_ns(&namespace, [PML, STRICT_PML]);
        let after = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("offset overflow"))?;
        if matches!(event, Event::Eof) {
            break;
        }
        if before < frame.start {
            continue;
        }
        if before >= frame.end {
            break;
        }
        match &event {
            Event::Start(element) | Event::Empty(element) => {
                let kind = GridNode::child(
                    stack.last().map(|e| e.0),
                    element.local_name().as_ref(),
                    dml,
                    pml,
                );
                let tag = before..after;
                if kind == GridNode::Table {
                    if grid.prefix.is_some() {
                        if matches!(event, Event::Start(_)) {
                            reader.read_to_end(element.name())?;
                        }
                        continue;
                    }
                    grid.prefix = Some(
                        element
                            .name()
                            .prefix()
                            .map(|prefix| prefix.into_inner().to_vec())
                            .unwrap_or_default(),
                    );
                }
                match kind {
                    GridNode::Extent => {
                        grid.extent =
                            Dimension::read(element, &xml[tag.clone()], tag.start, b"cx")?;
                        grid.extent_height =
                            Dimension::read(element, &xml[tag.clone()], tag.start, b"cy")?;
                    },
                    GridNode::Grid => {
                        if grid.grid.is_some() {
                            return Err(invalid("the table has multiple direct grids"));
                        }
                        grid.grid = Some((tag.clone(), None));
                    },
                    GridNode::Column => {
                        let width = Dimension::read(element, &xml[tag.clone()], tag.start, b"w")?;
                        grid.columns.push((tag.start..tag.end, width));
                    },
                    GridNode::Row => {
                        let height = Dimension::read(element, &xml[tag.clone()], tag.start, b"h")?;
                        grid.rows.push(RowInfo {
                            tag: tag.clone(),
                            span: tag.clone(),
                            height,
                            cells: Vec::new(),
                        });
                    },
                    GridNode::Cell => {
                        let merge = super::Merge::read(element)?;
                        let cell = CellInfo {
                            span: tag.clone(),
                            tag: tag.clone(),
                            grid_span: merge.grid_span,
                            row_span: merge.row_span,
                            h_merge: merge.h_merge,
                            v_merge: merge.v_merge,
                        };
                        if let Some(row) = grid.rows.last_mut() {
                            row.cells.push(cell);
                        }
                    },
                    _ => {},
                }
                if matches!(event, Event::Start(_)) {
                    if stack.len() >= MAX_DEPTH {
                        return Err(invalid("the table is nested too deeply"));
                    }
                    stack.push((kind, tag.start));
                }
            },
            Event::End(_) => {
                let Some((kind, start)) = stack.pop() else {
                    break;
                };
                if kind == GridNode::Column {
                    if let Some(column) = grid.columns.last_mut()
                        && column.0.start == start
                    {
                        column.0.end = after;
                    }
                } else if kind == GridNode::Cell {
                    if let Some(cell) = grid.rows.last_mut().and_then(|row| row.cells.last_mut())
                        && cell.span.start == start
                    {
                        cell.span.end = after;
                    }
                } else if kind == GridNode::Row {
                    if let Some(row) = grid.rows.last_mut()
                        && row.span.start == start
                    {
                        row.span.end = after;
                    }
                } else if kind == GridNode::Table {
                    grid.table_end = Some(before);
                } else if kind == GridNode::Grid {
                    if let Some((_, end)) = grid.grid.as_mut() {
                        *end = Some(before);
                    }
                }
                if stack.is_empty() {
                    break;
                }
            },
            _ => {},
        }
    }
    Ok(grid)
}

/// A span attribute's value: absent at one.
fn span_value(span: u32) -> Option<String> {
    (span > 1).then(|| span.to_string())
}

/// Every row's height, with zero for a missing height.
fn row_heights(grid: &Grid) -> Result<Vec<i64>> {
    grid.rows
        .iter()
        .map(|row| {
            row.height
                .as_ref()
                .map(Dimension::emu)
                .transpose()
                .map(Option::unwrap_or_default)
        })
        .collect()
}

fn parse_width(width: &Option<Dimension>) -> Result<i64> {
    width
        .as_ref()
        .ok_or_else(|| invalid("a grid column has no width"))?
        .emu()
}

fn escape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            _ => out.push(ch),
        }
    }
    out
}

fn tag_name(tag: &[u8]) -> Result<&str> {
    let name = tag
        .get(1..)
        .unwrap_or_default()
        .split(|b| b.is_ascii_whitespace() || matches!(b, b'/' | b'>'))
        .next()
        .unwrap_or_default();
    std::str::from_utf8(name).map_err(|_| invalid("invalid table element name"))
}

fn qualify(prefix: &str, local: &str) -> String {
    if prefix.is_empty() {
        local.to_owned()
    } else {
        format!("{prefix}:{local}")
    }
}

fn expanded(tag: &[u8], child: &str) -> Result<Vec<u8>> {
    let open = tag
        .strip_suffix(b"/>")
        .ok_or_else(|| invalid("expected an empty table element"))?;
    Ok([
        open,
        b">",
        child.as_bytes(),
        b"</",
        tag_name(tag)?.as_bytes(),
        b">",
    ]
    .concat())
}

fn new_cell(prefix: &str, text: &str) -> String {
    let p = if prefix.is_empty() {
        String::new()
    } else {
        format!("{prefix}:")
    };
    let paragraph = if text.is_empty() {
        format!("<{p}endParaRPr lang=\"en-US\"/>")
    } else {
        format!(
            "<{p}r><{p}rPr lang=\"en-US\"/><{p}t>{}</{p}t></{p}r>",
            escape(text)
        )
    };
    format!(
        "<{p}tc><{p}txBody><{p}bodyPr/><{p}lstStyle/><{p}p>{paragraph}</{p}p></{p}txBody><{p}tcPr/></{p}tc>"
    )
}

/// Apply `change` to the table of the graphic frame at `frame` in `xml`.
/// `Ok(None)` is an exact no-op (an equal width).
#[cfg(test)]
fn change(xml: &[u8], frame: Range<usize>, change: Change<'_>) -> Result<Option<Vec<u8>>> {
    let grid = read_grid(xml, frame)?;
    Ok(change_at(xml, &grid, change)?.map(|splice| splice.xml))
}

/// Byte identity of an inserted grid element in the staged slide, including
/// any length change to frame attributes before it.
pub(crate) struct Splice {
    pub(crate) xml: Vec<u8>,
    pub(crate) inserted: Option<usize>,
}

impl EditGrid {
    /// Map the actual emitted tag to its public path, independently of the
    /// requested insertion index.
    pub(crate) fn inserted_position(
        &self,
        change: Change<'_>,
        offset: usize,
    ) -> Result<litchi_core::Position> {
        match change {
            Change::Insert { .. } => self
                .physical
                .columns
                .iter()
                .position(|(span, _)| span.start == offset),
            Change::InsertRow { .. } => self
                .physical
                .rows
                .iter()
                .position(|row| row.span.start == offset),
            _ => None,
        }
        .map(litchi_core::Position::new)
        .ok_or_else(|| invalid("the inserted grid element is missing from the staged table"))
    }

    /// Reuse the exact row, cell and column ranges admitted before staging.
    pub(crate) fn apply(&self, xml: &[u8], change: Change<'_>) -> Result<Option<Splice>> {
        change_at(xml, &self.physical, change)
    }
}

fn change_at(xml: &[u8], grid: &Grid, change: Change<'_>) -> Result<Option<Splice>> {
    for extent in [&grid.extent, &grid.extent_height].into_iter().flatten() {
        extent.emu()?;
    }
    if grid.grid.is_none() {
        return Err(invalid("the graphic frame has no table grid"));
    }
    // Row height edits neither change the column grid nor depend on
    // numeric column widths. Still require its XML structure above.
    let widths = if change.height_only() {
        Vec::new()
    } else {
        grid.columns
            .iter()
            .map(|(_, width)| parse_width(width))
            .collect::<Result<Vec<_>>>()?
    };
    let prefix = String::from_utf8(grid.prefix.clone().unwrap_or_default())
        .map_err(|_| invalid("the DrawingML prefix is not UTF-8"))?;
    let qualified = |local: &str| {
        if prefix.is_empty() {
            local.to_owned()
        } else {
            format!("{prefix}:{local}")
        }
    };
    // (range, replacement) edits, applied in ascending order.
    let mut edits: Vec<(Range<usize>, Vec<u8>)> = Vec::new();
    let mut measures = Vec::new();
    let mut insertion = None;
    let mut next_widths = widths.clone();
    // The row heights after the edit, when rows change.
    let mut next_heights: Option<Vec<i64>> = None;
    match change {
        Change::Widths(requested) => {
            if requested.len() != widths.len()
                || requested.is_empty()
                || requested
                    .iter()
                    .any(|w| !(1..=MAX_COLUMN_WIDTH).contains(w))
                || requested.iter().map(|&w| i128::from(w)).sum::<i128>()
                    > i128::from(MAX_COLUMN_WIDTH)
            {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "set_table_column_widths",
                    "supply one positive width per grid column within the DrawingML frame extent",
                ));
            }
            if grid.extent.is_none() {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedTarget,
                    "set_table_column_widths",
                    "the table frame has no local width to update",
                ));
            }
            for ((_, column), &width) in grid.columns.iter().zip(requested) {
                let dimension = column
                    .as_ref()
                    .ok_or_else(|| invalid("a grid column has no width"))?;
                dimension.assign(width, &mut edits, &mut measures)?;
            }
            next_widths.copy_from_slice(requested);
        },
        Change::Width { column, width } => {
            if !(0..=MAX_COLUMN_WIDTH).contains(&width) {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "set_table_column_width",
                    "the column width is out of range",
                ));
            }
            let Some((_, Some(range))) = grid.columns.get(column) else {
                return Err(invalid("the column position is past the last column"));
            };
            range.assign(width, &mut edits, &mut measures)?;
            next_widths[column] = width;
        },
        Change::Insert {
            position,
            width,
            text,
        } => {
            grid.require_regular("insert_table_column")?;
            if position > widths.len() {
                return Err(invalid("the column position is past the column count"));
            }
            if grid.rows.iter().any(|row| position > row.cells.len()) {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedTarget,
                    "insert_table_column",
                    "the requested column position lies beyond a row’s cells",
                ));
            }
            // A merge covering the column at the position started left of
            // it: the new column would cut it.
            if grid
                .rows
                .iter()
                .any(|row| row.cells.get(position).is_some_and(|cell| cell.h_merge))
            {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedTarget,
                    "insert_table_column",
                    "the position cuts through cells merged across columns",
                ));
            }
            let width = match width {
                Some(width) => width,
                None if widths.is_empty() => 914_400,
                None => {
                    let total: i128 = widths.iter().map(|width| i128::from(*width)).sum();
                    i64::try_from(total / widths.len() as i128).unwrap_or(914_400)
                },
            };
            if !(0..=MAX_COLUMN_WIDTH).contains(&width) {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "insert_table_column",
                    "the column width is out of range",
                ));
            }
            let (grid_tag, grid_end) = grid
                .grid
                .clone()
                .ok_or_else(|| invalid("the table has no grid"))?;
            let grid_name = tag_name(&xml[grid_tag.clone()])?;
            let grid_prefix = grid_name.rsplit_once(':').map_or("", |(p, _)| p);
            let column = format!("<{} w=\"{width}\"/>", qualify(grid_prefix, "gridCol"));
            let (range, replacement, inner) = match (grid.columns.get(position), grid_end) {
                (Some((span, _)), _) => (span.start..span.start, column.into_bytes(), 0),
                (None, Some(end)) => (end..end, column.into_bytes(), 0),
                (None, None) => {
                    let replacement = expanded(&xml[grid_tag.clone()], &column)?;
                    let inner = grid_tag.len() - 1; // '/>' becomes '>' before the child.
                    (grid_tag, replacement, inner)
                },
            };
            insertion = Some((range.start, inner));
            edits.push((range, replacement));
            for row in &grid.rows {
                let tag = &xml[row.tag.clone()];
                let row_name = tag_name(tag)?;
                let row_prefix = row_name.rsplit_once(':').map_or("", |(p, _)| p);
                let cell = new_cell(row_prefix, text);
                if tag.ends_with(b"/>") {
                    edits.push((row.tag.clone(), expanded(tag, &cell)?));
                    continue;
                }
                let at = row.cells.get(position).map_or_else(
                    || row.cells.last().map_or(row.tag.end, |cell| cell.span.end),
                    |cell| cell.span.start,
                );
                edits.push((at..at, cell.clone().into_bytes()));
            }
            next_widths.insert(position, width);
        },
        Change::Remove { column } => {
            grid.require_regular("remove_table_column")?;
            let Some((span, _)) = grid.columns.get(column) else {
                return Err(invalid("the column position is past the last column"));
            };
            if grid.columns.len() == 1 {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedOperation,
                    "remove_table_column",
                    "a table keeps at least one column",
                ));
            }
            edits.push((span.clone(), Vec::new()));
            for row in &grid.rows {
                let cell = row
                    .cells
                    .get(column)
                    .ok_or_else(|| invalid("a row has no cell at the column position"))?;
                if cell.horizontal() && cell.vertical() {
                    return Err(Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedTarget,
                        "remove_table_column",
                        "the column takes part in a merge spanning rows and columns",
                    ));
                }
                if cell.h_merge {
                    // A covered cell: its merge's first cell spans one
                    // column less.
                    let (anchor, first) = row.cells[..column]
                        .iter()
                        .enumerate()
                        .rev()
                        .find(|(_, cell)| !cell.h_merge)
                        .ok_or_else(|| invalid("a covered cell has no merge to its left"))?;
                    if first.vertical() {
                        return Err(Error::refused(
                            litchi_core::edit::RefusalKind::UnsupportedTarget,
                            "remove_table_column",
                            "the column takes part in a merge spanning rows and columns",
                        ));
                    }
                    if first.grid_span as usize + anchor > column {
                        edits.push((
                            first.tag.clone(),
                            set_attributes(
                                &xml[first.tag.clone()],
                                &[(b"gridSpan", span_value(first.grid_span - 1))],
                            ),
                        ));
                    }
                } else if cell.grid_span > 1 {
                    // A merge's first cell: the next cell becomes it.
                    let next = row
                        .cells
                        .get(column + 1)
                        .filter(|next| next.h_merge && !next.vertical())
                        .ok_or(Error::refused(
                            litchi_core::edit::RefusalKind::UnsupportedTarget,
                            "remove_table_column",
                            "a merged cell's covered cells are not in its row",
                        ))?;
                    edits.push((
                        next.tag.clone(),
                        set_attributes(
                            &xml[next.tag.clone()],
                            &[
                                (b"hMerge", None),
                                (b"gridSpan", span_value(cell.grid_span - 1)),
                            ],
                        ),
                    ));
                }
                edits.push((cell.span.clone(), Vec::new()));
            }
            next_widths.remove(column);
        },
        Change::InsertRow {
            position,
            height,
            texts,
        } => {
            grid.require_regular("insert_table_row")?;
            if position > grid.rows.len() {
                return Err(invalid("the row position is past the row count"));
            }
            if widths.is_empty() {
                return Err(invalid("a table without grid columns cannot take a row"));
            }
            if texts.len() > widths.len() {
                return Err(invalid("the row has more seed texts than grid columns"));
            }
            // A vertical merge covering the row at the position started
            // above it: the new row would cut it.
            if grid
                .rows
                .get(position)
                .is_some_and(|row| row.cells.iter().any(|cell| cell.v_merge))
            {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedTarget,
                    "insert_table_row",
                    "the position cuts through cells merged across rows",
                ));
            }
            let mut heights = row_heights(grid)?;
            let height = match height {
                Some(height) => height,
                None => heights.first().copied().unwrap_or(370_840),
            };
            if !(0..=MAX_COLUMN_WIDTH).contains(&height) {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "insert_table_row",
                    "the row height is out of range",
                ));
            }
            let mut row = format!("<{} h=\"{height}\">", qualified("tr"));
            for column in 0..widths.len() {
                row.push_str(&new_cell(&prefix, texts.get(column).copied().unwrap_or("")));
            }
            row.push_str(&format!("</{}>", qualified("tr")));
            let at = match (grid.rows.get(position), grid.rows.last(), grid.table_end) {
                (Some(next), _, _) => next.span.start,
                (None, Some(last), _) => last.span.end,
                (None, None, Some(end)) => end,
                (None, None, None) => return Err(invalid("the table has no end tag")),
            };
            insertion = Some((at, 0));
            edits.push((at..at, row.into_bytes()));
            heights.insert(position, height);
            next_heights = Some(heights);
        },
        Change::RowHeight { height, .. } | Change::UniformRowHeight(height) => {
            if !(0..=MAX_COLUMN_WIDTH).contains(&height) {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "set_table_row_height",
                    "the row height is out of range",
                ));
            }
            let rows = if let Change::RowHeight { row, .. } = change {
                if row >= grid.rows.len() {
                    return Err(invalid("the row position is past the last row"));
                }
                row..row + 1
            } else {
                if grid.rows.is_empty() {
                    return Err(Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedTarget,
                        "set_table_row_heights",
                        "the table has no rows to resize",
                    ));
                }
                if grid.extent_height.is_none() {
                    return Err(Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedTarget,
                        "set_table_row_heights",
                        "the table frame has no local height to update",
                    ));
                }
                if height == 0
                    || i128::from(height) * grid.rows.len() as i128 > i128::from(MAX_COLUMN_WIDTH)
                {
                    return Err(Error::refused(
                        litchi_core::edit::RefusalKind::InvalidValue,
                        "set_table_row_heights",
                        "the uniform row height is outside the DrawingML frame extent",
                    ));
                }
                0..grid.rows.len()
            };
            let mut heights = row_heights(grid)?;
            for row in rows {
                let target = &grid.rows[row];
                match &target.height {
                    Some(range) => range.assign(height, &mut edits, &mut measures)?,
                    None => {
                        let tag_end = target.tag.end - 1;
                        let at = if xml[..tag_end].ends_with(b"/") {
                            tag_end - 1
                        } else {
                            tag_end
                        };
                        edits.push((at..at, format!(" h=\"{height}\"").into_bytes()));
                    },
                }
                heights[row] = height;
            }
            next_heights = Some(heights);
        },
        Change::RemoveRow { row } => {
            grid.require_regular("remove_table_row")?;
            let Some(removed) = grid.rows.get(row) else {
                return Err(invalid("the row position is past the last row"));
            };
            if grid.rows.len() == 1 {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedOperation,
                    "remove_table_row",
                    "a table keeps at least one row",
                ));
            }
            let mut heights = row_heights(grid)?;
            for (column, cell) in removed.cells.iter().enumerate() {
                if cell.v_merge {
                    // A covered cell: its merge's first cell spans one row
                    // less.
                    let first = grid.rows[..row]
                        .iter()
                        .enumerate()
                        .rev()
                        .filter_map(|(at, above)| Some((at, above.cells.get(column)?)))
                        .find(|(_, above)| !above.v_merge);
                    let first = match first {
                        // A merge can mark the covered cells of its top row
                        // with vMerge too. Then only its first column counts
                        // the rows, and a cell further up is another merge's.
                        _ if cell.h_merge
                            && first
                                .is_none_or(|(at, above)| row - at >= above.row_span as usize) =>
                        {
                            continue;
                        },
                        Some((_, first)) => first,
                        None => return Err(invalid("a covered cell has no merge above it")),
                    };
                    if first.row_span > 1 {
                        edits.push((
                            first.tag.clone(),
                            set_attributes(
                                &xml[first.tag.clone()],
                                &[(b"rowSpan", span_value(first.row_span - 1))],
                            ),
                        ));
                    }
                } else if cell.row_span > 1 && !cell.h_merge {
                    // A merge's first cell: the cells below become it.
                    let below = grid
                        .rows
                        .get(row + 1)
                        .ok_or_else(|| invalid("a merged cell's covered cells are missing"))?;
                    let columns = (cell.grid_span.max(1)) as usize;
                    for offset in 0..columns {
                        let next = below
                            .cells
                            .get(column + offset)
                            .filter(|next| next.v_merge)
                            .ok_or(Error::refused(
                                litchi_core::edit::RefusalKind::UnsupportedTarget,
                                "remove_table_row",
                                "a merged cell's covered cells are not below it",
                            ))?;
                        // PowerPoint repeats rowSpan across the entire top edge.
                        let mut changes: Vec<(&[u8], Option<String>)> = vec![
                            (b"vMerge", None),
                            (b"rowSpan", span_value(cell.row_span - 1)),
                        ];
                        if offset == 0 {
                            changes.push((b"gridSpan", span_value(cell.grid_span)));
                        }
                        edits.push((
                            next.tag.clone(),
                            set_attributes(&xml[next.tag.clone()], &changes),
                        ));
                    }
                }
            }
            edits.push((removed.span.clone(), Vec::new()));
            heights.remove(row);
            next_heights = Some(heights);
        },
    }
    if let Some(heights) = &next_heights {
        if let Some(extent) = &grid.extent_height {
            let total = frame_total(heights, "resize_table_rows")?;
            extent.assign(total, &mut edits, &mut measures)?;
        }
    } else if let Some(extent) = &grid.extent {
        let total = frame_total(&next_widths, "resize_table_columns")?;
        extent.assign(total, &mut edits, &mut measures)?;
    }
    if edits.is_empty() {
        return Ok(None);
    }
    edits.extend(
        measures
            .into_iter()
            .map(|(range, value)| (range, value.to_string().into_bytes())),
    );
    litchi_core::sort::by_key(&mut edits, |(range, _)| (range.start, range.end));
    if edits.windows(2).any(|pair| pair[0].0.end > pair[1].0.start) {
        return Err(invalid("table edits overlap"));
    }
    let mut out = Vec::with_capacity(xml.len() + 256);
    let mut cursor = 0;
    let mut inserted = None;
    for (range, replacement) in edits {
        out.extend_from_slice(&xml[cursor..range.start]);
        if let Some((at, inner)) = insertion
            && range.start == at
        {
            inserted = Some(out.len() + inner);
        }
        out.extend_from_slice(&replacement);
        cursor = range.end;
    }
    out.extend_from_slice(&xml[cursor..]);
    Ok(Some(Splice { xml: out, inserted }))
}

/// The document view recognizes a column by its immediate parent. Edits
/// also check the entire ancestry before accepting a positional address.
fn projected_columns(
    xml: &[u8],
    frame: Range<usize>,
    allow_fragment_fallback: bool,
) -> Result<Vec<(usize, Option<Range<usize>>)>> {
    let origin = ReaderOrigin::of(xml);
    let mut reader = quick_xml::reader::NsReader::from_reader(xml);
    reader.config_mut().check_end_names = true;
    // The open elements inside the frame: (local name, start of element,
    // is DrawingML, is PresentationML).
    let mut stack: Vec<(Vec<u8>, usize, bool, bool)> = Vec::new();
    let mut columns = Vec::new();
    // Only the standalone table projection may inherit an undeclared prefix
    // from its admitted table root. Source edits always require real bindings.
    let mut fragment_prefix: Option<Option<Vec<u8>>> = None;
    loop {
        let before = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("offset overflow"))?;
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        if allow_fragment_fallback
            && before == frame.start
            && !matches!(namespace, ResolveResult::Bound(_))
            && let Event::Start(element) | Event::Empty(element) = &event
            && element.local_name().as_ref() == b"tbl"
        {
            fragment_prefix = Some(element.name().prefix().map(|p| p.into_inner().to_vec()));
        }
        let dml = is_ns(&namespace, [DML, STRICT_DML])
            || match &namespace {
                ResolveResult::Unknown(prefix) => {
                    fragment_prefix.as_ref().and_then(Option::as_deref) == Some(prefix.as_slice())
                },
                ResolveResult::Unbound => fragment_prefix == Some(None),
                ResolveResult::Bound(_) => false,
            };
        let pml = is_ns(&namespace, [PML, STRICT_PML]);
        let after = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("offset overflow"))?;
        if matches!(event, Event::Eof) {
            break;
        }
        if before < frame.start {
            continue;
        }
        if before >= frame.end {
            break;
        }
        match &event {
            Event::Start(element) | Event::Empty(element) => {
                let local = element.local_name().as_ref().to_vec();
                let tag = before..after;
                let parent = stack
                    .last()
                    .map(|(name, _, dml, pml)| (name.as_slice(), *dml, *pml));

                match (local.as_slice(), parent) {
                    (b"gridCol", Some((b"tblGrid", true, _))) if dml => {
                        let width = attribute_value(&xml[tag.clone()], b"w")
                            .map(|value| value.start + tag.start..value.end + tag.start);
                        columns.push((tag.start, width));
                    },
                    (b"tc", Some((b"tr", true, _))) if dml => {
                        // These spans were checked during grid enumeration,
                        // before validating the collected widths.
                        for key in [b"gridSpan".as_slice(), b"rowSpan"] {
                            number_attribute(&xml[tag.clone()], key, 1)?;
                        }
                    },
                    _ => {},
                }
                if matches!(event, Event::Start(_)) {
                    if stack.len() >= MAX_DEPTH {
                        return Err(invalid("the table is nested too deeply"));
                    }
                    stack.push((local, tag.start, dml, pml));
                }
            },
            Event::End(_) => {
                stack.pop();
                if stack.is_empty() {
                    break;
                }
            },
            _ => {},
        }
    }
    Ok(columns)
}

fn number_attribute(tag: &[u8], name: &[u8], default: u32) -> Result<u32> {
    match attribute_value(tag, name) {
        None => Ok(default),
        Some(value) => std::str::from_utf8(&tag[value])
            .ok()
            .and_then(|value| value.trim().parse::<u32>().ok())
            .ok_or_else(|| invalid("a cell span is not a non-negative integer")),
    }
}

fn projected_width(xml: &[u8], range: &Option<Range<usize>>) -> Result<i64> {
    let range = range
        .clone()
        .ok_or_else(|| invalid("a grid column has no width"))?;
    std::str::from_utf8(&xml[range])
        .ok()
        .and_then(|value| value.trim().parse::<i64>().ok())
        .filter(|value| *value >= 0)
        .ok_or_else(|| invalid("a grid column width is not a non-negative integer"))
}

/// The widths of the grid columns of the table element at `table` in `xml`,
/// in EMU.
pub(crate) fn widths(
    xml: &[u8],
    table: Range<usize>,
    allow_fragment_fallback: bool,
) -> Result<Vec<i64>> {
    projected_columns(xml, table, allow_fragment_fallback)?
        .iter()
        .map(|(_, range)| projected_width(xml, range))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn grid_edits_preserve_extension_grids_and_cells() {
        let extension = r#"<a:tblPr><a:extLst><a:ext uri="example"><v:data xmlns:v="urn:example"><a:tblGrid><a:gridCol w="111"/></a:tblGrid><a:tbl><a:tblGrid><a:gridCol w="222"/></a:tblGrid><a:tr h="44"><a:tc/></a:tr></a:tbl></v:data></a:ext></a:extLst></a:tblPr>"#;
        let xml = FRAME.replace("<a:tblPr/>", extension);
        let table = crate::table::Table::from_graphic_frame(xml.as_bytes()).unwrap();
        // The legacy reader chooses the first completed table, here
        // the nested one. No positional write can safely use that address.
        assert_eq!(table.grid_columns().unwrap(), [222]);
        assert!(cell_index(xml.as_bytes(), 0..xml.len()).is_err());
        let grid = read_grid(xml.as_bytes(), 0..xml.len()).unwrap();
        assert_eq!(grid.columns.len(), 2);
        assert!(
            edit_grid(
                xml.as_bytes(),
                0..xml.len(),
                Change::Remove { column: 0 },
                false
            )
            .is_err()
        );
        let output = apply(&xml, Change::Widths(&[200, 300])).unwrap();
        assert!(output.contains(extension));
        assert!(output.contains(r#"cx="500" cy="50""#));
        assert!(apply(&xml, Change::Widths(&[1, 2, 3, 4])).is_err());
    }

    #[test]
    fn physical_grid_dimensions_read_and_edit_in_emu() {
        let xml = FRAME
            .replace(r#"w="100""#, r#"w="1in""#)
            .replace(r#"h="50""#, r#"h="48pt""#);
        let table = crate::table::Table::from_graphic_frame(xml.as_bytes()).unwrap();
        assert!(table.grid_columns().is_err());
        assert_eq!(table.layout().unwrap().widths, [914_400, 914_400]);
        assert!(table.rows().unwrap()[0].height().is_err());
        assert_eq!(table.layout().unwrap().uniform_height, Some(609_600));
        let wide = apply(&xml, Change::Widths(&[360_000, 914_400])).unwrap();
        assert!(wide.contains(r#"w="914400""#));
        let one = apply(
            &xml,
            Change::Width {
                column: 0,
                width: 360_000,
            },
        )
        .unwrap();
        assert!(one.contains(r#"w="1in""#));
        let correct = xml.replace(r#"cx="200""#, r#"cx="1828800""#);
        assert!(
            change(
                correct.as_bytes(),
                0..correct.len(),
                Change::Widths(&[914400, 914400])
            )
            .unwrap()
            .is_none()
        );
        assert!(wide.contains(r#"cx="1274400""#));
        assert!(
            apply(&wide, Change::UniformRowHeight(381_000))
                .unwrap()
                .contains(r#"cy="381000""#)
        );
    }

    #[test]
    fn reapplying_grid_dimensions_synchronizes_stale_frame_extents() {
        let stale = FRAME.replace(r#"cx="200" cy="50""#, r#"cx="888" cy="999""#);
        let wide = apply(&stale, Change::Widths(&[100, 100])).unwrap();
        assert!(wide.contains(r#"cx="200" cy="999""#));
        let tall = apply(&wide, Change::UniformRowHeight(50)).unwrap();
        assert_eq!(tall, FRAME);
        assert!(
            change(tall.as_bytes(), 0..tall.len(), Change::UniformRowHeight(50))
                .unwrap()
                .is_none()
        );
    }

    const FRAME: &str = concat!(
        r#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" "#,
        r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
        r#"<p:xfrm><a:off x="0" y="0"/><a:ext cx="200" cy="50"/></p:xfrm>"#,
        r#"<a:graphic><a:graphicData><a:tbl><a:tblPr/><a:tblGrid>"#,
        r#"<a:gridCol w="100"/><a:gridCol w="100"/></a:tblGrid>"#,
        r#"<a:tr h="50"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>"#,
        r#"<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc></a:tr>"#,
        r#"</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
    );

    #[test]
    fn fragment_width_fallback_does_not_admit_unbound_or_foreign_source_edits() {
        for xml in [
            FRAME.replace(
                r#" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#,
                "",
            ),
            FRAME.replace(
                "http://schemas.openxmlformats.org/drawingml/2006/main",
                "urn:foreign",
            ),
        ] {
            assert!(
                matches!(change(xml.as_bytes(), 0..xml.len(), Change::Width { column: 0, width: 200 }), Err(Error::Invalid(message)) if message.contains("no table grid"))
            );
        }
    }

    #[test]
    fn width_insert_and_remove_keep_the_frame_in_step() {
        let xml = FRAME.as_bytes();
        let all = 0..xml.len();
        assert!(
            change(
                xml,
                all.clone(),
                Change::Width {
                    column: 0,
                    width: 100
                }
            )
            .unwrap()
            .is_none()
        );
        let wide = change(
            xml,
            all.clone(),
            Change::Width {
                column: 1,
                width: 300,
            },
        )
        .unwrap()
        .unwrap();
        let wide = String::from_utf8(wide).unwrap();
        assert!(wide.contains(r#"<a:gridCol w="300"/>"#));
        assert!(wide.contains(r#"<a:ext cx="400" cy="50"/>"#));
        let inserted = change(
            xml,
            all.clone(),
            Change::Insert {
                position: 1,
                width: None,
                text: "x & y",
            },
        )
        .unwrap()
        .unwrap();
        let inserted_text = String::from_utf8(inserted.clone()).unwrap();
        assert_eq!(inserted_text.matches("<a:tc>").count(), 3);
        assert!(inserted_text.contains("x &amp; y"));
        assert!(inserted_text.contains(r#"cx="300""#));
        assert_eq!(
            widths(&inserted, 0..inserted.len(), false).unwrap(),
            vec![100, 100, 100]
        );
        let removed = change(&inserted, 0..inserted.len(), Change::Remove { column: 1 })
            .unwrap()
            .unwrap();
        assert_eq!(removed, xml);
    }

    #[test]
    fn merged_tables_and_last_columns_are_refused() {
        let merged = FRAME.replacen("<a:tc>", r#"<a:tc gridSpan="2">"#, 1);
        let bytes = merged.as_bytes();
        assert!(change(bytes, 0..bytes.len(), Change::Remove { column: 0 }).is_err());
        let xml = FRAME.as_bytes();
        let once = change(xml, 0..xml.len(), Change::Remove { column: 0 })
            .unwrap()
            .unwrap();
        assert!(change(&once, 0..once.len(), Change::Remove { column: 0 }).is_err());
        assert!(change(xml, 0..xml.len(), Change::Remove { column: 2 }).is_err());
    }

    /// A three-column table whose first row merges its first two cells and
    /// whose first column merges its first two rows.
    fn merged() -> String {
        concat!(
            r#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
            r#"<p:xfrm><a:off x="0" y="0"/><a:ext cx="300" cy="150"/></p:xfrm>"#,
            r#"<a:graphic><a:graphicData><a:tbl><a:tblPr/><a:tblGrid>"#,
            r#"<a:gridCol w="100"/><a:gridCol w="100"/><a:gridCol w="100"/></a:tblGrid>"#,
            r#"<a:tr h="50"><a:tc rowSpan="2"><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>"#,
            r#"<a:tc gridSpan="2"><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>"#,
            r#"<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc></a:tr>"#,
            r#"<a:tr h="50"><a:tc vMerge="1"><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>"#,
            r#"<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>"#,
            r#"<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc></a:tr>"#,
            r#"<a:tr h="50"><a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>"#,
            r#"<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>"#,
            r#"<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc></a:tr>"#,
            r#"</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
        )
        .to_owned()
    }

    fn apply(xml: &str, edit: Change<'_>) -> Result<String> {
        let bytes = xml.as_bytes();
        Ok(String::from_utf8(change(bytes, 0..bytes.len(), edit)?.expect("changed")).unwrap())
    }

    #[test]
    fn column_removal_shrinks_horizontal_merges() {
        let xml = merged();
        // The covered cell goes: the merge spans one column.
        let covered = apply(&xml, Change::Remove { column: 2 }).unwrap();
        assert!(covered.contains(r#"<a:tc><a:txBody>"#));
        assert!(!covered.contains("gridSpan") && !covered.contains("hMerge"));
        assert!(covered.contains(r#"cx="200""#));
        // The first cell goes: the covered cell becomes a plain cell.
        let first = apply(&xml, Change::Remove { column: 1 }).unwrap();
        assert!(!first.contains("gridSpan") && !first.contains("hMerge"));
        assert_eq!(first.matches("</a:tc>").count(), 6);
        // A column inside a vertical merge goes with the whole merge.
        let vertical = apply(&xml, Change::Remove { column: 0 }).unwrap();
        assert!(!vertical.contains("rowSpan") && !vertical.contains("vMerge"));
    }

    #[test]
    fn column_insertion_keeps_out_of_merges() {
        let xml = merged();
        assert!(matches!(
            apply(
                &xml,
                Change::Insert {
                    position: 2,
                    width: None,
                    text: ""
                }
            ),
            Err(Error::Refused(_))
        ));
        let inserted = apply(
            &xml,
            Change::Insert {
                position: 1,
                width: Some(50),
                text: "",
            },
        )
        .unwrap();
        assert_eq!(inserted.matches("</a:tc>").count(), 12);
        assert!(inserted.contains(r#"gridSpan="2""#) && inserted.contains(r#"cx="350""#));
    }

    #[test]
    fn rows_are_inserted_and_removed_with_vertical_merges_kept() {
        let xml = merged();
        let appended = apply(
            &xml,
            Change::InsertRow {
                position: 3,
                height: None,
                texts: &["x & y"],
            },
        )
        .unwrap();
        assert_eq!(appended.matches("<a:tr ").count(), 4);
        assert!(appended.contains("x &amp; y"));
        assert!(appended.contains(r#"cy="200""#));
        let tall = apply(
            &xml,
            Change::InsertRow {
                position: 0,
                height: Some(80),
                texts: &[],
            },
        )
        .unwrap();
        assert!(tall.find(r#"<a:tr h="80">"#) < tall.find(r#"<a:tr h="50">"#));
        assert!(tall.contains(r#"<a:tr h="80">"#) && tall.contains(r#"cy="230""#));
        // A new row cannot cut the vertical merge of the first column.
        assert!(matches!(
            apply(
                &xml,
                Change::InsertRow {
                    position: 1,
                    height: None,
                    texts: &[]
                }
            ),
            Err(Error::Refused(_))
        ));
        // The covered row goes: the merge spans one row.
        let covered = apply(&xml, Change::RemoveRow { row: 1 }).unwrap();
        assert!(!covered.contains("rowSpan") && !covered.contains("vMerge"));
        assert!(covered.contains(r#"cy="100""#));
        // The first row goes: the covered cell becomes a plain cell.
        let first = apply(&xml, Change::RemoveRow { row: 0 }).unwrap();
        assert!(!first.contains("rowSpan") && !first.contains("vMerge"));
        assert_eq!(first.matches("<a:tr ").count(), 2);
        // The last row is kept.
        let one = FRAME.as_bytes();
        assert!(matches!(
            change(one, 0..one.len(), Change::RemoveRow { row: 0 }),
            Err(Error::Refused(_))
        ));
    }

    #[test]
    fn removing_a_row_accepts_top_row_cells_covered_both_ways() {
        let head = r#"<a:tc gridSpan="2" rowSpan="3"/><a:tc hMerge="1" vMerge="1"/>"#;
        let rest = r#"<a:tc gridSpan="2" vMerge="1"/><a:tc hMerge="1" vMerge="1"/>"#;
        let above = r#"<a:tc gridSpan="2" rowSpan="2"/><a:tc hMerge="1" rowSpan="2"/>"#;
        let source = merged();
        let start = source.find("<a:tr ").unwrap();
        let end = source.find("</a:tbl>").unwrap();
        let table = |rows: &[&str]| {
            let rows: String = rows
                .iter()
                .map(|cells| format!(r#"<a:tr h="50">{cells}<a:tc/></a:tr>"#))
                .collect();
            format!("{}{rows}{}", &source[..start], &source[end..])
        };
        for row in 0..3 {
            let shorter = apply(&table(&[head, rest, rest]), Change::RemoveRow { row }).unwrap();
            assert!(shorter.contains(r#"gridSpan="2" rowSpan="2""#), "{shorter}");
            assert!(!shorter.contains(r#"rowSpan="3""#), "{shorter}");
        }
        // The merge above keeps its size.
        for row in 2..5 {
            let xml = table(&[above, rest, head, rest, rest]);
            let shorter = apply(&xml, Change::RemoveRow { row }).unwrap();
            assert!(shorter.contains(above), "{shorter}");
            assert!(!shorter.contains(r#"rowSpan="3""#), "{shorter}");
        }
    }

    #[test]
    fn removing_a_row_shrinks_every_column_of_a_rectangular_merge() {
        let head = r#"<a:tc gridSpan="2" rowSpan="3"/><a:tc hMerge="1" rowSpan="3"/>"#;
        let rest = r#"<a:tc gridSpan="2" vMerge="1"/><a:tc hMerge="1" vMerge="1"/>"#;
        let xml = merged();
        let start = xml.find("<a:tr ").unwrap();
        let end = xml.find("</a:tbl>").unwrap();
        let row = |cells: &str| format!(r#"<a:tr h="50">{cells}<a:tc/></a:tr>"#);
        let table = |cells: &str| format!("{}{cells}{}", &xml[..start], &xml[end..]);
        let xml = table(&[row(head), row(rest), row(rest)].concat());
        for row in 0..3 {
            let shorter = apply(&xml, Change::RemoveRow { row }).unwrap();
            assert_eq!(shorter.matches(r#"rowSpan="2""#).count(), 2, "{shorter}");
            assert!(!shorter.contains(r#"rowSpan="3""#));
            let flat = apply(&shorter, Change::RemoveRow { row: 1 }).unwrap();
            assert!(!flat.contains("rowSpan") && !flat.contains("vMerge"));
            assert!(flat.contains(r#"gridSpan="2""#) && flat.contains("hMerge"));
        }
    }

    #[test]
    fn longer_vertical_merges_shrink_by_one() {
        let xml = merged()
            .replacen(r#"rowSpan="2""#, r#"rowSpan="3""#, 1)
            .replacen(
                r#"<a:tr h="50"><a:tc><a:txBody>"#,
                r#"<a:tr h="50"><a:tc vMerge="1"><a:txBody>"#,
                1,
            );
        let first = apply(&xml, Change::RemoveRow { row: 0 }).unwrap();
        assert!(first.contains(r#"<a:tc rowSpan="2">"#), "{first}");
        assert_eq!(first.matches("vMerge").count(), 1);
        let middle = apply(&xml, Change::RemoveRow { row: 2 }).unwrap();
        assert!(middle.contains(r#"<a:tc rowSpan="2">"#));
    }

    #[test]
    fn row_heights_are_set_and_the_frame_follows() {
        let xml = FRAME.as_bytes();
        let all = 0..xml.len();
        assert!(
            change(xml, all.clone(), Change::RowHeight { row: 0, height: 50 })
                .unwrap()
                .is_none()
        );
        let tall = apply(FRAME, Change::RowHeight { row: 0, height: 80 }).unwrap();
        assert!(tall.contains(r#"<a:tr h="80">"#) && tall.contains(r#"cy="80""#));
        let bare = FRAME.replacen(r#"<a:tr h="50">"#, "<a:tr>", 1);
        let set = apply(&bare, Change::RowHeight { row: 0, height: 60 }).unwrap();
        assert!(set.contains(r#"<a:tr h="60">"#), "{set}");
        assert!(apply(FRAME, Change::RowHeight { row: 3, height: 1 }).is_err());
    }
}

#[cfg(test)]
#[test]
fn appended_column_precedes_the_row_extension() {
    for (grid, cells, position) in [
        ("<a:tblGrid/>", "", 0),
        (
            r#"<a:tblGrid><a:gridCol w="1"><a:extLst/></a:gridCol></a:tblGrid>"#,
            "<a:tc/>",
            1,
        ),
    ] {
        let xml = format!(
            r#"<a:tbl xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{grid}<a:tr h="1">{cells}<a:extLst/></a:tr></a:tbl>"#
        );
        let edited = change(
            xml.as_bytes(),
            0..xml.len(),
            Change::Insert {
                position,
                width: Some(2),
                text: "",
            },
        )
        .unwrap()
        .unwrap();
        let text = std::str::from_utf8(&edited).unwrap();
        assert!(text.contains(r#"<a:gridCol w="2"/>"#));
        assert!(text.contains("</a:tc><a:extLst/></a:tr>"));
    }
}

#[cfg(test)]
#[test]
fn uniform_height_requires_at_least_one_row() {
    let xml = br#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:xfrm><a:ext cx="4" cy="5"/></p:xfrm><a:graphic><a:graphicData><a:tbl><a:tblGrid/></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#;
    let error = change(xml, 0..xml.len(), Change::UniformRowHeight(10)).unwrap_err();
    assert_eq!(
        error.refusal().unwrap().kind(),
        litchi_core::edit::RefusalKind::UnsupportedTarget
    );
}

#[cfg(test)]
#[test]
fn editing_one_table_keeps_a_second_graphic_payload_intact() {
    let second =
        r#"<a:tbl><a:tblGrid><a:gridCol w="9"/></a:tblGrid><a:tr h="5"><a:tc/></a:tr></a:tbl>"#;
    let xml = format!(
        r#"<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:xfrm><a:ext cx="1" cy="5"/></p:xfrm><a:graphic><a:graphicData><a:tbl><a:tblGrid><a:gridCol w="1"/></a:tblGrid><a:tr h="5"><a:tc/></a:tr></a:tbl>{second}</a:graphicData></a:graphic></p:graphicFrame>"#
    );
    let out = change(xml.as_bytes(), 0..xml.len(), Change::Widths(&[2]))
        .unwrap()
        .unwrap();
    let text = std::str::from_utf8(&out).unwrap();
    assert!(text.contains(second));
    assert!(text.contains(r#"<a:gridCol w="2"/>"#));
}
