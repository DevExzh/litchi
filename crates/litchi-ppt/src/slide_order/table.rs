//! Structural edits of rectangular OfficeArt tables. Only the cell
//! anchors, grid dimensions and drawing counters need to change. The
//! original cell containers remain the owners of their formatting and text.
use super::{
    DrawingChange, Error, Position, Refusal, Result, TableEdge, Transaction, blank,
    read_payload_u32 as word,
};
use crate::{RecordType, record_wire as wire, shapes::shape_enum::TableShape, text_edit::Target};
use std::collections::BTreeSet;

mod group;
pub(super) use group::{Scale, is_size, scale};
use group::{Site, scaled};
mod join;
pub(crate) mod metro;
mod reset;
mod run;
pub use run::TableRun;
mod rewrite;
use rewrite::rewrite;

/// A structural change to one native table. Coordinates are zero-based.
/// New rows and columns contain empty cells and use the size of the
/// following band, or of the last band when appending. Inserting inside
/// a merge extends it. In that case the columns share the original width.
/// Deleting the first row or column of a merge deletes its text.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TableChange {
    /// Insert a row before this position. The row count appends.
    InsertRow(Position),
    /// Insert a column before this position. The column count appends.
    InsertColumn(Position),
    /// Remove this row and its contents.
    RemoveRow(Position),
    /// Remove this column and its contents.
    RemoveColumn(Position),
    /// Join nonempty cells in row order, separating them by paragraph
    /// marks. Set a span back to one to split along existing grid lines.
    Merge {
        /// Top row of the merged cell.
        row: Position,
        /// Left column of the merged cell.
        column: Position,
        /// Number of rows covered, including the first row.
        rows: usize,
        /// Number of columns covered, including the first column.
        columns: usize,
    },
}

impl TableChange {
    /// Merges in the new row or column, given as zero-based anchor row,
    /// anchor column, width and height. Other changes yield no rectangles.
    pub fn inserted_merges(
        self,
        table: &TableShape,
    ) -> impl Iterator<Item = (usize, usize, usize, usize)> {
        let (row, at, end) = match self {
            Self::InsertRow(p) => (true, p.get(), table.rows()),
            Self::InsertColumn(p) => (false, p.get(), table.columns()),
            _ => (false, 0, 0),
        };
        table.merged_cells().filter_map(move |(r, c, w, h)| {
            let (start, depth, span) = if row { (r, h, w) } else { (c, w, h) };
            let neighbor = at.min(end.saturating_sub(1));
            if end == 0 || at > end || !(start..start + depth).contains(&neighbor) {
                return None;
            }
            // A crossing expands the old cell. Otherwise the new cell
            // takes only the neighboring span perpendicular to insertion.
            if start < at && at < start + depth {
                Some((r, c, w + usize::from(!row), h + usize::from(row)))
            } else if span == 1 {
                None
            } else if row {
                Some((at, c, w, 1))
            } else {
                Some((r, at, 1, h))
            }
        })
    }
}

impl TableShape {
    /// Whether an edge is covered across the entire grid and can be
    /// recovered only from PowerPoint's embedded DrawingML table.
    #[must_use]
    pub fn has_hidden_edges(&self) -> bool {
        self.embedded_grid == Some(true)
    }
}

pub(super) fn cell_ids(
    table: &TableShape,
    row: Position,
    column: Position,
    appearance: bool,
) -> Result<(u32, Option<u32>)> {
    let id = table
        .cell_shape_id(row.get(), column.get())
        .ok_or(Error::Refused(Refusal::UnsupportedElement {
            element: "table cell",
            reason: "the cell is covered by a merged cell",
        }))?;
    if appearance && table.has_hidden_edges() {
        return Err(Error::Refused(Refusal::UnsupportedElement {
            element: "table cell",
            reason: "formatting would lose a hidden table edge. Split the merged cells or format them in PowerPoint",
        }));
    }
    Ok((id, table.has_hidden_edges().then(|| table.id())))
}

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "table",
        reason: "table edits require a rectangular grid with identifiable edges and no dependent records",
    })
}

fn transformed() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "table",
        reason: "remove the rotation or flip from the table and its cells before changing the grid",
    })
}

fn split_merge() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "table",
        reason: "the area cuts an existing merged cell. Split it before editing this range",
    })
}

fn invalid() -> Error {
    Error::Refused(Refusal::InvalidElementValue {
        element: "table",
        reason: "the requested row, column or span is outside the editable grid",
    })
}

// Covered cells count towards the logical grid, dividers towards the drawing.
const MAX_SLOTS: usize = 1023;
const DRAWING: u16 = RecordType::PPDrawing as u16;
const DG: u16 = 0xf002;
const GROUP: u16 = 0xf003;
const SHAPE: u16 = 0xf004;
const FDG: u16 = 0xf008;
const FSP: u16 = 0xf00a;
const ANCHOR: u16 = 0xf00f;
const TEXT: u16 = 0xf00d;

fn unique<'a>(record: &'a [u8], path: &[u16]) -> Result<&'a [u8]> {
    blank::find_nested(record, path)?.ok_or_else(unsupported)
}

fn options(opt: &[u8]) -> Result<&[[u8; 6]]> {
    let count = usize::from(wire::record_instance(opt)?);
    wire::payload(opt)?
        .as_chunks::<6>()
        .0
        .get(..count)
        .ok_or_else(unsupported)
}

// The group and its cells must share axis directions. A producer may
// store an explicit rotation by whole turns (16.16 fixed-point degrees).
fn rotated(opt: &[u8]) -> Result<bool> {
    Ok(options(opt)?.iter().any(|entry| {
        let angle = i32::from_le_bytes([entry[2], entry[3], entry[4], entry[5]]);
        u16::from_le_bytes([entry[0], entry[1]]) & 0x3fff == 4 && angle % (360 << 16) != 0
    }))
}

fn coordinates(input: &[u8]) -> Result<[i32; 4]> {
    if input.len() != 16 {
        return Err(unsupported());
    }
    Ok([
        word(input, 0)? as i32,
        word(input, 4)? as i32,
        word(input, 8)? as i32,
        word(input, 12)? as i32,
    ])
}

fn edges(start: i32, sizes: &[i32]) -> Result<Vec<i32>> {
    let mut edges = Vec::with_capacity(sizes.len() + 1);
    edges.push(start);
    for &size in sizes {
        if size <= 0 {
            return Err(unsupported());
        }
        let next = edges
            .last()
            .and_then(|v| v.checked_add(size))
            .ok_or_else(invalid)?;
        edges.push(next);
    }
    Ok(edges)
}

// Index the physical shapes by grid edges. A merge has only one shape,
// and borders can be independent lines running along several cells.
#[derive(Clone, Copy)]
struct Part<'a> {
    shape: &'a [u8],
    rect: [usize; 4],
    anchor: usize,
}

impl Part<'_> {
    fn line(&self) -> bool {
        self.rect[0] == self.rect[2] || self.rect[1] == self.rect[3]
    }
}

struct Grid<'a> {
    header: &'a [u8],
    mirror: bool,
    xs: &'a [i32],
    ys: &'a [i32],
    widths: Vec<i32>,
    heights: Vec<i32>,
    frame: crate::client_anchor::Data,
    anchor: u16,
}

impl<'a> Grid<'a> {
    fn read(group: &'a [u8], table: &'a TableShape) -> Result<Self> {
        table
            .rows()
            .checked_mul(table.columns())
            .filter(|n| (1..=MAX_SLOTS).contains(n))
            .ok_or_else(unsupported)?;
        let mut children = wire::children(group)?;
        let header = children.next().transpose()?.ok_or_else(unsupported)?;
        let fields = wire::child_list(header)?;
        let fields = match fields.as_slice() {
            [fields @ .., client] if wire::record_type(client)? == 0xf011 => {
                for child in wire::children(client)? {
                    if !matches!(wire::record_type(child?)?, 0xbc3 | 0x41f) {
                        return Err(unsupported());
                    }
                }
                fields
            },
            fields => fields,
        };
        let (bounds, shape, properties, anchor) = match fields {
            [b, s, p, a] => (b, s, p, a),
            [b, s, opt, p, a] if wire::record_type(opt)? == 0xf00b => {
                if rotated(opt)? {
                    return Err(transformed());
                }
                (b, s, p, a)
            },
            _ => return Err(unsupported()),
        };
        let kind = wire::record_type(anchor)?;
        if shape.len() == 16 && word(shape, 12)? & 0xc0 != 0 {
            return Err(transformed());
        }
        if wire::record_type(header)? != SHAPE
            || wire::record_type(bounds)? != 0xf009
            || wire::record_type(shape)? != FSP
            || shape.len() != 16
            || !matches!((word(shape, 12)?, kind), (0x201, 0xf010) | (0x203, ANCHOR))
            || wire::record_type(properties)? != 0xf122
            || !matches!(wire::record_instance(properties)?, 2 | 3)
            || (kind == ANCHOR && anchor.len() != 24)
        {
            return Err(unsupported());
        }
        let [x, y, right, bottom] = coordinates(wire::payload(bounds)?)?;
        // Ungrouping promotes the child anchor to a full-width client anchor.
        let frame = crate::client_anchor::Data::parse(wire::payload(anchor)?, &Default::default())?;
        let width = right.checked_sub(x).ok_or_else(unsupported)?;
        let height = bottom.checked_sub(y).ok_or_else(unsupported)?;
        if width <= 0 || height <= 0 || frame.width() <= 0 || frame.height() <= 0 {
            return Err(unsupported());
        }
        let data = wire::payload(properties)?;
        let rows = table.rows();
        let mirror = wire::record_instance(properties)? == 3;
        let offset = if mirror { 18 } else { 12 };
        if mirror {
            metro::validate(data)?
        }
        let array = data
            .get(offset..offset + 6 + 4 * rows)
            .ok_or_else(unsupported)?;
        if (!mirror && data.len() != 18 + 4 * rows)
            || data[..7] != [0x9f, 3, 1, 0, 0, 0, 0xa0]
            || !matches!(data[7], 0x83 | 0xc3)
            || word(data, 8)? as usize != array.len()
            || array[..2] != (rows as u16).to_le_bytes()
            || u16::from_le_bytes([array[2], array[3]]) < rows as u16
            || array[4..6] != [4, 0]
        {
            return Err(unsupported());
        }
        let (xs, ys) = table.grid_edges();
        if xs.first() != Some(&x)
            || xs.last() != Some(&right)
            || ys.first() != Some(&y)
            || ys.last() != Some(&bottom)
        {
            return Err(unsupported());
        }
        Ok(Self {
            header,
            mirror,
            xs,
            ys,
            widths: table.column_widths(),
            heights: table.row_heights(),
            frame,
            anchor: kind,
        })
    }

    fn part(
        xs: &[i32],
        ys: &[i32],
        child: &'a [u8],
        table: &TableShape,
        occupied: &mut [bool],
    ) -> Result<Part<'a>> {
        if wire::record_type(child)? != SHAPE || wire::record_version(child)? != 15 {
            return Err(unsupported());
        }
        let sp = wire::children(child)?
            .next()
            .transpose()?
            .ok_or_else(unsupported)?;
        if sp.len() == 16 && word(sp, 12)? & 0xc0 != 0 {
            return Err(transformed());
        }
        if wire::record_type(sp)? != FSP || sp.len() != 16 || word(sp, 12)? != 0xa02 {
            return Err(unsupported());
        }
        if let Ok(Some(opt)) = blank::find_nested(child, &[0xf00b])
            && rotated(opt).unwrap_or(false)
        {
            return Err(transformed());
        }
        let anchor = wire::payload(unique(child, &[ANCHOR])?)?;
        let [x1, y1, x2, y2] = coordinates(anchor)?;
        let edge = |axis: &[i32], value| axis.binary_search(&value).map_err(|_| unsupported());
        let rect = [edge(xs, x1)?, edge(ys, y1)?, edge(xs, x2)?, edge(ys, y2)?];
        let [c, r, end, bottom] = rect;
        let part = Part {
            shape: child,
            rect,
            anchor: anchor.as_ptr() as usize - child.as_ptr() as usize,
        };
        if c > end || r > bottom || (c == end && r == bottom) {
            return Err(unsupported());
        }
        // PowerPoint places checksum and paragraph metadata around the
        // child anchor. A preceding text edit can leave only the latter.
        let extra = blank::find_nested(child, &[0xf122])?.is_some()
            || blank::find_nested(child, &[0xf011])?.is_some();
        if extra {
            let fields = wire::child_list(child)?;
            let [_, primary, tail @ ..] = fields.as_slice() else {
                return Err(unsupported());
            };
            if wire::record_type(primary)? != 0xf00b {
                return Err(unsupported());
            }
            let tail = match tail {
                [secondary, rest @ ..] if wire::record_type(secondary)? == 0xf122 => {
                    if options(secondary)?.iter().any(|p| {
                        !matches!(
                            u16::from_le_bytes([p[0], p[1]]),
                            0x1bf | 0x3bf | 0x1ff | 0xc3a9
                        )
                    }) {
                        return Err(unsupported());
                    }
                    rest
                },
                other => other,
            };
            let [anchor, tail @ ..] = tail else {
                return Err(unsupported());
            };
            if wire::record_type(anchor)? != ANCHOR {
                return Err(unsupported());
            }
            match tail {
                [] if part.line() => {},
                [body] if !part.line() && wire::record_type(body)? == TEXT => {},
                [client, body]
                    if !part.line()
                        && wire::record_type(client)? == 0xf011
                        && metro::cell_metadata(client)?
                        && wire::record_type(body)? == TEXT => {},
                _ => return Err(unsupported()),
            }
        }
        if part.line() {
            if wire::record_instance(sp)? != 20 {
                return Err(unsupported());
            }
            if !extra {
                let fields = wire::child_list(child)?;
                if fields.len() != 3
                    || wire::record_type(fields[1])? != 0xf00b
                    || wire::record_type(fields[2])? != ANCHOR
                {
                    return Err(unsupported());
                }
            }
        } else {
            if !extra {
                super::order::cell(child)?;
            }
            if wire::record_instance(sp)? != 1
                || table.cell_shape_id(r, c) != Some(word(sp, 8)?)
                || table.cell_span(r, c) != Some((end - c, bottom - r))
            {
                return Err(unsupported());
            }
            for row in r..bottom {
                for col in c..end {
                    if std::mem::replace(&mut occupied[row * table.columns() + col], true) {
                        return Err(unsupported());
                    }
                }
            }
        }
        Ok(part)
    }

    fn header(&self, right: i32, bottom: i32, scale: Scale) -> Result<Vec<u8>> {
        let (left, top) = (self.frame.left(), self.frame.top());
        let bounds = crate::Anchor::full(left, top, right, bottom)?
            .data()
            .to_bytes();
        let anchor = if let crate::client_anchor::Data::Small(rect) = self.frame {
            crate::Anchor::small(
                rect.left(),
                rect.top(),
                right.try_into().map_err(|_| invalid())?,
                bottom.try_into().map_err(|_| invalid())?,
            )?
            .data()
            .to_bytes()
        } else {
            bounds.clone()
        };
        let original = wire::payload(unique(self.header, &[0xf122])?)?;
        let offset = if self.mirror { 18 } else { 12 };
        let mut data = original[..offset + 6].to_vec();
        let n = self.heights.len() as u16;
        data[8..12].copy_from_slice(&(6 + 4 * u32::from(n)).to_le_bytes());
        data[offset..offset + 2].copy_from_slice(&n.to_le_bytes());
        data[offset + 2..offset + 4].copy_from_slice(&n.to_le_bytes());
        for v in &self.heights {
            data.extend(scaled(*v, scale[1]).to_le_bytes());
        }
        data.extend_from_slice(&original[offset + 6 + 4 * (self.ys.len() - 1)..]);
        let h = blank::replace_nested(self.header, &[0xf009], &bounds)?;
        let h = blank::replace_nested(&h, &[self.anchor], &anchor)?;
        blank::replace_nested(&h, &[0xf122], &data)
    }
}

impl Transaction {
    pub(crate) fn change_table(
        &mut self,
        target: Target,
        change: TableChange,
        size: Option<i32>,
        texts: Option<&[&str]>,
    ) -> Result<()> {
        self.change_table_at(target, &[], change, size, texts)
    }

    pub(crate) fn change_table_at(
        &mut self,
        target: Target,
        members: &[usize],
        change: TableChange,
        size: Option<i32>,
        texts: Option<&[&str]>,
    ) -> Result<()> {
        let position = target.slide();
        self.require_position(position)?;
        let pid = self.document.slides()?[position.get()].persist_id();
        let source = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == pid)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let presentation = self.working_presentation()?;
        let slide = presentation.slide_at(source)?.ok_or_else(unsupported)?;
        let site = Site::locate(&slide, target, members)?;
        let table = site.table;
        if let TableChange::Merge {
            row,
            column,
            rows,
            columns,
        } = change
            && table.cell_span(row.get(), column.get()) == Some((columns, rows))
        {
            return Ok(());
        }
        for tags in slide.record().find_children(RecordType::ProgTags) {
            for tag in &tags.children {
                let [name, data] = tag.children.as_slice() else {
                    return Err(unsupported());
                };
                if tag.record_type != RecordType::ProgBinaryTag
                    || name.record_type != RecordType::CString
                    || name.data.as_slice() != wire::utf16("___PPT10")
                    || data.record_type != RecordType::BinaryTagData
                {
                    return Err(unsupported());
                }
                let mut records = data.data.as_slice();
                let mut unknown = false;
                while !records.is_empty() {
                    // Slide flags, creation time and comments have no cell targets.
                    let kind = RecordType::from(wire::record_type(records)?);
                    if matches!(kind, RecordType::ExtTimeNode | RecordType::BuildList) {
                        return Err(Error::Refused(Refusal::UnsupportedElement {
                            element: "table",
                            reason: "slide timing may reference table cells. Edit the table in PowerPoint or remove the timing first",
                        }));
                    }
                    if !matches!(
                        kind,
                        RecordType::GridSpacing10Atom
                            | RecordType::SlideTime10Atom
                            | RecordType::Comment2000
                    ) {
                        // PowerPoint often puts a hash before the timing tree.
                        unknown = true;
                    }
                    records = &records[wire::HEADER_LEN + wire::payload(records)?.len()..];
                }
                if unknown {
                    return Err(unsupported());
                }
            }
        }
        let grows = matches!(
            change,
            TableChange::InsertRow(_) | TableChange::InsertColumn(_)
        );
        // A deletion can expose a covered cell and require new dividers.
        let allocate = grows
            || table.merged_cells().any(|(r, c, w, h)| match change {
                TableChange::RemoveRow(at) => r == at.get() && h > 1,
                TableChange::RemoveColumn(at) => c == at.get() && w > 1,
                TableChange::Merge { row, column, .. } => (r, c) == (row.get(), column.get()),
                _ => false,
            });
        if allocate {
            blank::validate(&self.working)?;
        }
        let mut drawings = slide
            .record()
            .children
            .iter()
            .filter(|record| record.record_type == RecordType::PPDrawing);
        let drawing = drawings.next().ok_or_else(unsupported)?;
        if drawings.next().is_some() {
            return Err(unsupported());
        }
        let count = super::records::check_drawing(&drawing.data, self.working.limits)?;
        let refs = super::scan_slide_relationships(slide.record())?;
        if !refs.connector_shape_ids.is_empty()
            || !refs.other_shape_reference_ids.is_empty()
            || !refs.unsupported_dependencies.is_empty()
            || refs.shape_ids.len() != count
            || (grows && refs.shape_ids.len() >= 1024)
        {
            return Err(unsupported());
        }
        self.stage_records(Some(position), true, |view| {
            let record = view.slide.ok_or_else(unsupported)?.bytes;
            let document = view.document.ok_or_else(unsupported)?;
            rewrite(record, document, &site, refs.shape_ids, change, size, texts)
        })?;
        if allocate {
            blank::validate(&self.working)?;
        }
        Ok(())
    }
}

fn selected_table(group: &[u8], id: u32) -> Result<&[u8]> {
    let mut selected = None;
    for child in wire::children(group)? {
        let child = child?;
        if wire::record_type(child)? == GROUP {
            let header = wire::children(child)?
                .next()
                .transpose()?
                .ok_or_else(unsupported)?;
            if wire::shape_id_of(header)? == Some(id) && selected.replace(child).is_some() {
                return Err(unsupported());
            }
        }
    }
    selected.ok_or_else(unsupported)
}

fn finish_group(payload: &mut Vec<u8>, owners: [&[u8]; 5]) -> Result<usize> {
    let [slide, _, _, _, original] = owners;
    let offset = |record: &[u8]| record.as_ptr() as usize - slide.as_ptr() as usize;
    let start = offset(original);
    let end = start + original.len();
    let new_end = payload.len();
    payload.extend_from_slice(&slide[end..]);
    for owner in owners {
        let at = offset(owner) + 4;
        let len =
            u32::try_from(owner.len() - original.len() + (new_end - start - wire::HEADER_LEN))
                .map_err(|_| invalid())?;
        payload[at..at + 4].copy_from_slice(&len.to_le_bytes());
    }
    Ok(new_end)
}

// Resize one axis only. Child and slide coordinates can have different
// origins and scales. Leave the other axis and its minimum heights intact.
fn resize_axis(
    header: &mut [u8],
    kind: u16,
    axis: usize,
    sizes: &[i32],
    scale: Scale,
) -> Result<Vec<i32>> {
    if sizes.iter().any(|&n| n <= 0) {
        return Err(invalid());
    }
    let offset = |kind| -> Result<usize> {
        let data = wire::payload(unique(header, &[kind])?)?;
        Ok(data.as_ptr() as usize - header.as_ptr() as usize)
    };
    let bounds = offset(0xf009)? + 8 + axis * 4;
    let anchor = offset(kind)?;
    let frame = crate::client_anchor::Data::parse(
        wire::payload(unique(header, &[kind])?)?,
        &Default::default(),
    )?;
    let row_array = offset(0xf122)?
        + if wire::record_instance(unique(header, &[0xf122])?)? == 3 {
            24
        } else {
            18
        };
    let start = [frame.left(), frame.top()][axis];
    let positions = edges(start, sizes)?;
    let last = *positions.last().ok_or_else(invalid)?;
    header[bounds - 8..bounds - 4].copy_from_slice(&start.to_le_bytes());
    header[bounds..bounds + 4].copy_from_slice(&last.to_le_bytes());
    let width = frame.encoded_len() / 4;
    let end = anchor + width * (2 + axis);
    if width == 2 && i16::try_from(last).is_err() {
        return Err(invalid());
    }
    header[end..end + width].copy_from_slice(&last.to_le_bytes()[..width]);
    if axis == 1 {
        for (dst, n) in header[row_array..].chunks_exact_mut(4).zip(sizes) {
            dst.copy_from_slice(&scaled(*n, scale[1]).to_le_bytes());
        }
    }
    Ok(positions)
}

fn missing_border() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "table border",
        reason: "no separate line covers exactly this edge. For a shared line, set border.horizontal or border.vertical on the table, or set the outer side on the table",
    })
}

// The cell's own stroke is independent of the divider shapes. Without
// an explicit fUsefLine override, the rectangle may inherit an outline.
fn may_have_outline(cell: &[u8]) -> Result<bool> {
    if let Some(opt) = blank::find_nested(cell, &[0xf00b])? {
        for field in options(opt)? {
            if u16::from_le_bytes([field[0], field[1]]) == 0x01ff {
                return Ok(word(field, 2)? & 0x0008_0008 != 0x0008_0000);
            }
        }
    }
    Ok(true)
}

// A physical border may span many cells. Account for every unit segment
// exactly once so overlapping lines, gaps and partial edits fail atomically.
pub(super) fn format_grid(
    slide: &[u8],
    table: &TableShape,
    cell: Option<(Position, Position)>,
    changes: &[DrawingChange],
    apply: &mut dyn FnMut(&[u8], &[DrawingChange]) -> Result<Vec<u8>>,
) -> Result<Vec<u8>> {
    format_at(
        slide,
        &Site {
            table,
            parents: Vec::new(),
            scale: [1.; 2],
        },
        cell,
        changes,
        apply,
    )
}

fn format_at(
    slide: &[u8],
    site: &Site<'_>,
    cell: Option<(Position, Position)>,
    changes: &[DrawingChange],
    apply: &mut dyn FnMut(&[u8], &[DrawingChange]) -> Result<Vec<u8>>,
) -> Result<Vec<u8>> {
    use TableEdge::*;
    let table = site.table;
    let drawing = unique(slide, &[DRAWING])?;
    let dg = unique(drawing, &[DG])?;
    let group = unique(dg, &[GROUP])?;
    let original = site.select(group)?;
    let mut grid = Grid::read(original, table)?;
    let (cols, rows) = (table.columns(), table.rows());
    let (left, top, right, bottom) = match cell {
        Some((r, c)) => {
            let (x, y) = (c.get(), r.get());
            if table.cell_span(y, x) != Some((1, 1)) {
                return Err(split_merge());
            }
            (x, y, x + 1, y + 1)
        },
        None => (0, 0, cols, rows),
    };
    let mut borders = [None; 6];
    let mut header = grid.header.to_vec();
    let mut resized = [None, None];
    let mut remaining = 0;
    let mut direct = Vec::new();
    for change in changes {
        let (edge, stroke) = match change {
            DrawingChange::TableBorder(edge, stroke) => (edge, stroke),
            DrawingChange::ResizeRow(pos, n) | DrawingChange::ResizeColumn(pos, n) => {
                let row = matches!(change, DrawingChange::ResizeRow(..));
                let sizes = if row {
                    &mut grid.heights
                } else {
                    &mut grid.widths
                };
                let current = sizes.get_mut(pos.get()).ok_or_else(invalid)?;
                if *current == *n && row && !grid.mirror {
                    let data = wire::payload(unique(&header, &[0xf122])?)?;
                    let at = data.as_ptr() as usize - header.as_ptr() as usize + 18;
                    if word(data, 18 + pos.get() * 4)? as i32 != scaled(*n, site.scale[1]) {
                        for (dst, height) in header[at..].chunks_exact_mut(4).zip(&grid.heights) {
                            dst.copy_from_slice(&scaled(*height, site.scale[1]).to_le_bytes());
                        }
                    }
                } else if *current != *n {
                    *current = *n;
                    let axis = usize::from(row);
                    resized[axis] = Some(resize_axis(
                        &mut header,
                        grid.anchor,
                        axis,
                        sizes,
                        site.scale,
                    )?);
                }
                continue;
            },
            DrawingChange::ColumnWidths(widths) => {
                if widths.len() != cols {
                    return Err(invalid());
                }
                if widths != &grid.widths {
                    resized[0] = Some(resize_axis(
                        &mut header,
                        grid.anchor,
                        0,
                        widths,
                        site.scale,
                    )?);
                    grid.widths.copy_from_slice(widths);
                }
                continue;
            },
            DrawingChange::RowHeight(height) => {
                if grid.heights.iter().any(|n| n != height) {
                    grid.heights.fill(*height);
                    resized[1] = Some(resize_axis(
                        &mut header,
                        grid.anchor,
                        1,
                        &grid.heights,
                        site.scale,
                    )?);
                }
                continue;
            },
            _ => {
                direct.push(change.clone());
                continue;
            },
        };
        let edges = match edge {
            All if cell.is_none() => &[Left, Top, Right, Bottom, Horizontal, Vertical][..],
            All => &[Left, Top, Right, Bottom],
            _ => std::slice::from_ref(edge),
        };
        for &side in edges {
            let count = match side {
                Left | Right => bottom - top,
                Top | Bottom => right - left,
                Horizontal => cols * (bottom - top - 1),
                Vertical => rows * (right - left - 1),
                All => unreachable!(),
            };
            if (count == 0 && *edge != All) || borders[side as usize].replace(*stroke).is_some() {
                return Err(invalid());
            }
            remaining += count;
        }
    }
    let start = original.as_ptr() as usize - slide.as_ptr() as usize;
    let mut out = slide[..start + wire::HEADER_LEN].to_vec();
    let requested_size = resized.iter().any(Option::is_some);
    if grid.mirror && requested_size && !table.has_hidden_edges() && site.parents.is_empty() {
        wire::drop_metro_blob(&mut header, 0)?;
    } else if grid.mirror && requested_size {
        header = metro::update(
            &header,
            table,
            metro::Layout {
                widths: &grid.widths,
                heights: &grid.heights,
                merges: &[],
                change: None,
                texts: &[],
                scale: site.scale,
            },
        )?;
    }
    if cell.is_none() && !direct.is_empty() {
        out.extend(apply(&header, &direct)?);
    } else {
        out.extend(header);
    }
    let mut occupied = [false; MAX_SLOTS];
    let mut painted = BTreeSet::new();
    let vertical = |col| {
        if col == left {
            Left
        } else if col == right {
            Right
        } else {
            Vertical
        }
    };
    let horizontal = |row| {
        if row == top {
            Top
        } else if row == bottom {
            Bottom
        } else {
            Horizontal
        }
    };
    let requested = |edge: TableEdge| borders[edge as usize].is_some();
    let mut outlined = false;
    for child in wire::children(original)?.skip(1) {
        let child = child?;
        let part = Grid::part(grid.xs, grid.ys, child, table, &mut occupied)?;
        let [x, y, end, base] = part.rect;
        let mut resized_child;
        let child = if resized.iter().any(Option::is_some) {
            resized_child = child.to_vec();
            for (i, edge) in part.rect.iter().enumerate() {
                if let Some(axis) = &resized[i % 2] {
                    let at = part.anchor + 4 * i;
                    resized_child[at..at + 4].copy_from_slice(&axis[*edge].to_le_bytes());
                }
            }
            resized_child.as_slice()
        } else {
            child
        };
        if !part.line() {
            let touches =
                (y < bottom && base > top && (requested(vertical(x)) || requested(vertical(end))))
                    || (x < right
                        && end > left
                        && (requested(horizontal(y)) || requested(horizontal(base))));
            outlined |= touches && may_have_outline(child)?;
            if cell.is_some() && (x, y) == (left, top) && !direct.is_empty() {
                out.extend(apply(child, &direct)?);
            } else {
                out.extend(child);
            }
            continue;
        }
        let (edge, line, from, to, lo, hi) = if x == end {
            (vertical(x), x, y, base, top, bottom)
        } else {
            (horizontal(y), y, x, end, left, right)
        };
        // A labelled shape or an arrow can lie on a grid edge without
        // belonging to it. Never resize it or overwrite its stroke.
        if resized.iter().any(Option::is_some) || borders[edge as usize].is_some() {
            for opt in options(unique(child, &[0xf00b])?)? {
                let id = u16::from_le_bytes([opt[0], opt[1]]) & 0x3fff;
                if matches!(id, 0x01d0 | 0x01d1 | 0x0380 | 0x0381) && word(opt, 2)? != 0 {
                    return Err(unsupported());
                }
            }
        }
        let Some(stroke) = borders[edge as usize].filter(|_| from < hi && to > lo) else {
            out.extend(child);
            continue;
        };
        if from < lo || to > hi || (from..to).any(|i| !painted.insert((x == end, line, i))) {
            return Err(missing_border());
        }
        remaining = remaining
            .checked_sub(to - from)
            .ok_or_else(missing_border)?;
        use crate::odraw::prop::Id;
        use DrawingChange::{Line, Scalar};
        let edits = match stroke {
            None => &[Line(None)][..],
            Some((rgb, width, dash)) => &[
                Line(Some(rgb)),
                Scalar(Id::LineWidth, width),
                Scalar(Id::LineDashing, i32::from(dash)),
            ][..],
        };
        out.extend(apply(child, edits)?);
    }
    if remaining != 0 {
        return Err(missing_border());
    }
    if outlined {
        return Err(Error::Refused(Refusal::UnsupportedElement {
            element: "table border",
            reason: "a cell rectangle also draws an outline along the selected edge",
        }));
    }
    if occupied[..rows * cols].contains(&false) {
        return Err(unsupported());
    }
    if grid.mirror && borders.iter().any(Option::is_some) && out[start..] != *original {
        // PowerPoint imports cached borders over edited divider strokes.
        // Use the same invalidation as a native cell appearance edit.
        if table.has_hidden_edges() {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "table border",
                reason: "split the merged cells before formatting a hidden table edge",
            }));
        }
        wire::drop_metro_blob(&mut out, start + wire::HEADER_LEN)?;
    }
    site.finish(&mut out, [slide, drawing, dg, group, original])?;
    Ok(out)
}
