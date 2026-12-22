//! Structural edits of rectangular OfficeArt tables. Only the cell
//! anchors, grid dimensions and drawing counters need to change. The
//! original cell containers remain the owners of their formatting and text.
use super::{
    DrawingChange, Error, Position, Refusal, Result, TableEdge, Transaction, blank,
    read_payload_u32 as word, records::Replacement,
};
use crate::{RecordType, record_wire as wire, shapes::shape_enum::TableShape, text_edit::Target};
use std::collections::BTreeSet;

/// A structural change to one native table. Coordinates are zero-based.
/// New rows and columns contain empty cells and use the size of the
/// following band, or of the last band when appending.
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
    /// Expand one cell over empty neighbors. Every row and column must
    /// still have a visible starting edge elsewhere in the grid.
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

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "table",
        reason: "table edits require a rectangular grid with identifiable edges and no dependent records",
    })
}

fn split_merge() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "table",
        reason: "the edit would split a merged cell or hide a grid edge",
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
    xs: &'a [i32],
    ys: &'a [i32],
    widths: Vec<i32>,
    heights: Vec<i32>,
    left: i16,
    top: i16,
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
        let (bounds, shape, properties, anchor) = match fields.as_slice() {
            [b, s, p, a] => (b, s, p, a),
            [b, s, opt, p, a] if wire::record_type(opt)? == 0xf00b => {
                if rotated(opt)? {
                    return Err(unsupported());
                }
                (b, s, p, a)
            },
            _ => return Err(unsupported()),
        };
        if wire::record_type(header)? != SHAPE
            || wire::record_type(bounds)? != 0xf009
            || wire::record_type(shape)? != FSP
            || shape.len() != 16
            // Group and anchor only. In particular, neither flip flag may be set.
            || word(shape, 12)? != 0x201
            || wire::record_type(properties)? != 0xf122
            || wire::record_instance(properties)? != 2
            || wire::record_type(anchor)? != 0xf010
            || anchor.len() != 16
        {
            return Err(unsupported());
        }
        let [x, y, right, bottom] = coordinates(wire::payload(bounds)?)?;
        let short = |n: usize| i16::from_le_bytes([anchor[n], anchor[n + 1]]);
        let (top, left) = (short(8), short(10));
        let width = right.checked_sub(x).ok_or_else(unsupported)?;
        let height = bottom.checked_sub(y).ok_or_else(unsupported)?;
        if width <= 0 || height <= 0 || short(12) <= left || short(14) <= top {
            return Err(unsupported());
        }
        let data = wire::payload(properties)?;
        let rows = table.rows();
        if data.len() != 18 + 4 * rows
            || data[..7] != [0x9f, 3, 1, 0, 0, 0, 0xa0]
            || !matches!(data[7], 0x83 | 0xc3)
            || word(data, 8)? as usize != data.len() - 12
            || data[12..14] != (rows as u16).to_le_bytes()
            || u16::from_le_bytes([data[14], data[15]]) < rows as u16
            || data[16..18] != [4, 0]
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
            xs,
            ys,
            widths: table.column_widths(),
            heights: table.row_heights(),
            left,
            top,
        })
    }

    fn part(
        xs: &[i32],
        ys: &[i32],
        child: &'a [u8],
        table: &TableShape,
        occupied: &mut [bool],
        formatting: bool,
    ) -> Result<Part<'a>> {
        if wire::record_type(child)? != SHAPE || wire::record_version(child)? != 15 {
            return Err(unsupported());
        }
        let sp = wire::children(child)?
            .next()
            .transpose()?
            .ok_or_else(unsupported)?;
        if wire::record_type(sp)? != FSP || sp.len() != 16 || word(sp, 12)? != 0xa02 {
            return Err(unsupported());
        }
        if let Ok(Some(opt)) = blank::find_nested(child, &[0xf00b])
            && rotated(opt).unwrap_or(false)
        {
            return Err(unsupported());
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
        // Formatting keeps every child. PowerPoint sometimes puts extra
        // fill or group flags between the primary properties and anchor.
        let extra = formatting && blank::find_nested(child, &[0xf122])?.is_some();
        if extra {
            let fields = wire::child_list(child)?;
            if fields.len() != 4 + usize::from(!part.line())
                || wire::record_type(fields[1])? != 0xf00b
                || wire::record_type(fields[2])? != 0xf122
                || wire::record_type(fields[3])? != ANCHOR
                || (!part.line() && wire::record_type(fields[4])? != TEXT)
                || options(fields[2])?
                    .iter()
                    .any(|p| !matches!(u16::from_le_bytes([p[0], p[1]]), 0x1bf | 0x3bf))
            {
                return Err(unsupported());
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

    fn header(&self, right: i32, bottom: i32) -> Result<Vec<u8>> {
        let right = i16::try_from(right).map_err(|_| invalid())?;
        let bottom = i16::try_from(bottom).map_err(|_| invalid())?;
        let bounds = [self.left, self.top, right, bottom]
            .map(|v| i32::from(v).to_le_bytes())
            .concat();
        let anchor = [self.top, self.left, right, bottom]
            .map(i16::to_le_bytes)
            .concat();
        let mut data = wire::payload(unique(self.header, &[0xf122])?)?[..18].to_vec();
        let n = self.heights.len() as u16;
        data[8..12].copy_from_slice(&(6 + 4 * u32::from(n)).to_le_bytes());
        data[12..14].copy_from_slice(&n.to_le_bytes());
        data[14..16].copy_from_slice(&n.to_le_bytes());
        for v in &self.heights {
            data.extend(v.to_le_bytes());
        }
        let h = blank::replace_nested(self.header, &[0xf009], &bounds)?;
        let h = blank::replace_nested(&h, &[0xf010], &anchor)?;
        blank::replace_nested(&h, &[0xf122], &data)
    }
}

fn band(sizes: &mut Vec<i32>, pos: Position, insert: bool, size: Option<i32>) -> Result<()> {
    let index = pos.get();
    if insert && index <= sizes.len() && sizes.len() < crate::writer::MAX_TABLE_DIMENSION {
        sizes.insert(index, size.unwrap_or(sizes[index.min(sizes.len() - 1)]));
    } else if !insert && index < sizes.len() && sizes.len() > 1 {
        sizes.remove(index);
    } else {
        return Err(invalid());
    }
    Ok(())
}

// Inherit scalar formatting only. A picture, pattern, texture or complex
// shade array cannot be represented by copying the fixed property
// entries, so such a fill is left at its default, as for a plain new
// cell, while margins and lines are still copied.
fn inherit_style(neighbor: &[u8], style: &mut Vec<u8>) {
    style.clear();
    let Some(entries) = blank::find_nested(neighbor, &[0xf00b])
        .ok()
        .flatten()
        .and_then(|opt| options(opt).ok())
    else {
        return;
    };
    let id = |entry: &[u8; 6]| u16::from_le_bytes([entry[0], entry[1]]);
    let fill = |id: u16| (0x180..=0x1bf).contains(&(id & 0x3fff));
    let faithful = !entries.iter().any(|entry| {
        let id = id(entry);
        let value = u32::from_le_bytes([entry[2], entry[3], entry[4], entry[5]]);
        fill(id)
            && (id & 0xc000 != 0
                || matches!(id, 0x186..=0x188 | 0x197)
                || (id == 0x180 && !matches!(value, 0 | 4..=9)))
    });
    for entry in entries {
        let id = id(entry);
        if (faithful || !fill(id))
            && matches!(id, 0x81..=0x88 | 0xbf | 0x180..=0x1bf | 0x1c0..=0x1c3 | 0x1cb..=0x1ce | 0x1ff)
        {
            style.extend_from_slice(entry);
        }
    }
}

/// Reject dependencies on a disappearing cell, including hidden text in
/// the merge area. Ordinary removal intentionally removes its text.
fn removable(cell: &[u8], merge: bool) -> Result<()> {
    let body = unique(cell, &[TEXT])?;
    for record in wire::children(body)? {
        let record = record?;
        let kind = RecordType::from(wire::record_type(record)?);
        match kind {
            RecordType::TextBytesAtom | RecordType::TextCharsAtom if merge && record.len() != 8 => {
                return Err(Error::Refused(Refusal::UnsupportedElement {
                    element: "table cell",
                    reason: "clear covered cells before merging",
                }));
            },
            RecordType::TextHeaderAtom
            | RecordType::TextBytesAtom
            | RecordType::TextCharsAtom
            | RecordType::TextRulerAtom
            | RecordType::StyleTextPropAtom => {},
            _ => return Err(unsupported()),
        }
    }
    Ok(())
}

impl Transaction {
    pub(crate) fn change_table(
        &mut self,
        target: Target,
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
        let table = slide
            .shapes()?
            .get(target.shape().get())
            .and_then(crate::shapes::ShapeEnum::as_table)
            .ok_or_else(unsupported)?;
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
                while !records.is_empty() {
                    // Slide flags, creation time and comments have no cell targets.
                    if !matches!(
                        RecordType::from(wire::record_type(records)?),
                        RecordType::GridSpacing10Atom
                            | RecordType::SlideTime10Atom
                            | RecordType::Comment2000
                    ) {
                        return Err(unsupported());
                    }
                    records = &records[wire::HEADER_LEN + wire::payload(records)?.len()..];
                }
            }
        }
        let grows = matches!(
            change,
            TableChange::InsertRow(_) | TableChange::InsertColumn(_)
        );
        if grows {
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
            rewrite(record, document, table, refs.shape_ids, change, size, texts)
        })?;
        if grows {
            blank::validate(&self.working)?;
        }
        Ok(())
    }
}

fn selected_table<'a>(group: &'a [u8], table: &TableShape) -> Result<&'a [u8]> {
    let mut selected = None;
    for child in wire::children(group)? {
        let child = child?;
        if wire::record_type(child)? == GROUP {
            let header = wire::children(child)?
                .next()
                .transpose()?
                .ok_or_else(unsupported)?;
            if wire::shape_id_of(header)? == Some(table.id()) && selected.replace(child).is_some() {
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
fn resize_axis(header: &mut [u8], axis: usize, sizes: &[i32]) -> Result<Vec<i32>> {
    if sizes.iter().any(|&n| n <= 0) {
        return Err(invalid());
    }
    let offset = |kind| -> Result<usize> {
        let data = wire::payload(unique(header, &[kind])?)?;
        Ok(data.as_ptr() as usize - header.as_ptr() as usize)
    };
    let bounds = offset(0xf009)? + 8 + axis * 4;
    let anchor = offset(0xf010)? + (1 - axis) * 2;
    let end = offset(0xf010)? + 4 + axis * 2;
    let row_array = offset(0xf122)? + 18;
    let start = i16::from_le_bytes([header[anchor], header[anchor + 1]]);
    let positions = edges(i32::from(start), sizes)?;
    let last = *positions.last().ok_or_else(invalid)?;
    let far = i16::try_from(last).map_err(|_| invalid())?;
    header[bounds - 8..bounds - 4].copy_from_slice(&i32::from(start).to_le_bytes());
    header[bounds..bounds + 4].copy_from_slice(&last.to_le_bytes());
    header[end..end + 2].copy_from_slice(&far.to_le_bytes());
    if axis == 1 {
        for (dst, n) in header[row_array..].chunks_exact_mut(4).zip(sizes) {
            dst.copy_from_slice(&n.to_le_bytes());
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
    use TableEdge::*;
    let drawing = unique(slide, &[DRAWING])?;
    let dg = unique(drawing, &[DG])?;
    let group = unique(dg, &[GROUP])?;
    let original = selected_table(group, table)?;
    let grid = Grid::read(original, table)?;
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
            DrawingChange::ColumnWidths(widths) => {
                if widths.len() != cols {
                    return Err(invalid());
                }
                if widths != &grid.widths {
                    resized[0] = Some(resize_axis(&mut header, 0, widths)?);
                }
                continue;
            },
            DrawingChange::RowHeight(height) => {
                if grid.heights.iter().any(|n| n != height) {
                    resized[1] = Some(resize_axis(&mut header, 1, &vec![*height; rows])?);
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
        let part = Grid::part(grid.xs, grid.ys, child, table, &mut occupied, true)?;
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
    finish_group(&mut out, [slide, drawing, dg, group, original])?;
    Ok(out)
}

fn rewrite(
    slide: &[u8],
    document: &[u8],
    table: &TableShape,
    mut ids: BTreeSet<u32>,
    change: TableChange,
    size: Option<i32>,
    texts: Option<&[&str]>,
) -> Result<Replacement> {
    use TableChange::*;
    let drawing = unique(slide, &[DRAWING])?;
    let dg = unique(drawing, &[DG])?;
    let fdg = unique(dg, &[FDG])?;
    let group = unique(dg, &[GROUP])?;
    // Some producers count only the patriarch and its descendants,
    // excluding the separate background shape. Keep their convention.
    let count = word(fdg, 8)?;
    if fdg.len() != 16
        || (count as usize != ids.len()
            && (count.checked_add(1) != Some(ids.len() as u32)
                || word(unique(dg, &[SHAPE, FSP])?, 12)? & 0x400 == 0))
    {
        return Err(unsupported());
    }
    let original = selected_table(group, table)?;
    let mut grid = Grid::read(original, table)?;
    let mut inserted = None;
    let mut templates = Vec::new();
    let mut removed = Vec::new();
    let mut occupied = [false; MAX_SLOTS];
    let slots = table.rows() * table.columns();
    match change {
        Merge {
            row,
            column,
            rows,
            columns,
        } => {
            let (r, c) = (row.get(), column.get());
            if rows == 0
                || columns == 0
                || rows > table.rows().saturating_sub(r)
                || columns > table.columns().saturating_sub(c)
            {
                return Err(invalid());
            }
        },
        InsertRow(pos) | InsertColumn(pos) | RemoveRow(pos) | RemoveColumn(pos) => {
            let insert = matches!(change, InsertRow(_) | InsertColumn(_));
            let row = matches!(change, InsertRow(_) | RemoveRow(_));
            let sizes = if row {
                &mut grid.heights
            } else {
                &mut grid.widths
            };

            let at = pos.get();
            // If the default would overflow the short slide anchor,
            // keep the native neighboring size for blank insertions.
            let size = size.or_else(|| {
                let seeds = texts?;
                let (default, edge) = if row {
                    (sizes[0], table.top() + table.height())
                } else {
                    (
                        table.width() / sizes.len() as i32,
                        table.left() + table.width(),
                    )
                };
                (!seeds.iter().all(|s| s.is_empty()) || edge + default <= i32::from(i16::MAX))
                    .then_some(default)
            });
            band(sizes, pos, insert, size)?;
            if insert {
                inserted = Some((row, at));
                templates.resize(if row { table.columns() } else { table.rows() }, &[][..]);
            }
        },
    }
    let xs = edges(i32::from(grid.left), &grid.widths)?;
    let ys = edges(i32::from(grid.top), &grid.heights)?;
    let (cols, rows) = (grid.widths.len(), grid.heights.len());
    if rows * cols > MAX_SLOTS {
        return Err(unsupported());
    }
    let added = templates.len();
    // All records below are slices of the original slide. Build the
    // replacement once and patch the lengths of its enclosing containers.
    let offset = |record: &[u8]| record.as_ptr() as usize - slide.as_ptr() as usize;
    let start = offset(original);
    let end = start + original.len();
    let header = grid.header(xs[cols], ys[rows])?;
    // Room for the slide plus a typical new cell container per added cell.
    let mut payload = Vec::with_capacity(slide.len() + added * 160);
    payload.extend_from_slice(&slide[..start + wire::HEADER_LEN]);
    payload.extend(header);
    let mut starts = [false; MAX_SLOTS + 1];
    let (columns_seen, rows_seen) = starts[..cols + rows].split_at_mut(cols);
    let bounds = |[c, r, right, bottom]: [usize; 4]| [xs[c], ys[r], xs[right], ys[bottom]];
    let children_start = payload.len();
    let mut line_ids = Vec::new();
    let mut emit = |part: Part<'_>, duplicate: bool| {
        if !part.line() {
            columns_seen[part.rect[0]] = true;
            rows_seen[part.rect[1]] = true;
        }
        // Both changed fields have fixed widths. Copy the shape once,
        // preserving the record headers and every other byte verbatim.
        let at = payload.len();
        payload.extend_from_slice(part.shape);
        let shape = &mut payload[at..];
        for (edge, dst) in bounds(part.rect)
            .into_iter()
            .zip(shape[part.anchor..].chunks_exact_mut(4))
        {
            dst.copy_from_slice(&edge.to_le_bytes());
        }
        if duplicate {
            // Fill new line IDs once the number of added shapes is known.
            line_ids.push(at + 16);
        }
    };
    let mut borders = BTreeSet::new();
    for child in wire::children(original)?.skip(1) {
        let mut part = Grid::part(grid.xs, grid.ys, child?, table, &mut occupied, false)?;
        match change {
            Merge {
                row,
                column,
                rows,
                columns,
            } => {
                let (r, c) = (row.get(), column.get());
                let [x, y, right, bottom] = part.rect;
                if right != x + 1 || bottom != y + 1 {
                    return Err(unsupported());
                }
                if (r..r + rows).contains(&y) && (c..c + columns).contains(&x) {
                    if (x, y) != (c, r) {
                        removable(part.shape, true)?;
                        removed.push(word(part.shape, 16)?);
                        continue;
                    }
                    part.rect = [c, r, c + columns, r + rows];
                }
            },
            InsertRow(pos) | InsertColumn(pos) | RemoveRow(pos) | RemoveColumn(pos) => {
                let insert = inserted.is_some();
                let row = matches!(change, InsertRow(_) | RemoveRow(_));
                let axis = usize::from(row);
                let end = if row { table.rows() } else { table.columns() };
                let at = pos.get();
                let line = part.line();
                let (lo, hi) = (part.rect[axis], part.rect[axis + 2]);
                if insert {
                    if !line && lo < at && at < hi {
                        return Err(split_merge());
                    }
                    if !line && (lo..hi).contains(&at.min(end - 1)) {
                        templates[part.rect[1 - axis]..part.rect[3 - axis]].fill(part.shape);
                    }
                    // A cell-side line must still end at the corner of
                    // that cell. Give the new band its own segment.
                    if line && (lo == at || (hi == end && at == end)) {
                        let mut copy = part;
                        copy.rect[axis] = at;
                        copy.rect[axis + 2] = at + usize::from(lo != hi);
                        emit(copy, true);
                    }
                    part.rect[axis] += usize::from(lo >= at);
                    part.rect[axis + 2] += usize::from(hi > at || lo == at);
                } else {
                    if !line
                        && lo <= at
                        && at < hi
                        && hi - lo > 1
                        && part.rect[3 - axis] - part.rect[1 - axis] > 1
                    {
                        return Err(split_merge());
                    }
                    part.rect[axis] -= usize::from(lo > at);
                    part.rect[axis + 2] -= usize::from(hi > at);
                    // Collapse only identical dividers at the join. Distinct
                    // line styles keep their original stacking order.
                    if (lo == at && hi == at + 1)
                        || (lo == hi
                            && (at..=at + 1).contains(&lo)
                            && !borders.insert((part.rect, unique(part.shape, &[0xf00b])?)))
                    {
                        if !line {
                            removable(part.shape, false)?;
                        }
                        removed.push(word(part.shape, 16)?);
                        continue;
                    }
                }
            },
        }
        emit(part, false);
    }
    if occupied[..slots].contains(&false) {
        return Err(unsupported());
    }
    let delta = (added + line_ids.len()) as i32 - removed.len() as i32;
    if ids
        .len()
        .checked_add_signed(delta as isize)
        .is_none_or(|n| delta > 0 && n >= 1024)
    {
        return Err(unsupported());
    }
    let (updated, mut next) = blank::resize_drawing(
        document,
        u32::from(wire::record_instance(fdg)?),
        blank::Resize::Table(&ids, delta),
    )?;
    for id in removed {
        ids.remove(&id);
    }
    let mut allocate = || {
        let id = next;
        if !ids.insert(id) {
            return Err(unsupported());
        }
        next += 1;
        Ok(id)
    };
    if let Some((row, at)) = inserted {
        let new_cells = payload.len();
        let texts = texts.unwrap_or_default();
        if texts.len() > added {
            return Err(invalid());
        }
        let mut style = Vec::new();
        for (i, template) in templates.into_iter().enumerate() {
            let (c, r) = if row { (i, at) } else { (at, i) };
            let text = texts
                .get(if row { i } else { 0 })
                .copied()
                .unwrap_or_default();
            if text.contains('\0') {
                return Err(invalid());
            }
            crate::text_edit::check_slide_text_bytes(if text.is_ascii() {
                text.len()
            } else {
                text.encode_utf16().count() * 2
            })?;
            inherit_style(template, &mut style);
            crate::writer::table::append_inserted_cell(
                &mut payload,
                allocate()?,
                text,
                bounds([c, r, c + 1, r + 1]),
                &style,
            )
            .map_err(|_| unsupported())?;
            columns_seen[c] = true;
            rows_seen[r] = true;
        }
        for at in line_ids {
            payload[at..at + 4].copy_from_slice(&allocate()?.to_le_bytes());
        }
        // Put new cells first in wire order so the existing dividers
        // are drawn on top. All line IDs have already been patched.
        payload[children_start..].rotate_left(new_cells - children_start);
    }
    // Readers recover the logical grid from the distinct cell origins.
    if starts[..cols + rows].contains(&false) {
        return Err(split_merge());
    }
    let new_end = finish_group(&mut payload, [slide, drawing, dg, group, original])?;
    let at = offset(fdg) + wire::HEADER_LEN;
    let at = if at >= end { at - end + new_end } else { at };
    payload[at..at + 4].copy_from_slice(
        &count
            .checked_add_signed(delta)
            .ok_or_else(invalid)?
            .to_le_bytes(),
    );
    payload[at + 4..at + 8].copy_from_slice(&ids.last().ok_or_else(unsupported)?.to_le_bytes());
    Ok(Replacement {
        slide: Some(payload),
        document: Some(updated),
    })
}
