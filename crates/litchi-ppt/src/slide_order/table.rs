//! Structural edits of rectangular OfficeArt tables. Only the cell
//! anchors, grid dimensions and drawing counters need to change. The
//! original cell containers remain the owners of their formatting and text.
use super::{
    Error, Position, Refusal, Result, Transaction, blank, read_payload_u32 as word,
    records::Replacement,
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
    let mut edges = vec![start];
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
    duplicate: bool,
}

impl Part<'_> {
    fn line(&self) -> bool {
        self.rect[0] == self.rect[2] || self.rect[1] == self.rect[3]
    }
}

struct Grid<'a> {
    header: &'a [u8],
    parts: Vec<Part<'a>>,
    cells: Vec<&'a [u8]>,
    widths: Vec<i32>,
    heights: Vec<i32>,
    left: i16,
    top: i16,
}

impl<'a> Grid<'a> {
    fn read(group: &'a [u8], table: &TableShape) -> Result<Self> {
        let count = table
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
                // The group and its children must share axis directions.
                // A producer may store an explicit zero rotation.
                if options(opt)?.iter().any(|entry| {
                    u16::from_le_bytes([entry[0], entry[1]]) & 0x3fff == 4 && entry[2..] != [0; 4]
                }) {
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
        // The slide anchor and the group can have different origins. The
        // last cell ends at the group bound in child coordinates.
        let sizes = |mut sizes: Vec<i32>, total: i32| -> Result<Vec<i32>> {
            sizes.pop().ok_or_else(unsupported)?;
            let last = sizes
                .iter()
                .try_fold(total, |a, &n| a.checked_sub(n))
                .ok_or_else(unsupported)?;
            sizes.push(last);
            Ok(sizes)
        };
        let mut widths = sizes(table.column_widths(), width)?;
        let mut heights = sizes(table.row_heights(), height)?;
        let xs = edges(x, &widths)?;
        let ys = edges(y, &heights)?;
        let mut parts = Vec::new();
        let mut cells = vec![&[][..]; count];
        for child in children {
            let child = child?;
            if wire::record_type(child)? != SHAPE || wire::record_version(child)? != 15 {
                return Err(unsupported());
            }
            let sp = unique(child, &[FSP])?;
            if sp.len() != 16 || word(sp, 12)? != 0xa02 {
                return Err(unsupported());
            }
            let [x1, y1, x2, y2] = coordinates(wire::payload(unique(child, &[ANCHOR])?)?)?;
            let edge = |axis: &[i32], value| axis.binary_search(&value).map_err(|_| unsupported());
            let rect = [
                edge(&xs, x1)?,
                edge(&ys, y1)?,
                edge(&xs, x2)?,
                edge(&ys, y2)?,
            ];
            let [c, r, end, bottom] = rect;
            let part = Part {
                shape: child,
                rect,
                duplicate: false,
            };
            if c > end || r > bottom || (c == end && r == bottom) {
                return Err(unsupported());
            }
            if part.line() {
                let fields = wire::child_list(child)?;
                if wire::record_instance(sp)? != 20
                    || fields.len() != 3
                    || wire::record_type(fields[0])? != FSP
                    || wire::record_type(fields[1])? != 0xf00b
                    || wire::record_type(fields[2])? != ANCHOR
                {
                    return Err(unsupported());
                }
            } else {
                super::order::cell(child)?;
                if wire::record_instance(sp)? != 1
                    || table.cell_shape_id(r, c) != Some(word(sp, 8)?)
                    || table.cell_span(r, c) != Some((end - c, bottom - r))
                {
                    return Err(unsupported());
                }
                for row in r..bottom {
                    for col in c..end {
                        if !std::mem::replace(&mut cells[row * table.columns() + col], child)
                            .is_empty()
                        {
                            return Err(unsupported());
                        }
                    }
                }
            }
            parts.push(part);
        }
        if cells.iter().any(|s| s.is_empty()) {
            return Err(unsupported());
        }
        // Normalize all child anchors and FSPGR to the slide coordinate
        // system. Round cumulative edges so the final edge stays exact.
        for (sizes, extent, frame) in [
            (&mut widths, width, i32::from(short(12)) - i32::from(left)),
            (&mut heights, height, i32::from(short(14)) - i32::from(top)),
        ] {
            let (mut edge, mut previous) = (0i64, 0);
            for size in sizes {
                edge += i64::from(*size);
                let scaled =
                    ((edge * i64::from(frame) + i64::from(extent / 2)) / i64::from(extent)) as i32;
                *size = scaled - previous;
                previous = scaled;
            }
        }
        Ok(Self {
            header,
            parts,
            cells,
            widths,
            heights,
            left,
            top,
        })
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

// Inherit scalar formatting only. A picture or a complex shade array
// cannot be represented by copying just the fixed property entries.
fn inherit_style(neighbor: &[u8], style: &mut Vec<u8>) -> Result<()> {
    style.clear();
    if let Some(opt) = blank::find_nested(neighbor, &[0xf00b])? {
        for entry in options(opt)? {
            let id = u16::from_le_bytes([entry[0], entry[1]]);
            if (0x180..=0x1bf).contains(&(id & 0x3fff))
                && (id & 0xc000 != 0
                    || matches!(id, 0x186..=0x188 | 0x197)
                    || (id == 0x180 && !matches!(word(entry, 2)?, 0 | 4..=9)))
            {
                return Err(unsupported());
            }
            if matches!(id, 0x81..=0x88 | 0xbf | 0x180..=0x1bf | 0x1c0..=0x1c3 | 0x1cb..=0x1ce | 0x1ff)
            {
                style.extend_from_slice(entry);
            }
        }
    }
    Ok(())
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
            || refs.shape_ids.len() >= 1024
        {
            return Err(unsupported());
        }
        self.stage_records(Some(position), true, |view| {
            let record = view.slide.ok_or_else(unsupported)?.bytes;
            let document = view.document.ok_or_else(unsupported)?;
            rewrite(
                record,
                document,
                table,
                &refs.shape_ids,
                change,
                size,
                texts,
            )
        })?;
        if grows {
            blank::validate(&self.working)?;
        }
        Ok(())
    }
}

fn rewrite(
    slide: &[u8],
    document: &[u8],
    table: &TableShape,
    ids: &BTreeSet<u32>,
    change: TableChange,
    size: Option<i32>,
    texts: Option<&[&str]>,
) -> Result<Replacement> {
    use TableChange::*;
    let dg = unique(slide, &[DRAWING, DG])?;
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
    let mut selected = None;
    let mut offset = 8;
    for child in wire::children(group)? {
        let child = child?;
        if wire::record_type(child)? == GROUP {
            let header = wire::children(child)?
                .next()
                .transpose()?
                .ok_or_else(unsupported)?;
            if wire::shape_id_of(header)? == Some(table.id())
                && selected.replace((offset, child)).is_some()
            {
                return Err(unsupported());
            }
        }
        offset += child.len();
    }
    let (start, original) = selected.ok_or_else(unsupported)?;
    let mut grid = Grid::read(original, table)?;
    let old_count = grid.parts.len();
    let mut live = ids.clone();
    let mut parts = Vec::new();
    let mut inserted = None;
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
            for mut part in grid.parts.drain(..) {
                let [x, y, right, bottom] = part.rect;
                if right != x + 1 || bottom != y + 1 {
                    return Err(unsupported());
                }
                if (r..r + rows).contains(&y) && (c..c + columns).contains(&x) {
                    if (x, y) != (c, r) {
                        removable(part.shape, true)?;
                        live.remove(&wire::shape_id_of(part.shape)?.ok_or_else(unsupported)?);
                        continue;
                    }
                    part.rect = [c, r, c + columns, r + rows];
                }
                parts.push(part);
            }
        },
        InsertRow(pos) | InsertColumn(pos) | RemoveRow(pos) | RemoveColumn(pos) => {
            let insert = matches!(change, InsertRow(_) | InsertColumn(_));
            let row = matches!(change, InsertRow(_) | RemoveRow(_));
            let axis = usize::from(row);
            let sizes = if row {
                &mut grid.heights
            } else {
                &mut grid.widths
            };
            let end = sizes.len();
            let at = pos.get();
            // If the default would overflow the short slide anchor,
            // keep the native neighboring size for blank insertions.
            let size = size.or_else(|| {
                let seeds = texts?;
                let (default, edge) = if row {
                    (sizes[0], table.top() + table.height())
                } else {
                    (table.width() / end as i32, table.left() + table.width())
                };
                (!seeds.iter().all(|s| s.is_empty()) || edge + default <= i32::from(i16::MAX))
                    .then_some(default)
            });
            band(sizes, pos, insert, size)?;
            if insert {
                inserted = Some((row, at));
            }
            let mut borders = BTreeSet::new();
            for mut part in grid.parts.drain(..) {
                let line = part.line();
                let (lo, hi) = (part.rect[axis], part.rect[axis + 2]);
                if insert {
                    if !line && lo < at && at < hi {
                        return Err(split_merge());
                    }
                    // A cell-side line must still end at the corner of
                    // that cell. Give the new band its own segment.
                    if line && (lo == at || (hi == end && at == end)) {
                        let mut copy = Part {
                            duplicate: true,
                            ..part
                        };
                        copy.rect[axis] = at;
                        copy.rect[axis + 2] = at + usize::from(lo != hi);
                        parts.push(copy);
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
                        live.remove(&wire::shape_id_of(part.shape)?.ok_or_else(unsupported)?);
                        continue;
                    }
                }
                parts.push(part);
            }
        },
    }
    let xs = edges(i32::from(grid.left), &grid.widths)?;
    let ys = edges(i32::from(grid.top), &grid.heights)?;
    let (cols, rows) = (grid.widths.len(), grid.heights.len());
    if rows * cols > MAX_SLOTS {
        return Err(unsupported());
    }
    let added = inserted.map_or(0, |(row, _)| if row { cols } else { rows });
    let delta = (parts.len() + added) as i32 - old_count as i32;
    if ids
        .len()
        .checked_add_signed(delta as isize)
        .is_none_or(|n| n >= 1024)
    {
        return Err(unsupported());
    }
    let (updated, mut next) =
        blank::resize_drawing(document, u32::from(wire::record_instance(fdg)?), ids, delta)?;
    let mut payload = grid.header(xs[cols], ys[rows])?;
    let mut starts = [vec![false; cols], vec![false; rows]];
    let bounds = |[c, r, right, bottom]: [usize; 4]| [xs[c], ys[r], xs[right], ys[bottom]];
    let mut allocate = || {
        let id = next;
        if !live.insert(id) {
            return Err(unsupported());
        }
        next += 1;
        Ok(id)
    };
    if let Some((row, at)) = inserted {
        let texts = texts.unwrap_or_default();
        if texts.len() > added {
            return Err(invalid());
        }
        let mut style = Vec::new();
        for i in 0..added {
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
            let neighbor = r.min(table.rows() - 1) * table.columns() + c.min(table.columns() - 1);
            inherit_style(grid.cells[neighbor], &mut style)?;
            crate::writer::table::append_inserted_cell(
                &mut payload,
                allocate()?,
                text,
                bounds([c, r, c + 1, r + 1]),
                &style,
            )
            .map_err(|_| unsupported())?;
            starts[0][c] = true;
            starts[1][r] = true;
        }
    }
    for part in parts {
        if !part.line() {
            starts[0][part.rect[0]] = true;
            starts[1][part.rect[1]] = true;
        }
        // Both changed fields have fixed widths. Copy the shape once,
        // preserving the record headers and every other byte verbatim.
        payload.extend_from_slice(&part.shape[..wire::HEADER_LEN]);
        for field in wire::children(part.shape)? {
            let field = field?;
            match wire::record_type(field)? {
                ANCHOR => {
                    payload.extend_from_slice(&field[..wire::HEADER_LEN]);
                    for edge in bounds(part.rect) {
                        payload.extend(edge.to_le_bytes());
                    }
                },
                FSP if part.duplicate => {
                    payload.extend_from_slice(&field[..wire::HEADER_LEN]);
                    payload.extend(allocate()?.to_le_bytes());
                    payload.extend_from_slice(&field[wire::HEADER_LEN + 4..]);
                },
                _ => payload.extend_from_slice(field),
            }
        }
    }
    // Readers recover the logical grid from the distinct cell origins.
    if starts.iter().any(|axis| axis.contains(&false)) {
        return Err(split_merge());
    }
    let mut new_group = Vec::from(&group[8..start]);
    new_group.extend(wire::rebuild(original, &payload)?);
    new_group.extend(&group[start + original.len()..]);
    let new_dg = blank::replace_nested(dg, &[GROUP], &new_group)?;
    let fdg_fields = [
        count.checked_add_signed(delta).ok_or_else(invalid)?,
        *live.last().ok_or_else(unsupported)?,
    ]
    .map(u32::to_le_bytes)
    .concat();
    let new_dg = blank::replace_nested(&new_dg, &[FDG], &fdg_fields)?;
    Ok(Replacement {
        slide: Some(blank::replace_nested(
            slide,
            &[DRAWING, DG],
            wire::payload(&new_dg)?,
        )?),
        document: Some(updated),
    })
}
