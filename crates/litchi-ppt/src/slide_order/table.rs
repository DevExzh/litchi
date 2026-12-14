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
        reason: "table structure needs an unscaled rectangular grid of independent cell shapes without divider lines or dependent records",
    })
}

fn invalid() -> Error {
    Error::Refused(Refusal::InvalidElementValue {
        element: "table",
        reason: "the requested row, column or span is outside the editable grid",
    })
}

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

fn edges(sizes: &[i32]) -> Result<Vec<i32>> {
    let mut edges = vec![0i32];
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

/// The first child owns the group box, the row-size array and the slide
/// anchor. An independent line shape or a displaced cell is not a grid slot.
struct Grid<'a> {
    header: &'a [u8],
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
            .filter(|n| (1..1024).contains(n))
            .ok_or_else(unsupported)?;
        let mut children = wire::children(group)?;
        let header = children.next().transpose()?.ok_or_else(unsupported)?;
        let fields = wire::child_list(header)?;
        let [bounds, shape, properties, anchor] = fields.as_slice() else {
            return Err(unsupported());
        };
        if wire::record_type(header)? != SHAPE
            || wire::record_type(bounds)? != 0xf009
            || wire::record_type(shape)? != FSP
            || shape.len() != 16
            || word(shape, 12)? != 0x201
            || wire::record_type(properties)? != 0xf122
            || wire::record_instance(properties)? != 2
            || wire::record_type(anchor)? != 0xf010
            || anchor.len() != 16
        {
            return Err(unsupported());
        }
        let [x, y, width, height] = coordinates(wire::payload(bounds)?)?;
        let short = |n: usize| i16::from_le_bytes([anchor[n], anchor[n + 1]]);
        let (top, left) = (short(8), short(10));
        if (x, y) != (0, 0)
            || width != i32::from(short(12)) - i32::from(left)
            || height != i32::from(short(14)) - i32::from(top)
        {
            return Err(unsupported());
        }
        let data = wire::payload(properties)?;
        let rows = table.rows();
        if data.len() != 18 + 4 * rows
            || data[..8] != [0x9f, 3, 1, 0, 0, 0, 0xa0, 0x83]
            || word(data, 8)? as usize != data.len() - 12
            || data[12..14] != (rows as u16).to_le_bytes()
            || data[14..16] != data[12..14]
            || data[16..18] != [4, 0]
        {
            return Err(unsupported());
        }
        let heights = data[18..]
            .as_chunks::<4>()
            .0
            .iter()
            .map(|v| i32::from_le_bytes(*v))
            .collect::<Vec<_>>();
        let mut widths = Vec::with_capacity(table.columns());
        let mut cells = Vec::with_capacity(count);
        let ys = edges(&heights)?;
        let mut left_edge = 0;
        for (i, child) in children.enumerate() {
            let child = child?;
            if i >= count || wire::record_type(child)? != SHAPE {
                return Err(unsupported());
            }
            let (row, col) = (i / table.columns(), i % table.columns());
            let id = wire::shape_id_of(child)?.ok_or_else(unsupported)?;
            if table.cell_shape_id(row, col) != Some(id)
                || table.cell_span(row, col) != Some((1, 1))
            {
                return Err(unsupported());
            }
            let sp = unique(child, &[FSP])?;
            if sp.len() != 16 || wire::record_instance(sp)? != 1 || word(sp, 12)? != 0xa02 {
                return Err(unsupported());
            }
            for field in wire::children(child)? {
                let field = field?;
                if !matches!(wire::record_type(field)?, FSP | ANCHOR | TEXT | 0xf00b) {
                    return Err(unsupported());
                }
            }
            let [x1, y1, x2, y2] = coordinates(wire::payload(unique(child, &[ANCHOR])?)?)?;
            if x1 != left_edge || x2 <= x1 || x2 > width || y1 != ys[row] || y2 != ys[row + 1] {
                return Err(unsupported());
            }
            if row == 0 {
                widths.push(x2 - x1);
            } else if widths[col] != x2 - x1 {
                return Err(unsupported());
            }
            left_edge = x2;
            if col + 1 == table.columns() {
                if x2 != width {
                    return Err(unsupported());
                }
                left_edge = 0;
            }
            cells.push(child);
        }
        if cells.len() != count || ys[rows] != height {
            return Err(unsupported());
        }
        Ok(Self {
            header,
            cells,
            widths,
            heights,
            left,
            top,
        })
    }

    fn header(&self, width: i32, height: i32) -> Result<Vec<u8>> {
        let right = i16::try_from(i32::from(self.left) + width).map_err(|_| invalid())?;
        let bottom = i16::try_from(i32::from(self.top) + height).map_err(|_| invalid())?;
        let mut bounds = [0u8; 16];
        bounds[8..12].copy_from_slice(&width.to_le_bytes());
        bounds[12..].copy_from_slice(&height.to_le_bytes());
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

fn band(sizes: &mut Vec<i32>, pos: Position, insert: bool) -> Result<()> {
    let index = pos.get();
    if insert && index <= sizes.len() && sizes.len() < crate::writer::MAX_TABLE_DIMENSION {
        sizes.insert(index, sizes[index.min(sizes.len() - 1)]);
    } else if !insert && index < sizes.len() && sizes.len() > 1 {
        sizes.remove(index);
    } else {
        return Err(invalid());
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
            | RecordType::StyleTextPropAtom => {},
            _ => return Err(unsupported()),
        }
    }
    Ok(())
}

impl Transaction {
    pub(crate) fn change_table(&mut self, target: Target, change: TableChange) -> Result<()> {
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
            rewrite(record, document, table, &refs.shape_ids, change)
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
) -> Result<Replacement> {
    use TableChange::*;
    super::order::document(document)?;
    super::order::page(slide)?;
    let dg = unique(slide, &[DRAWING, DG])?;
    let fdg = unique(dg, &[FDG])?;
    let group = unique(dg, &[GROUP])?;
    if fdg.len() != 16 || word(fdg, 8)? as usize != ids.len() {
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
    let mut rows = (0..table.rows()).map(Some).collect::<Vec<_>>();
    let mut cols = (0..table.columns()).map(Some).collect::<Vec<_>>();
    let mut merge = None;
    match change {
        InsertRow(pos) => {
            band(&mut grid.heights, pos, true)?;
            rows.insert(pos.get(), None);
        },
        InsertColumn(pos) => {
            band(&mut grid.widths, pos, true)?;
            cols.insert(pos.get(), None);
        },
        RemoveRow(pos) => {
            band(&mut grid.heights, pos, false)?;
            rows.remove(pos.get());
        },
        RemoveColumn(pos) => {
            band(&mut grid.widths, pos, false)?;
            cols.remove(pos.get());
        },
        Merge {
            row,
            column,
            rows: height,
            columns: width,
        } => {
            let (r, c) = (row.get(), column.get());
            if height == 0
                || width == 0
                || height > rows.len().saturating_sub(r)
                || width > cols.len().saturating_sub(c)
            {
                return Err(invalid());
            }
            if (width > 1 && height == rows.len()) || (height > 1 && width == cols.len()) {
                return Err(unsupported());
            }
            merge = Some((r, c, height, width));
        },
    }
    let covered = merge.map_or(0, |(_, _, h, w)| h * w - 1);
    let delta = (rows.len() * cols.len() - covered) as i32 - grid.cells.len() as i32;
    let (updated, mut next) =
        blank::resize_drawing(document, u32::from(wire::record_instance(fdg)?), ids, delta)?;
    let xs = edges(&grid.widths)?;
    let ys = edges(&grid.heights)?;
    let mut payload = grid.header(xs[cols.len()], ys[rows.len()])?;
    let mut live = ids.clone();
    for (i, cell) in grid.cells.iter().enumerate() {
        let (r, c) = (i / table.columns(), i % table.columns());
        let omitted = match change {
            RemoveRow(pos) => pos.get() == r,
            RemoveColumn(pos) => pos.get() == c,
            _ => false,
        };
        if omitted {
            removable(cell, false)?;
            live.remove(&table.cell_shape_id(r, c).ok_or_else(unsupported)?);
        }
    }
    for (r, old_row) in rows.iter().enumerate() {
        for (c, old_col) in cols.iter().enumerate() {
            let mut bounds = [xs[c], ys[r], xs[c + 1], ys[r + 1]];
            if let (Some(row), Some(col)) = (old_row, old_col) {
                let cell = grid.cells[row * table.columns() + col];
                if let Some((top, left, height, width)) = merge
                    && (top..top + height).contains(&r)
                    && (left..left + width).contains(&c)
                {
                    if (top, left) != (r, c) {
                        removable(cell, true)?;
                        live.remove(&table.cell_shape_id(r, c).ok_or_else(unsupported)?);
                        continue;
                    }
                    bounds[2] = xs[c + width];
                    bounds[3] = ys[r + height];
                }
                payload.extend(blank::replace_nested(
                    cell,
                    &[ANCHOR],
                    &bounds.map(i32::to_le_bytes).concat(),
                )?);
            } else {
                let cell =
                    crate::writer::table::empty_cell(next, bounds).map_err(|_| unsupported())?;
                payload.extend(cell);
                if !live.insert(next) {
                    return Err(unsupported());
                }
                next += 1;
            }
        }
    }
    let mut new_group = Vec::from(&group[8..start]);
    new_group.extend(wire::rebuild(original, &payload)?);
    new_group.extend(&group[start + original.len()..]);
    let new_dg = blank::replace_nested(dg, &[GROUP], &new_group)?;
    let fdg_fields = [live.len() as u32, *live.last().ok_or_else(unsupported)?]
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
