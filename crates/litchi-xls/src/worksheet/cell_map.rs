//! The cell store of one worksheet.
//!
//! Workbook producers write cell records row by row, left to right, so the
//! cells of a sheet almost always arrive in row-major order. Such cells are
//! appended to a vector. Long sheets keep scalar values and MulBlank XFs in
//! chunks and materialize on access. Inserting a new position out of order
//! moves the store into an ordered map. Both representations support position
//! lookup, replacement of an occupied position and row-major iteration.

use crate::cell::{Cell, Scalar};
use crate::error::Result;
use std::collections::BTreeMap;
use std::collections::btree_map::{self, Entry};
use std::fmt;
use std::sync::{Arc, OnceLock};

/// A cell's `(row, column)`.
type Position = (u32, u32);

/// A small dictionary for repeating bands of XF lists. Only the immutable
/// wire data is shared. The decoded cells and replacements remain per row.
#[derive(Default)]
pub(crate) struct BlankFormats {
    recent: Vec<Arc<[[u8; 2]]>>,
}

impl BlankFormats {
    fn intern(&mut self, formats: &[[u8; 2]]) -> Arc<[[u8; 2]]> {
        const CAPACITY: usize = 8;
        if let Some(index) = self.recent.iter().position(|entry| **entry == *formats) {
            self.recent.swap(0, index);
        } else {
            if self.recent.len() == CAPACITY {
                self.recent.pop();
            }
            self.recent.insert(0, Arc::from(formats));
        }
        Arc::clone(&self.recent[0])
    }
}

/// An ascending stretch of decoded cells, scalar values or blank formats.
#[derive(Clone)]
pub(super) enum Chunk {
    Cells(Vec<Cell>),
    Scalars {
        values: Vec<Scalar>,
        strings: Arc<Vec<String>>,
        cells: OnceLock<Box<[Cell]>>,
    },
    Blanks {
        row: u16,
        first: u16,
        formats: Arc<[[u8; 2]]>,
        cells: OnceLock<Box<[Cell]>>,
        // A shared lookup may have filled the cache. Only a mutable
        // lookup can make a stored XF or value differ from the packed run.
        modified: bool,
    },
}

impl Chunk {
    fn last(&self) -> Position {
        match self {
            Self::Scalars { values, .. } => {
                values.last().expect("nonempty scalar block").position()
            },
            Self::Cells(cells) => position(cells.last().expect("nonempty cell chunk")),
            Self::Blanks {
                row,
                first,
                formats,
                ..
            } => (
                u32::from(*row),
                u32::from(*first) + formats.len() as u32 - 1,
            ),
        }
    }

    fn index(&self, key: Position) -> Option<usize> {
        match self {
            Self::Scalars { values, .. } => {
                values.binary_search_by_key(&key, Scalar::position).ok()
            },
            Self::Cells(cells) => cells.binary_search_by_key(&key, position).ok(),
            Self::Blanks {
                row,
                first,
                formats,
                ..
            } => {
                let offset = key.1.checked_sub(u32::from(*first))? as usize;
                (key.0 == u32::from(*row) && offset < formats.len()).then_some(offset)
            },
        }
    }

    fn expand(row: u16, first: u16, formats: &[[u8; 2]]) -> Box<[Cell]> {
        (first..)
            .zip(formats)
            .map(|(col, &xf)| Cell::blank(row, col, u16::from_le_bytes(xf)))
            .collect()
    }

    fn decode_scalars(values: &[Scalar], strings: &[String]) -> Box<[Cell]> {
        values.iter().map(|value| value.decode(strings)).collect()
    }

    fn cells(&self) -> &[Cell] {
        match self {
            Self::Scalars {
                values,
                strings,
                cells,
            } => cells.get_or_init(|| Self::decode_scalars(values, strings)),
            Self::Cells(cells) => cells,
            Self::Blanks {
                row,
                first,
                formats,
                cells,
                ..
            } => cells.get_or_init(|| Self::expand(*row, *first, formats)),
        }
    }

    fn cells_mut(&mut self) -> &mut [Cell] {
        match self {
            Self::Scalars {
                values,
                strings,
                cells,
            } => {
                // A replacement (including a formula) becomes authoritative.
                // Turn just this block into ordinary cells before lending it.
                let decoded = cells
                    .take()
                    .unwrap_or_else(|| Self::decode_scalars(values, strings));
                *self = Self::Cells(decoded.into_vec());
                self.cells_mut()
            },
            Self::Cells(cells) => cells,
            Self::Blanks {
                row,
                first,
                formats,
                cells,
                modified,
            } => {
                *modified = true;
                cells.get_or_init(|| Self::expand(*row, *first, formats));
                cells.get_mut().expect("blank cells were initialized")
            },
        }
    }

    fn into_cells(self) -> Vec<Cell> {
        match self {
            Self::Scalars {
                values,
                strings,
                cells,
            } => cells
                .into_inner()
                .unwrap_or_else(|| Self::decode_scalars(&values, &strings))
                .into_vec(),
            Self::Cells(cells) => cells,
            Self::Blanks {
                row,
                first,
                formats,
                cells,
                ..
            } => cells
                .into_inner()
                .unwrap_or_else(|| Self::expand(row, first, &formats))
                .into_vec(),
        }
    }
}

/// The cells of one worksheet, keyed by position, in row-major order.
#[derive(Clone)]
pub(super) enum CellMap {
    /// Cells inserted in strictly ascending position order.
    Ascending(Vec<Cell>),
    /// Ascending cells grouped into blocks for compact storage.
    Packed { chunks: Vec<Chunk>, len: usize },
    /// Cells after the first out-of-order insertion.
    Ordered(BTreeMap<Position, Cell>),
}

impl Default for CellMap {
    fn default() -> Self {
        Self::Ascending(Vec::new())
    }
}

fn position(cell: &Cell) -> Position {
    (cell.row(), cell.column())
}

impl CellMap {
    pub(super) fn len(&self) -> usize {
        match self {
            Self::Ascending(cells) => cells.len(),
            Self::Packed { len, .. } => *len,
            Self::Ordered(cells) => cells.len(),
        }
    }

    pub(super) fn is_empty(&self) -> bool {
        self.len() == 0
    }

    #[cfg(test)]
    pub(super) fn clear(&mut self) {
        *self = Self::default();
    }

    pub(super) fn get(&self, key: Position) -> Option<&Cell> {
        match self {
            Self::Ascending(cells) => cells
                .binary_search_by_key(&key, position)
                .ok()
                .map(|index| &cells[index]),
            Self::Packed { chunks, .. } => {
                let chunk = chunks.get(chunks.partition_point(|chunk| chunk.last() < key))?;
                let index = chunk.index(key)?;
                chunk.cells().get(index)
            },
            Self::Ordered(cells) => cells.get(&key),
        }
    }

    pub(super) fn get_mut(&mut self, key: Position) -> Option<&mut Cell> {
        match self {
            Self::Ascending(cells) => cells
                .binary_search_by_key(&key, position)
                .ok()
                .map(|index| &mut cells[index]),
            Self::Packed { chunks, .. } => {
                let at = chunks.partition_point(|chunk| chunk.last() < key);
                let chunk = chunks.get_mut(at)?;
                let index = chunk.index(key)?;
                chunk.cells_mut().get_mut(index)
            },
            Self::Ordered(cells) => cells.get_mut(&key),
        }
    }

    /// Only a new high key can bypass duplicate handling. Keep the
    /// common, short worksheets in a single vector, and avoid alternating
    /// tiny blocks on sheets with interleaved formulas and values.
    pub(super) fn append_scalar(&mut self, value: Scalar, strings: &Arc<Vec<String>>) -> bool {
        const BLOCK_LEN: usize = 128;
        let Some((chunks, len)) = self.append_position(value.position()) else {
            return false;
        };
        match chunks.last_mut() {
            Some(Chunk::Scalars { values, cells, .. })
                if values.len() < BLOCK_LEN && cells.get().is_none() =>
            {
                values.push(value)
            },
            Some(Chunk::Cells(cells))
                if cells.len() < 32 || cells.last().is_some_and(Cell::is_formula_record) =>
            {
                return false;
            },
            last => {
                // A full block usually continues into another one. After a
                // formula or blank range the next run may be very short.
                let mut values = match last {
                    Some(Chunk::Scalars { .. }) => Vec::with_capacity(BLOCK_LEN),
                    Some(Chunk::Cells(cells)) => {
                        cells.shrink_to_fit();
                        Vec::new()
                    },
                    _ => Vec::new(),
                };
                values.push(value);
                chunks.push(Chunk::Scalars {
                    values,
                    strings: Arc::clone(strings),
                    cells: OnceLock::new(),
                });
            },
        }
        *len += 1;
        true
    }

    /// Keep a long, strictly ascending blank range in its two-byte-per-cell wire form.
    /// Short runs stay in the ordinary vector, avoiding a chunk per border or empty cell pair.
    pub(super) fn append_blanks(
        &mut self,
        row: u16,
        first: u16,
        formats: &[[u8; 2]],
        cache: &mut BlankFormats,
    ) -> bool {
        // Splitting a small cell vector for a short run can leave more
        // allocator pages resident than the blank cells themselves. Once
        // the sheet is large, avoid repeatedly growing that vector.
        if formats.len() < 8 || (formats.len() < 16 && self.len() < 4096) {
            return false;
        }
        let start = (u32::from(row), u32::from(first));
        let Some((chunks, len)) = self.append_position(start) else {
            return false;
        };
        // The blank range closes the preceding vector. Later cells start
        // another chunk, so its spare capacity can never be used.
        if let Some(Chunk::Cells(cells)) = chunks.last_mut() {
            cells.shrink_to_fit();
        }
        *len += formats.len();
        chunks.push(Chunk::Blanks {
            row,
            first,
            formats: cache.intern(formats),
            cells: OnceLock::new(),
            modified: false,
        });
        true
    }

    fn append_position(&mut self, start: Position) -> Option<(&mut Vec<Chunk>, &mut usize)> {
        match self {
            Self::Ordered(_) => return None,
            Self::Ascending(cells) if cells.last().is_some_and(|cell| position(cell) >= start) => {
                return None;
            },
            Self::Packed { chunks, .. }
                if chunks.last().is_some_and(|chunk| chunk.last() >= start) =>
            {
                return None;
            },
            _ => {},
        }
        if let Self::Ascending(cells) = self {
            let len = cells.len();
            let mut chunks = Vec::new();
            if len != 0 {
                chunks.push(Chunk::Cells(std::mem::take(cells)));
            }
            *self = Self::Packed { chunks, len };
        }
        match self {
            Self::Packed { chunks, len } => Some((chunks, len)),
            _ => None,
        }
    }

    /// Stores `cell` at its position, replacing a cell already there.
    pub(super) fn insert(&mut self, cell: Cell) {
        let key = position(&cell);
        let _ = self.insert_with(key, || Ok(()), || cell);
    }

    /// Stores the cell `decode` builds at `key`. When a cell is already
    /// there, `occupied` runs first and its error leaves the map unchanged.
    pub(super) fn insert_with(
        &mut self,
        key: Position,
        occupied: impl FnOnce() -> Result<()>,
        decode: impl FnOnce() -> Cell,
    ) -> Result<()> {
        if let Self::Ascending(cells) = self {
            match cells.last().map(position) {
                None => {
                    cells.push(decode());
                    return Ok(());
                },
                Some(last) if last < key => {
                    cells.push(decode());
                    return Ok(());
                },
                Some(last) if last == key => {
                    occupied()?;
                    if let Some(slot) = cells.last_mut() {
                        *slot = decode();
                    }
                    return Ok(());
                },
                Some(_) => {
                    if let Ok(index) = cells.binary_search_by_key(&key, position) {
                        occupied()?;
                        cells[index] = decode();
                        return Ok(());
                    }
                    let ordered = std::mem::take(cells)
                        .into_iter()
                        .map(|cell| (position(&cell), cell))
                        .collect();
                    *self = Self::Ordered(ordered);
                },
            }
        }
        if let Self::Packed { chunks, len } = self {
            if chunks.last().is_none_or(|chunk| key > chunk.last()) {
                if let Some(Chunk::Cells(cells)) = chunks.last_mut() {
                    cells.push(decode());
                } else {
                    chunks.push(Chunk::Cells(vec![decode()]));
                }
                *len += 1;
                return Ok(());
            }
            let at = chunks.partition_point(|chunk| chunk.last() < key);
            if let Some(chunk) = chunks.get_mut(at)
                && let Some(index) = chunk.index(key)
            {
                occupied()?;
                chunk.cells_mut()[index] = decode();
                return Ok(());
            }
            let ordered = std::mem::take(chunks)
                .into_iter()
                .flat_map(Chunk::into_cells)
                .map(|cell| (position(&cell), cell))
                .collect();
            *self = Self::Ordered(ordered);
        }
        if let Self::Ordered(cells) = self {
            match cells.entry(key) {
                Entry::Vacant(entry) => {
                    entry.insert(decode());
                },
                Entry::Occupied(mut entry) => {
                    occupied()?;
                    entry.insert(decode());
                },
            }
        }
        Ok(())
    }

    /// Cell positions in row-major order.
    #[cfg(test)]
    pub(super) fn keys(&self) -> Vec<Position> {
        self.values().map(position).collect()
    }

    /// The cells in row-major order.
    pub(super) fn values(&self) -> Values<'_> {
        match self {
            Self::Packed { chunks, .. } => Values::Packed {
                chunks: chunks.iter(),
                current: [].iter(),
            },
            Self::Ascending(cells) => Values::Ascending(cells.iter()),
            Self::Ordered(cells) => Values::Ordered(cells.values()),
        }
    }

    pub(super) fn views(&self) -> StoredCellViews<'_> {
        StoredCellViews {
            cells: self.values(),
            blanks: &[],
            row: 0,
            column: 0,
        }
    }

    pub(super) fn visit<E>(
        &self,
        mut visit: impl FnMut(StoredCellView<'_>) -> Result<(), E>,
    ) -> Result<(), E> {
        let Self::Packed { chunks, .. } = self else {
            return self.views().try_for_each(visit);
        };
        for chunk in chunks {
            match chunk {
                Chunk::Blanks {
                    row,
                    first,
                    formats,
                    modified: false,
                    ..
                } => {
                    for (column, &xf) in (*first..).zip(formats.iter()) {
                        visit(StoredCellView::Blank {
                            row: *row,
                            column,
                            xf_index: u16::from_le_bytes(xf),
                        })?;
                    }
                },
                Chunk::Scalars {
                    values,
                    strings,
                    cells,
                } if cells.get().is_none() => {
                    for value in values {
                        visit(StoredCellView::Cell(&value.decode(strings)))?;
                    }
                },
                _ => {
                    for cell in chunk.cells() {
                        visit(StoredCellView::Cell(cell))?;
                    }
                },
            }
        }
        Ok(())
    }
}

impl fmt::Debug for CellMap {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_map()
            .entries(self.values().map(|cell| (position(cell), cell)))
            .finish()
    }
}

/// The cells of a [`CellMap`] in row-major order.
#[derive(Clone)]
pub(super) enum Values<'a> {
    Ascending(std::slice::Iter<'a, Cell>),
    Packed {
        chunks: std::slice::Iter<'a, Chunk>,
        current: std::slice::Iter<'a, Cell>,
    },
    Ordered(btree_map::Values<'a, Position, Cell>),
}

impl<'a> Iterator for Values<'a> {
    type Item = &'a Cell;

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        match self {
            Self::Ascending(cells) => cells.next(),
            Self::Packed { chunks, current } => loop {
                if let Some(cell) = current.next() {
                    return Some(cell);
                }
                *current = chunks.next()?.cells().iter();
            },
            Self::Ordered(cells) => cells.next(),
        }
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        match self {
            Self::Ascending(cells) => cells.size_hint(),
            Self::Packed { current, .. } => (current.len(), None),
            Self::Ordered(cells) => cells.size_hint(),
        }
    }
}

/// One stored position, borrowing a decoded cell or carrying the coordinates
/// and format of an empty cell directly from a packed blank range.
#[derive(Clone, Copy, Debug)]
pub enum StoredCellView<'a> {
    /// A decoded cell, including any replacement inside a packed range.
    Cell(&'a Cell),
    /// An empty cell with a stored format.
    Blank {
        /// Zero-based row.
        row: u16,
        /// Zero-based column.
        column: u16,
        /// The stored XF index.
        xf_index: u16,
    },
}

/// The iterator returned by [`super::Worksheet::stored_cell_views`].
pub struct StoredCellViews<'a> {
    cells: Values<'a>,
    blanks: &'a [[u8; 2]],
    row: u16,
    column: u16,
}

impl<'a> Iterator for StoredCellViews<'a> {
    type Item = StoredCellView<'a>;

    #[inline(always)]
    fn next(&mut self) -> Option<Self::Item> {
        let Values::Packed {
            chunks, current, ..
        } = &mut self.cells
        else {
            return self.cells.next().map(StoredCellView::Cell);
        };
        loop {
            if let Some((&xf, rest)) = self.blanks.split_first() {
                let column = self.column;
                self.column = column.saturating_add(1);
                self.blanks = rest;
                return Some(StoredCellView::Blank {
                    row: self.row,
                    column,
                    xf_index: u16::from_le_bytes(xf),
                });
            }
            if let Some(cell) = current.next() {
                return Some(StoredCellView::Cell(cell));
            }
            let chunk = chunks.next()?;
            // A duplicate can have replaced a blank. An ordinary read of
            // the same range must not change the form of later views.
            match chunk {
                Chunk::Blanks {
                    row,
                    first,
                    formats,
                    modified: false,
                    ..
                } => {
                    self.blanks = formats;
                    self.row = *row;
                    self.column = *first;
                },
                _ => *current = chunk.cells().iter(),
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::error::Error;
    use litchi_core::sheet::{Cell as _, CellValue};

    fn cell(row: u32, column: u32, value: f64) -> Cell {
        Cell::new(row, column, CellValue::Float(value))
    }

    fn snapshot(map: &CellMap) -> Vec<(Position, String)> {
        map.values()
            .map(|cell| (position(cell), format!("{:?}", cell.value())))
            .collect()
    }

    #[test]
    fn scalar_blocks_lend_stable_cells_and_preserve_duplicate_semantics() {
        let mut map = CellMap::default();
        let strings = Arc::new(vec!["retained".to_owned()]);
        for row in 0..257 {
            assert!(map.append_scalar(Scalar::Number(row, 3, 15, -0.0, false), &strings));
        }
        assert!(map.append_scalar(Scalar::Shared(257, 4, 16, 0), &strings));
        assert!(map.append_scalar(Scalar::Shared(257, 5, 17, u32::MAX), &strings));
        assert!(!map.append_scalar(Scalar::Blank(257, 5, 0), &strings));
        drop(strings);
        let mut visited = Vec::new();
        map.visit(|view| {
            let StoredCellView::Cell(cell) = view else {
                panic!("expected a scalar")
            };
            visited.push(format!("{cell:?}"));
            Ok::<_, ()>(())
        })
        .unwrap();
        let text = map.get((257, 4)).unwrap();
        assert_eq!(text.value().as_str(), Some("retained"));
        assert_eq!(text.shared_string_index(), Some(0));
        assert_eq!(text.xf_index(), 16);
        assert!(std::ptr::eq(text, map.get((257, 4)).unwrap()));
        let bad = map.get((257, 5)).unwrap();
        assert_eq!(bad.shared_string_index(), Some(u32::MAX));
        assert_eq!(
            bad.value(),
            &CellValue::Error("Invalid SST index: 4294967295 (max: 1)".into())
        );
        assert!(map.get((8, 2)).is_none());
        assert!(
            map.insert_with(
                (8, 3),
                || Err(Error::Allocation("refused")),
                || unreachable!()
            )
            .is_err()
        );
        let CellMap::Packed { chunks, .. } = &map else {
            panic!("expected blocks")
        };
        assert!(matches!(&chunks[0], Chunk::Scalars { cells, .. } if cells.get().is_none()));
        let mut copy = map.clone();
        copy.insert(cell(8, 3, 5.0));
        copy.insert(cell(8, 2, 7.0));
        assert!(copy.values().map(position).is_sorted());
        assert_eq!(copy.get((8, 3)).unwrap().value(), &CellValue::Float(5.0));
        assert_eq!(
            map.get((8, 3))
                .unwrap()
                .value()
                .as_float()
                .unwrap()
                .to_bits(),
            (-0.0f64).to_bits()
        );
        assert_eq!(map.len(), 259);
        assert!(map.values().map(|cell| format!("{cell:?}")).eq(visited));
    }

    #[test]
    fn repeated_formats_share_storage_but_replacements_are_local() {
        let mut cache = BlankFormats::default();
        let mut map = CellMap::default();
        let formats = [[3, 0]; 32];
        assert!(map.append_blanks(4, 1, &formats, &mut cache));
        let other = cache.intern(&[[4, 0]; 32]);
        assert_ne!(&*other, &formats);
        assert!(map.append_blanks(5, 0, &formats, &mut cache));
        let CellMap::Packed { chunks, .. } = &map else {
            panic!("expected packed rows");
        };
        let [
            Chunk::Blanks { formats: first, .. },
            Chunk::Blanks {
                formats: second, ..
            },
        ] = chunks.as_slice()
        else {
            panic!("expected two blank ranges");
        };
        assert!(Arc::ptr_eq(first, second));
        map.insert(cell(4, 1, 42.0));
        assert_eq!(map.get((4, 1)).unwrap().value(), &CellValue::Float(42.0));
        assert_eq!(map.get((5, 0)).unwrap().value(), CellValue::EMPTY);
        assert_eq!(map.get((5, 0)).unwrap().xf_index(), 3);
    }

    #[test]
    fn views_preserve_packed_formats_and_duplicate_cells_without_expansion() {
        let mut cache = BlankFormats::default();
        let mut map = CellMap::default();
        map.insert(cell(0, 0, 1.0));
        let formats: Vec<_> = (16_u16..48).map(u16::to_le_bytes).collect();
        assert!(map.append_blanks(1, 10, &formats, &mut cache));
        assert!(map.append_blanks(2, 0, &formats, &mut cache));
        map.insert(cell(3, 0, 2.0));
        map.insert(cell(2, 11, 9.0));
        let views: Vec<_> = map
            .views()
            .map(|view| match view {
                StoredCellView::Cell(c) => (position(c), c.xf_index(), c.value().clone()),
                StoredCellView::Blank {
                    row,
                    column,
                    xf_index,
                } => ((row.into(), column.into()), xf_index, CellValue::Empty),
            })
            .collect();
        assert_eq!(views.len(), 66);
        assert_eq!(views[44].2, CellValue::Float(9.0));
        assert_eq!(
            map.views()
                .filter(|cell| matches!(cell, StoredCellView::Cell(_)))
                .count(),
            34
        );
        assert!(
            map.values()
                .map(|c| (position(c), c.xf_index(), c.value().clone()))
                .eq(views)
        );
    }

    #[test]
    fn packed_blanks_keep_positions_formats_and_replacements() {
        let mut cache = BlankFormats::default();
        let mut map = CellMap::default();
        map.insert(cell(0, 0, 1.0));
        let formats: Vec<_> = (16_u16..48).map(u16::to_le_bytes).collect();
        assert!(map.append_blanks(1, 10, &formats, &mut cache));
        assert!(!map.append_blanks(1, 20, &formats, &mut cache));
        map.insert(cell(2, 0, 2.0));
        assert_eq!(map.len(), 34);
        assert_eq!(
            map.views()
                .filter(|cell| matches!(cell, StoredCellView::Cell(_)))
                .count(),
            2
        );
        assert!(map.get((1, 9)).is_none());
        assert!(map.get((1, 42)).is_none());
        for col in 10..42 {
            let blank = map.get((1, col)).unwrap();
            assert_eq!(position(blank), (1, col));
            assert_eq!(blank.xf_index(), (col + 6) as u16);
            assert_eq!(blank.value(), CellValue::EMPTY);
        }
        assert!(matches!(
            map.views().nth(2),
            Some(StoredCellView::Blank {
                row: 1,
                column: 11,
                xf_index: 17,
            })
        ));
        let mut copy = map.clone();
        assert!(
            copy.insert_with(
                (1, 11),
                || Err(Error::Allocation("duplicate")),
                || cell(1, 11, 9.0)
            )
            .is_err()
        );
        copy.insert(cell(1, 11, 9.0));
        assert_eq!(copy.get((1, 11)).unwrap().value(), &CellValue::Float(9.0));
        assert_eq!(map.get((1, 11)).unwrap().value(), CellValue::EMPTY);
        // An out-of-order insertion between chunks promotes the store to an ordered map.
        copy.insert(cell(1, 5, 3.0));
        assert_eq!(copy.values().count(), 35);
        assert!(copy.values().map(position).is_sorted());
        assert_eq!(copy.get((1, 11)).unwrap().value(), &CellValue::Float(9.0));
    }

    /// The same insertions into a map and into a plain ordered map agree on
    /// every lookup, every replacement and the iteration order.
    #[test]
    fn matches_an_ordered_map_in_any_insertion_order() {
        let orders: [&[(u32, u32)]; 4] = [
            &[(0, 0), (0, 1), (1, 0), (1, 5), (7, 2)],
            &[(0, 0), (0, 1), (0, 1), (2, 0), (1, 3), (2, 0), (0, 0)],
            &[(5, 5), (4, 4), (3, 3), (4, 4)],
            &[(1, 1), (1, 0), (1, 2), (0, 9)],
        ];
        for order in orders {
            let mut map = CellMap::default();
            let mut expected = BTreeMap::new();
            for (index, (row, column)) in order.iter().copied().enumerate() {
                let value = index as f64;
                let mut seen = false;
                map.insert_with(
                    (row, column),
                    || {
                        seen = true;
                        Ok(())
                    },
                    || cell(row, column, value),
                )
                .unwrap();
                assert_eq!(seen, expected.contains_key(&(row, column)));
                expected.insert((row, column), cell(row, column, value));
                for (key, cell) in &expected {
                    assert_eq!(
                        map.get(*key).map(|found| format!("{found:?}")),
                        Some(format!("{cell:?}"))
                    );
                }
                assert!(map.get((99, 99)).is_none());
            }
            let wanted: Vec<_> = expected
                .values()
                .map(|cell| (position(cell), format!("{:?}", cell.value())))
                .collect();
            assert_eq!(snapshot(&map), wanted);
            assert_eq!(map.len(), expected.len());
            assert_eq!(format!("{map:?}"), format!("{expected:?}"));
        }
    }

    #[test]
    fn a_refused_replacement_leaves_the_map_unchanged() {
        for order in [[(0, 0), (0, 1)], [(0, 1), (0, 0)]] {
            let mut map = CellMap::default();
            for (row, column) in order {
                map.insert(cell(row, column, 1.0));
            }
            for (row, column) in order {
                let result = map.insert_with(
                    (row, column),
                    || Err(Error::Allocation("refused")),
                    || cell(row, column, 2.0),
                );
                assert!(result.is_err());
            }
            assert!(
                map.values()
                    .all(|cell| matches!(cell.value(), CellValue::Float(value) if *value == 1.0))
            );
        }
    }
}
