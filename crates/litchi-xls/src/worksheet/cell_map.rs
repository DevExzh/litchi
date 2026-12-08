//! The cell store of one worksheet.
//!
//! Workbook producers write cell records row by row, left to right, so the
//! cells of a sheet almost always arrive in row-major order. Such cells are
//! appended to a vector: no search, no tree node and no per-cell key. The
//! first cell that arrives out of order moves the store, once, into an
//! ordered map, which then behaves exactly like the vector did: lookups,
//! replacement of an occupied position and row-major iteration.

use crate::cell::Cell;
use crate::error::Result;
use std::collections::BTreeMap;
use std::collections::btree_map::{self, Entry};
use std::fmt;

/// A cell's `(row, column)`.
type Position = (u32, u32);

/// The cells of one worksheet, keyed by position, in row-major order.
#[derive(Clone)]
pub(super) enum CellMap {
    /// Cells inserted in strictly ascending position order.
    Ascending(Vec<Cell>),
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
            Self::Ordered(cells) => cells.get(&key),
        }
    }

    pub(super) fn get_mut(&mut self, key: Position) -> Option<&mut Cell> {
        match self {
            Self::Ascending(cells) => cells
                .binary_search_by_key(&key, position)
                .ok()
                .map(|index| &mut cells[index]),
            Self::Ordered(cells) => cells.get_mut(&key),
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
            Self::Ascending(cells) => Values::Ascending(cells.iter()),
            Self::Ordered(cells) => Values::Ordered(cells.values()),
        }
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
    Ordered(btree_map::Values<'a, Position, Cell>),
}

impl<'a> Iterator for Values<'a> {
    type Item = &'a Cell;

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        match self {
            Self::Ascending(cells) => cells.next(),
            Self::Ordered(cells) => cells.next(),
        }
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        match self {
            Self::Ascending(cells) => cells.size_hint(),
            Self::Ordered(cells) => cells.size_hint(),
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
