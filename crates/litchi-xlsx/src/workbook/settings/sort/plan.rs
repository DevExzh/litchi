//! A stable permutation over row numbers, including gaps in a sparse grid.

use super::{Key, Rect, Result, Worksheet};
use crate::{Address, Cell, Value};

#[derive(PartialEq, PartialOrd)]
enum Rank {
    Number(f64),
    Text(Box<str>),
    Logical(bool),
    Error,
    Blank,
}

fn rank(cell: &Cell) -> Rank {
    let value = match cell {
        Cell::Value(value) => value,
        Cell::Formula(formula) => match formula.cached() {
            Some(cache) => cache.value(),
            None => return Rank::Blank,
        },
        _ => return Rank::Blank,
    };
    match value {
        Value::Number(n) => Rank::Number(n.as_f64().unwrap_or_default()),
        Value::Text(s) => Rank::Text(crate::sheet::key(s.as_str())),
        Value::Date(d) => Rank::Text(d.as_str().into()),
        Value::Bool(b) => Rank::Logical(*b),
        Value::Error(_) => Rank::Error,
    }
}

pub(crate) struct Order {
    pub area: Rect,
    pub sources: Vec<u32>,
    destinations: Vec<u32>,
}

impl Order {
    pub(super) fn new(sheet: &Worksheet, area: Rect, keys: &[Key]) -> Result<Self> {
        let start = area.start().row();
        let first = start.get();
        let mut sources: Vec<_> = (first..area.end().0).collect();
        let mut destinations = vec![0; sources.len()];
        let index = |row: u32| (row - first) as usize;
        // Sort by the least significant key first. Keep only one column's
        // comparison values resident, even for a many-key sort.
        for &(col, descending) in keys.iter().rev() {
            let range = Rect::new(Address::new(start, col), area.end().0, col.get() + 1)?;
            let mut values: Vec<_> = sources.iter().map(|_| Rank::Blank).collect();
            for (cell, value) in sheet.cells(range)? {
                values[index(cell.row().get())] = rank(value);
            }
            // A bottom-up merge uses the inverse map as scratch. Taking
            // from the left run on equality preserves all earlier passes.
            let mut width = 1;
            while width < sources.len() {
                for (chunk, out) in sources
                    .chunks(2 * width)
                    .zip(destinations.chunks_mut(2 * width))
                {
                    let (mut left, mut right) = chunk.split_at(width.min(chunk.len()));
                    for slot in out {
                        let take_right = match (left.first(), right.first()) {
                            (Some(&a), Some(&b)) => {
                                let (a, b) = (&values[index(a)], &values[index(b)]);
                                if descending && *a != Rank::Blank && *b != Rank::Blank {
                                    a < b
                                } else {
                                    a > b
                                }
                            },
                            _ => left.is_empty(),
                        };
                        let run = if take_right { &mut right } else { &mut left };
                        *slot = run[0];
                        *run = &run[1..];
                    }
                }
                std::mem::swap(&mut sources, &mut destinations);
                width *= 2;
            }
        }
        for (dest, &src) in (first..).zip(&sources) {
            destinations[index(src)] = dest;
        }
        Ok(Self {
            area,
            sources,
            destinations,
        })
    }

    pub(crate) fn changed(&self) -> bool {
        self.sources
            .iter()
            .copied()
            .ne(self.area.start().row().get()..self.area.end().0)
    }

    pub(super) fn destination(&self, row: u32) -> u32 {
        self.destinations[(row - self.area.start().row().get()) as usize]
    }
}
