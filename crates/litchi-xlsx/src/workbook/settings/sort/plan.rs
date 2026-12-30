//! A stable permutation over row numbers, including gaps in a sparse grid.

use super::{Key, Rect, Result, Worksheet};
use crate::{Address, Cell, DateSystem, Error, Value};
use litchi_core::metadata::{Timestamp, WallTime};

#[derive(PartialEq, PartialOrd)]
enum Rank {
    Number(f64),
    Text(Box<str>),
    Logical(bool),
    Error,
    Blank,
}

// Sheet keys already use canonical decomposition and case folding. Put
// accents after a separator so they break ties between equal base letters.
fn text_key(text: &str) -> Box<str> {
    let folded = crate::sheet::key(text);
    if folded.is_ascii() {
        return folded;
    }
    let mut key: String = folded
        .chars()
        .filter(|c| !unicode_normalization::char::is_combining_mark(*c))
        .collect();
    key.push('\0');
    key.push_str(&folded);
    key.into_boxed_str()
}

fn serial(text: &str, system: DateSystem) -> Result<f64> {
    let clock = WallTime::date(text)
        .or_else(|| Timestamp::parse_exact(text).map(Timestamp::clock))
        .ok_or_else(|| super::refused("invalid ISO date in a sort key"))?;
    let seconds = clock
        .unix_seconds()
        .ok_or_else(|| super::refused("ISO date outside the supported range"))?;
    let days = (seconds as f64 + f64::from(clock.nanosecond) * 1e-9) / 86400.0;
    Ok(if system == DateSystem::Excel1904 {
        days + 24107.0
    } else if days < -25508.0 {
        // The 1900 system includes Excel's fictitious leap day.
        days + 25568.0
    } else {
        days + 25569.0
    })
}

fn rank(value: &Value, system: DateSystem) -> Result<Rank> {
    Ok(match value {
        Value::Number(n) => Rank::Number(n.as_f64().unwrap_or_default()),
        Value::Text(s) => Rank::Text(text_key(s.as_str())),
        Value::Date(d) => Rank::Number(serial(d.as_str(), system)?),
        Value::Bool(b) => Rank::Logical(*b),
        Value::Error(_) => Rank::Error,
    })
}

pub(crate) struct Order {
    pub area: Rect,
    pub sources: Vec<u32>,
    destinations: Vec<u32>,
}

impl Order {
    pub(super) fn new(
        sheet: &Worksheet,
        area: Rect,
        keys: &[Key],
        book: &crate::Workbook,
        mut used: Option<&mut Option<Address>>,
    ) -> Result<Self> {
        let system = book.date_system();
        let start = area.start().row();
        let first = start.get();
        let index = |row: u32| (row - first) as usize;
        let mut hidden = vec![false; area.rows() as usize];
        for row in sheet.rows()? {
            let n = row.index().get();
            if n >= first && n < area.end().0 {
                hidden[index(n)] = row.hidden();
            }
        }
        let mut sources: Vec<_> = (first..area.end().0)
            .filter(|&r| !hidden[index(r)])
            .collect();
        let mut destinations = vec![0; sources.len()];
        // Sort by the least significant key first. Keep only one column's
        // comparison values resident, even for a many-key sort.
        for &(col, descending) in keys.iter().rev() {
            let range = Rect::new(Address::new(start, col), area.end().0, col.get() + 1)?;
            let mut values: Vec<_> = hidden.iter().map(|_| Rank::Blank).collect();
            for (cell, value) in sheet.cells(range)? {
                let i = index(cell.row().get());
                if !hidden[i] {
                    let value = match value {
                        Cell::Value(v) => v,
                        Cell::Formula(f) => match f.cached() {
                            Some(cache) => cache.value(),
                            None => {
                                let value = book
                                    .sort_keys
                                    .get(sheet.part_uri(), cell)
                                    .ok_or(Error::UncalculatedSortKey(cell))?;
                                used.as_deref_mut()
                                    .ok_or(Error::UncalculatedSortKey(cell))?
                                    .get_or_insert(cell);
                                value
                            },
                        },
                        _ => continue,
                    };
                    values[i] = rank(value, system)?;
                }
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
                                let (mut a, mut b) = (&values[index(a)], &values[index(b)]);
                                // Blanks stay last in either direction.
                                if descending
                                    && !matches!(a, Rank::Blank)
                                    && !matches!(b, Rank::Blank)
                                {
                                    std::mem::swap(&mut a, &mut b);
                                }
                                a > b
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
        // Expand the permutation backwards so each hidden record keeps
        // its physical row and cannot contribute a sort key.
        let mut visible = sources.len();
        sources.resize(hidden.len(), 0);
        destinations.resize(hidden.len(), 0);
        for i in (0..hidden.len()).rev() {
            sources[i] = if hidden[i] {
                first + i as u32
            } else {
                visible -= 1;
                sources[visible]
            };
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

    pub(crate) fn destination(&self, row: u32) -> u32 {
        self.destinations[(row - self.area.start().row().get()) as usize]
    }
}
