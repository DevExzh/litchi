//! BrtTable precedes its first output. The results are ordinary cell records
//! without a formula of their own. Only index outputs present in the stream.

use super::{Graph, Range, Result, get};
use crate::formula::Range as Area;
use crate::raw::Limits;

pub(super) struct Table {
    pub(super) outputs: Area,
    pub(super) inputs: Range<usize>,
}

impl Graph {
    pub(super) fn what_if(&mut self, sheet: usize, p: &[u8], limits: Limits) -> Result<Table> {
        let outputs = Area::parse_binary(p, limits)?;
        let start = self.areas.len();
        // The top and left edges hold the trial values and the formulas
        // being tested. A two-input table puts its formula in the corner.
        let (row, col) = outputs.top_left();
        let flags = p.get(32).copied();
        let left = col.saturating_sub(1);
        let first = if flags.is_some_and(|f| f & 2 == 0) {
            // A one-input table can have an unrelated label in the corner.
            self.areas
                .push((sheet, sheet, [row, outputs.row_last, left, left]));
            col
        } else {
            left
        };
        // Include the outputs so a grid edit can mark the whole table
        // by its first result without expanding an untrusted rectangle.
        self.areas.push((
            sheet,
            sheet,
            [
                row.saturating_sub(1),
                outputs.row_last,
                first,
                outputs.col_last,
            ],
        ));
        // A single input uses the first slot for either orientation.
        // Deleted inputs retain their old addresses, which Excel ignores.
        if let Some(flags) = flags {
            for (at, live) in [(16, flags & 4 == 0), (24, flags & 10 == 2)] {
                if live {
                    let (r, c) = (get(p, at)?, get(p, at + 4)?);
                    self.areas.push((sheet, sheet, [r, r, c, c]));
                }
            }
        }
        Ok(Table {
            outputs,
            inputs: start..self.areas.len(),
        })
    }
}
