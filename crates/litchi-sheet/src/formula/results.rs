//! Follow changed inputs to their direct and indirect readers, in any
//! worksheet order. Ranges and array outputs stay sparse.

mod inputs;
use crate::{Cell, Rect};
pub use inputs::{Event, Sources, date_sensitive, displaced};
use litchi_core::sheet::shift::readers::{Area, Readers};
use std::collections::{HashMap, HashSet};

type Key = (usize, Cell);

/// References at the original, pre-edit coordinates of a workbook.
#[derive(Default)]
pub struct Dependencies {
    links: Vec<(Key, Key)>,
    ranges: Vec<(usize, Rect, Key)>,
    outputs: HashMap<Key, Rect>,
    pending: Vec<Key>,
    // Calculated table columns repeat the same formula text in each row.
    // Only the syntax can be shared. Resolve selectors at each caller.
    structured: Option<Box<(String, super::Expr)>>,
}

impl Dependencies {
    /// Record a formula's input, with zero-based sheet indices.
    pub fn reads(&mut self, reader: Key, sheet: usize, area: Rect) {
        if area == Rect::single(area.start()) {
            self.links.push(((sheet, area.start()), reader));
        } else {
            self.ranges.push((sheet, area, reader));
        }
    }

    /// Record an array's entire output, including absent followers.
    pub fn array(&mut self, sheet: usize, area: Rect) {
        if area != Rect::single(area.start()) {
            self.outputs.insert((sheet, area.start()), area);
        }
    }

    /// A changed value, or a formula that cannot keep its result.
    pub fn change(&mut self, cell: Key) {
        self.pending.push(cell);
    }

    /// Changed cells and the formulas that depend on them.
    #[must_use]
    pub fn affected(mut self) -> HashSet<Key> {
        let mut seen = HashSet::new();
        if self.pending.is_empty() {
            return seen;
        }
        self.links.sort_unstable_by_key(|&(input, _)| input);
        let mut ranges = Readers::default();
        for (i, &(sheet, area, _)) in self.ranges.iter().enumerate() {
            ranges.add(bounds(sheet, area), i);
        }
        let mut matches = Vec::new();
        while let Some(key @ (sheet, at)) = self.pending.pop() {
            if !seen.insert(key) {
                continue;
            }
            let first = self.links.partition_point(|&(input, _)| input < key);
            let output = self.outputs.get(&key).copied();
            if let Some(area) = output {
                for &((tab, cell), reader) in &self.links[first..] {
                    if tab != sheet || cell.row().get() >= area.end().0 {
                        break;
                    }
                    if area.contains(cell) {
                        self.pending.push(reader);
                    }
                }
            } else {
                for &(input, reader) in &self.links[first..] {
                    if input != key {
                        break;
                    }
                    self.pending.push(reader);
                }
            }
            let output = output.unwrap_or(Rect::single(at));
            ranges.visit(bounds(sheet, output), &mut matches);
            for i in matches.drain(..) {
                self.pending.push(self.ranges[i].2);
            }
        }
        seen
    }
}

fn overlaps(a: Rect, b: Rect) -> bool {
    a.start().row().get() < b.end().0
        && b.start().row().get() < a.end().0
        && a.start().column().get() < b.end().1
        && b.start().column().get() < a.end().1
}

fn bounds(sheet: usize, rect: Rect) -> Area {
    Area {
        sheet,
        lo: [rect.start().row().get(), rect.start().column().get()],
        hi: [rect.end().0 - 1, rect.end().1 - 1],
    }
}
