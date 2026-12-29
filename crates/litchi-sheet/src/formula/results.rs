//! Follow changed inputs to their direct and indirect readers, in any
//! worksheet order. Ranges and array outputs stay sparse.

mod inputs;
use crate::{Cell, Rect};
pub use inputs::{Event, Sources, date_sensitive};
use std::collections::{HashMap, HashSet};

type Key = (usize, Cell);

/// References at the original, pre-edit coordinates of a workbook.
#[derive(Default)]
pub struct Dependencies {
    links: Vec<(Key, Key)>,
    ranges: Vec<(usize, Rect, Key)>,
    outputs: HashMap<Key, Rect>,
    pending: Vec<Key>,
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
        let mut ranges = Ranges::default();
        for &(sheet, area, reader) in &self.ranges {
            ranges.insert(sheet, area, reader);
        }
        while let Some(key @ (sheet, at)) = self.pending.pop() {
            if !seen.insert(key) {
                continue;
            }
            let first = self.links.partition_point(|&(input, _)| input < key);
            if let Some(&area) = self.outputs.get(&key) {
                for &((tab, cell), reader) in &self.links[first..] {
                    if tab != sheet || cell.row().get() >= area.end().0 {
                        break;
                    }
                    if area.contains(cell) {
                        self.pending.push(reader);
                    }
                }
                for &(tab, input, reader) in &self.ranges {
                    if tab == sheet && overlaps(input, area) {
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
                ranges.visit(sheet, at, &mut self.pending);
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

// As in the BIFF8 shift planner, index each rectangle in at most four
// blocks. Doubled centre coordinates distinguish the power-of-two levels.
#[derive(Default)]
struct Ranges {
    sizes: Vec<(u32, u32)>,
    blocks: HashMap<(usize, u32, u32), Vec<(Rect, Key)>>,
}

impl Ranges {
    fn insert(&mut self, sheet: usize, area: Rect, reader: Key) {
        let (h, w) = (
            area.rows().next_power_of_two(),
            area.columns().next_power_of_two(),
        );
        if !self.sizes.contains(&(h, w)) {
            self.sizes.push((h, w));
        }
        for r in area.start().row().get() / h..=(area.end().0 - 1) / h {
            for c in area.start().column().get() / w..=(area.end().1 - 1) / w {
                self.blocks
                    .entry((sheet, (2 * r + 1) * h, (2 * c + 1) * w))
                    .or_default()
                    .push((area, reader));
            }
        }
    }

    fn visit(&mut self, sheet: usize, at: Cell, pending: &mut Vec<Key>) {
        let centre = |v: u32, n: u32| (2 * (v / n) + 1) * n;
        for &(h, w) in &self.sizes {
            let key = (
                sheet,
                centre(at.row().get(), h),
                centre(at.column().get(), w),
            );
            if let Some(block) = self.blocks.get_mut(&key) {
                block.retain(|&(area, reader)| {
                    let hit = area.contains(at);
                    if hit {
                        pending.push(reader);
                    }
                    !hit
                });
            }
        }
    }
}
