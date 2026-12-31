//! Reverse index for formula inputs, including rectangular results and repeated cells.

use std::collections::BTreeMap;

#[derive(Clone, Copy, Default)]
pub struct Area {
    pub sheet: usize,
    pub lo: [u32; 2],
    pub hi: [u32; 2],
}

impl Area {
    pub fn overlaps(self, b: Self) -> bool {
        self.sheet == b.sheet && (0..2).all(|i| self.lo[i] <= b.hi[i] && b.lo[i] <= self.hi[i])
    }
}

type Block = (usize, [u32; 2], [u32; 2]);

// A range occupies at most four blocks at its own scale. A notification
// checks only occupied blocks, even for a million repeated rows.
#[derive(Default)]
pub struct Readers {
    scales: Vec<[u32; 2]>,
    blocks: BTreeMap<Block, Vec<(Area, usize)>>,
}

impl Readers {
    pub fn is_empty(&self) -> bool {
        self.scales.is_empty()
    }

    pub fn add(&mut self, area: Area, index: usize) {
        let scale = [0, 1].map(|i| (area.hi[i] - area.lo[i] + 1).next_power_of_two());
        if !self.scales.contains(&scale) {
            self.scales.push(scale);
        }
        for r in area.lo[0] / scale[0]..=area.hi[0] / scale[0] {
            for c in area.lo[1] / scale[1]..=area.hi[1] / scale[1] {
                self.blocks
                    .entry((area.sheet, scale, [r, c]))
                    .or_default()
                    .push((area, index));
            }
        }
    }

    pub fn visit(&mut self, at: Area, pending: &mut Vec<usize>) {
        for &scale in &self.scales {
            let key = |p: [u32; 2]| (at.sheet, scale, [p[0] / scale[0], p[1] / scale[1]]);
            for (_, block) in self.blocks.range_mut(key(at.lo)..=key(at.hi)) {
                block.retain(|&(a, i)| {
                    let hit = a.overlaps(at);
                    if hit {
                        pending.push(i);
                    }
                    !hit
                });
            }
        }
    }
}
