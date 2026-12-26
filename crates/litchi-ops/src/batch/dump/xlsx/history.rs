//! Estimate replay in command order. Each edit keeps its two workbook
//! endpoints and the patch images of the parts that changed.
use super::{BatchItem, Key, Props, SemanticLimits};
use litchi_xlsx::workbook::{Change, Patch};

/// A tab's insertion point for layout, before rows and cell values.
#[derive(Default, Clone, Copy)]
struct Sheet {
    slot: usize,
    before: usize,
    edits: usize,
    part: usize,
    widths: usize,
}

pub(super) struct Budget {
    room: usize,
    slots: usize,
    book: usize,
    edits: usize,
    widths: usize,
    sheets: Vec<Sheet>,
}

fn payload(props: &Props<'_>) -> usize {
    props
        .iter()
        .filter_map(|(_, v)| v.as_text())
        .map(|s| s.len() * 8)
        .sum()
}

/// Rows expanded by a row or row-band command, zero for other targets.
pub(super) fn rows(path: &str) -> usize {
    let step = path.rsplit('/').next().unwrap_or_default();
    if step.starts_with("row[") {
        return 1;
    }
    let Some((a, z)) = step.split_once(':') else {
        return 0;
    };
    match (a.parse::<u32>(), z.parse::<u32>()) {
        (Ok(a), Ok(z)) if z >= a && a > 0 => (z - a + 1) as usize,
        _ => 0,
    }
}

impl Budget {
    pub(super) fn new(items: &[BatchItem<'_>], count: usize) -> Self {
        let limits = SemanticLimits::default();
        let mut b = Self {
            room: limits.max_snapshot_bytes(),
            slots: limits.max_operations().saturating_sub(items.len()),
            book: 8192,
            edits: 0,
            widths: 0,
            sheets: vec![Sheet::default(); count + 1],
        };
        let mut tab = 1;
        let mut run = 0;
        for (i, item) in items.iter().enumerate() {
            let Some(p) = item.props.as_ref() else {
                continue;
            };
            let path = item.path.as_deref().unwrap_or_default();
            let sheet = item.kind.as_deref() == Some("sheet");
            if sheet {
                tab += 1;
            }
            let expanded = rows(path);
            let row = expanded != 0;
            let cell = p.len() == 1 && matches!(p.as_slice()[0].0.as_str(), "value" | "formula");
            let block = item.kind.as_deref() == Some("cells");
            let n = if block {
                p.iter()
                    .filter(|(key, _)| {
                        key.as_str().ends_with(".value") || key.as_str().ends_with(".formula")
                    })
                    .count()
            } else {
                expanded.max(1)
            };
            let size = if sheet {
                713 + Patch::sheet_entry_overhead() + payload(p)
            } else if row {
                (40 + 24 * p.len()) * n
            } else if cell || block {
                96 * n + payload(p)
            } else {
                1024 + payload(p)
            };
            // Consecutive scalar assignments and row assignments are staged
            // as runs. A change record is retained for every expanded target.
            let kind = if row {
                1
            } else if cell {
                2
            } else {
                0
            };
            let s = &mut b.sheets[tab];
            if run != kind || kind == 0 {
                b.edits += 1;
                b.room = b.room.saturating_sub(2 * b.book + 2 * s.part + 2048);
            }
            run = kind;
            b.room = b.room.saturating_sub(2 * size + n * size_of::<Change>());
            b.book += size;
            if sheet || (path == "/sheet[1]" && p.get(Key::wire("name")).is_some()) {
                s.slot = i + 1;
                s.before = b.book;
                s.edits = b.edits;
            } else {
                s.part += size;
            }
        }
        b
    }

    /// Tab-local columns can be written before the grid grows. Charge their
    /// markup in both endpoints of all remaining edits, and again in
    /// subsequent worksheet patches. Other optional items follow the grid.
    #[inline(never)]
    pub(super) fn admit(
        &mut self,
        index: usize,
        props: Option<&Props<'_>>,
        columns: usize,
    ) -> Option<usize> {
        let s = self.sheets.get_mut(index)?;
        let (slot, growth, cost) = if columns != 0 {
            let growth = 112;
            let cost = 2 * (s.before + self.widths + s.widths)
                + 2048
                + columns * size_of::<Change>()
                + 4 * growth * (self.edits - s.edits + 1);
            (s.slot, growth, cost)
        } else {
            let props = props?;
            let growth = 128 + payload(props);
            let copies = if index == 0 || props.get(Key::wire("scope")).is_some() {
                4 * (self.edits + 1)
            } else {
                4
            };
            (0, growth, 2 * (self.book + s.part) + 4096 + copies * growth)
        };
        self.slots = self.slots.checked_sub(1)?;
        self.room = self.room.checked_sub(cost)?;
        self.book += growth;
        s.part += growth;
        if slot != 0 {
            self.widths += growth;
            s.widths += growth;
        }
        Some(slot)
    }
}
