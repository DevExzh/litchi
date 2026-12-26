//! Estimate replay in command order. Each edit keeps its two workbook
//! endpoints and the patch images of the parts that changed.
use super::{BatchItem, Key, Props, SemanticLimits};
use crate::batch::execute::ROW_LOOKAHEAD;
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
        .map(Patch::inline_string_xml_len)
        .sum()
}

/// The native edit that the next command can join.
enum Run {
    Other,
    Cells,
    /// Rows of one group, the cells since its last row, and whether the
    /// group has any cells: those share one edit behind that of the rows.
    Rows(usize, bool),
}

impl Run {
    /// Advance by one command. Returns whether it starts another edit.
    fn starts(&mut self, row: bool, cell: bool) -> bool {
        let (next, starts) = match (&*self, row, cell) {
            (&Self::Rows(gap, cells), true, _) if gap < ROW_LOOKAHEAD => {
                (Self::Rows(0, cells), false)
            },
            (_, true, _) => (Self::Rows(0, false), true),
            (&Self::Rows(gap, cells), _, true) => (Self::Rows(gap + 1, true), !cells),
            (old, _, true) => (Self::Cells, !matches!(old, Self::Cells)),
            _ => (Self::Other, true),
        };
        *self = next;
        starts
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
        let mut run = Run::Other;
        // A run also ends at the staging limit. Half of it leaves room for
        // what admission charges beyond the text itself.
        let mut staged = 0;
        for (i, item) in items.iter().enumerate() {
            let Some(p) = item.props.as_ref() else {
                continue;
            };
            let path = item.path.as_deref().unwrap_or_default();
            let step = path.rsplit('/').next().unwrap_or_default();
            let sheet = item.kind.as_deref() == Some("sheet");
            if sheet {
                tab += 1;
            }
            let row =
                step.starts_with("row[") || step.as_bytes().first().is_some_and(u8::is_ascii_digit);
            let cell = p.len() == 1 && matches!(p.as_slice()[0].0.as_str(), "value" | "formula");
            let n = if row {
                step.split_once(':')
                    .and_then(|(a, z)| {
                        Some(z.parse::<usize>().ok()? + 1 - a.parse::<usize>().ok()?)
                    })
                    .unwrap_or(1)
            } else {
                1
            };
            let size = if sheet {
                713 + Patch::sheet_entry_overhead() + payload(p)
            } else if row {
                (40 + 24 * p.len()) * n
            } else if cell {
                96 + payload(p)
            } else {
                1024 + payload(p)
            };
            // Consecutive scalar assignments and row assignments are staged
            // as runs. A change record is retained for every expanded target.
            let s = &mut b.sheets[tab];
            staged += size;
            if run.starts(row, cell) || staged > limits.max_staged_bytes() / 2 {
                staged = size;
                b.edits += 1;
                b.room = b.room.saturating_sub(2 * b.book + 2 * s.part + 2048);
            }
            // Beside the new endpoint and part image, a grown part buffer can
            // keep twice its text, in this patch and as the next one's source.
            // The cells of a group follow all of its rows: both endpoints and
            // both part images of their edit hold each row once more.
            let copies = if row { 8 } else { 4 };
            b.room = b
                .room
                .saturating_sub(copies * size + n * size_of::<Change>());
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
            // A note adds a drawing shape, and its text is held more often.
            let growth = if props.get(Key::wire("author")).is_some() {
                1024 + 2 * payload(props)
            } else {
                128 + payload(props)
            };
            let copies = if index == 0 || props.get(Key::wire("scope")).is_some() {
                4 * (self.edits + 1)
            } else {
                4
            };
            // Splicing into a sheet can double the capacity of both images.
            let images = 2 * self.book + 4 * s.part;
            (0, growth, images + 4096 + copies * growth)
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{BatchMode, create};
    use litchi_core::FileFormat;

    fn item(
        path: String,
        key: &'static str,
        value: impl Into<crate::PropValue<'static>>,
    ) -> BatchItem<'static> {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::new().with(Key::wire(key), value));
        item
    }

    /// Below the real charge a dump would fail its replay, and far above
    /// it the dump would drop layout that fits.
    #[test]
    fn the_estimate_covers_the_replay_and_stays_near_it() {
        let limit = SemanticLimits::default().max_snapshot_bytes();
        let blank = create(FileFormat::Xlsx).unwrap();
        // Rows, every how many rows a height, text length, cells per row.
        for (rows, step, text, columns) in [
            (1200, 1, 0, 1),
            (1200, 5, 12, 2),
            (14, 2, 900, 20),
            (40, 3, 40, 12),
            (90, 40, 2000, 1),
            (90, 1000, 2000, 1),
            (20, 7, 30_000, 1),
            (900, 1000, 30, 1),
        ] {
            let mut items = vec![item("/sheet[1]".into(), "name", "Data")];
            for r in 1..=rows {
                if r % step == 0 {
                    let height = 17 + (r / step % 2) as i64;
                    items.push(item(format!("/sheet[1]/row[{r}]"), "height", height));
                }
                for c in 0..columns {
                    let path = format!("/sheet[1]/{}{r}", char::from(b'A' + c));
                    items.push(if text == 0 {
                        item(path, "value", r as i64)
                    } else {
                        item(path, "value", "<b&_x0001_".repeat(text / 10 + 1))
                    });
                }
            }
            let mut budget = Budget::new(&items, 1);
            for (key, value) in [
                ("orientation", "landscape"),
                ("freeze", "B2"),
                ("merge", "Y1:Z1,Y2:Z2"),
                ("margin.left", "0.5"),
                ("printArea", "A1:C9"),
            ] {
                let next = item("/sheet[1]".into(), key, value);
                assert!(budget.admit(1, next.props.as_ref(), 0).is_some());
                items.push(next);
            }
            let estimate = limit - budget.room;
            let replay = blank.batch(&items, BatchMode::Atomic).unwrap();
            let actual = replay.diagnostics().snapshot_bytes();
            assert!(
                actual <= estimate,
                "{rows}/{step}/{text}: {actual} > {estimate}"
            );
            assert!(
                2 * estimate < 5 * actual,
                "{rows}/{step}/{text}: {actual} << {estimate}"
            );
        }
    }

    #[test]
    fn notes_are_priced_with_their_drawings() {
        let limit = SemanticLimits::default().max_snapshot_bytes();
        let blank = create(FileFormat::Xlsx).unwrap();
        for text in [8, 3000] {
            let mut items = vec![item("/sheet[1]".into(), "name", "Data")];
            let mut budget = Budget::new(&items, 1);
            for row in 1..=40 {
                let mut note = BatchItem::new("add");
                note.parent = Some("/sheet[1]".into());
                note.kind = Some("comment".into());
                let props = Props::new()
                    .with(Key::wire("ref"), format!("B{row}"))
                    .with(Key::wire("author"), "Ann")
                    .with(Key::wire("text"), "n".repeat(text));
                assert!(budget.admit(1, Some(&props), 0).is_some());
                note.props = Some(props);
                items.push(note);
            }
            let replay = blank.batch(&items, BatchMode::Atomic).unwrap();
            let actual = replay.diagnostics().snapshot_bytes();
            let estimate = limit - budget.room;
            assert!(actual <= estimate, "{text}: {actual} > {estimate}");
            assert!(estimate < 3 * actual, "{text}: {actual} << {estimate}");
        }
    }
}
