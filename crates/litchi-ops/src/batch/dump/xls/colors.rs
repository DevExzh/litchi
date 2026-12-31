//! A custom palette entry can require an extra command. Keep the ordinary
//! values and layout first when the replay would run out of history.
use super::super::{Code, Error, FileFormat, Out, Props, replay_cost, trial};
use crate::Key;

#[derive(Default)]
pub(in crate::batch::dump) struct Colors {
    pub(in crate::batch::dump) pending: Props<'static>,
    cells: Vec<(String, Props<'static>)>,
}

impl Colors {
    pub(in crate::batch::dump) fn collect(
        &mut self,
        path: &str,
        style: &mut Props<'static>,
        rich: bool,
    ) {
        if self.pending.is_empty() {
            return;
        }
        let mut colors = std::mem::take(&mut self.pending);
        if rich {
            // Set the base font before the run overrides.
            for (key, value) in colors {
                style.push(key, value);
            }
            return;
        }
        if let Some(pattern) = style.get(Key::wire("fillPattern")) {
            colors.push(Key::wire("fillPattern"), pattern.clone());
        }
        self.cells.push((path.to_owned(), colors));
    }

    pub(in crate::batch::dump) fn emit(self, out: &mut Out, source: usize) {
        let count = self.cells.len();
        if count == 0 {
            return;
        }
        let start = out.items.len();
        let (_, budget, size) = replay_cost::remaining(&out.items, source, 0, &mut None);
        let skipped = || {
            Error::new(
                Code::UnsupportedProperty,
                "dump skipped custom XLS cell colors at the replay limit",
            )
        };
        if budget == 0 {
            out.warnings.push(skipped());
            return;
        }
        let before = out
            .items
            .iter()
            .position(|i| {
                replay_cost::assigns(i, "protect")
                    || replay_cost::assigns(i, "workbook.lockStructure")
            })
            .unwrap_or(start);
        for (path, colors) in self.cells {
            out.set(&path, colors);
        }
        out.items[before..].rotate_right(count);
        let mut ranks = vec![0; out.items.len()];
        for (i, rank) in ranks[before..before + count].iter_mut().enumerate() {
            *rank = i as u32 + 1;
        }
        // Allow for the palette, new fonts, XFs and materialized blanks.
        let cost = 2 * (size + 4096 + 256 * count);
        let mut omitted = false;
        trial::settle(
            FileFormat::Xls,
            &mut out.items,
            &mut ranks,
            cost.saturating_mul(count + start - before) > budget,
            &|items, _| items.count().saturating_mul(cost),
            &mut |_, _, _| omitted = true,
        );
        if omitted {
            out.warnings.push(skipped());
        }
    }
}
