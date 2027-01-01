//! A custom palette entry can require an extra command. Keep the ordinary
//! values and layout first when the replay would run out of history.
use super::super::{Code, Error, Out, Props};
use super::groups::{self, Addition};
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
        // Allow for the palette, new fonts, XFs and materialized blanks.
        let growth = 4096 + 256 * self.cells.len();
        if groups::settle(out, source, self.cells, growth, Addition::Colors) {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                "dump skipped custom XLS cell colors at the replay limit",
            ));
        }
    }
}
