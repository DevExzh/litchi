//! Change evaluation order without recompiling formulas or rebuilding styles.

use super::{CF, CF_EX, CF12, Edit, RefusalKind, Result, refused, u16_at};

impl Edit {
    /// Move a classic conditional format from `current` to `priority`.
    /// The worksheet is zero-based. The priorities are one-based. Intervening
    /// rules retain their relative order.
    ///
    /// # Errors
    ///
    /// Requires a contiguous sequence of single-rule CondFmt/CF pairs.
    /// Refuses explicit CF12 or CFEx priorities, grouped or continued rules
    /// and positions outside the existing sequence.
    pub fn set_format_priority(&mut self, sheet: usize, current: u16, priority: u16) -> Result<()> {
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        let units = self.format_units(&layout);
        if current == 0 || priority == 0 || usize::from(current.max(priority)) > units.len() {
            return Err(refused(
                RefusalKind::InvalidValue,
                "priority must be between one and the sheet's rule count",
            ));
        }
        if units.len() > usize::from(u16::MAX)
            || layout.tail().any(|(_, r)| matches!(r.kind, CF_EX | CF12))
            || layout.tail().filter(|(_, r)| r.kind == CF).count() != units.len()
            || units.windows(2).any(|pair| pair[0].1 != pair[1].0)
            || units.iter().any(|&(first, end, future, _)| {
                future
                    || end != first + 2
                    || u16_at(layout.records[first].payload(&self.stream), 0) != 1
                    || layout
                        .records
                        .get(end)
                        .is_some_and(|r| r.kind == super::stream::CONTINUE)
            })
        {
            return Err(refused(
                RefusalKind::UnsupportedContent,
                "reordering requires consecutive, single-rule classic formats without CFEx or CF12",
            ));
        }
        // In this grammar priority is the physical order. Rotate each
        // complete header/rule pair without touching the rest of the sheet.
        let from = usize::from(current - 1);
        let to = usize::from(priority - 1);
        let start = layout.records[units[from.min(to)].0].start;
        let end = layout.records[units[from.max(to)].1 - 1].end;
        let size = layout.records[units[from].1 - 1].end - layout.records[units[from].0].start;
        self.operations = self.next_operation()?;
        if from < to {
            self.stream[start..end].rotate_left(size);
        } else if from > to {
            self.stream[start..end].rotate_right(size);
        }
        Ok(())
    }
}
