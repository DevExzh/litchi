//! Workbook view choices of the builder.

use super::model::{Builder, SheetSlot};

impl Builder {
    /// Set the leftmost tab independently of the active tab. Positions count
    /// all tabs in insertion order. A position past the last tab is ignored.
    pub fn set_first_tab(&mut self, position: usize) -> &mut Self {
        self.first_tab = Some(position);
        self
    }

    /// The chosen leftmost tab, if any.
    #[must_use]
    pub const fn first_tab(&self) -> Option<usize> {
        self.first_tab
    }

    /// Makes the tab at complete-catalog position `position` (worksheets
    /// and chart sheets in the order they were added) the active tab. A
    /// position past the last tab is ignored when building.
    pub fn set_active_tab(&mut self, position: usize) -> &mut Self {
        self.active_tab = Some(position);
        self
    }

    /// The tab that is active in the built workbook. The public workbook API
    /// exposes worksheets, so without a choice it is the first worksheet,
    /// also when a chart sheet was inserted before it.
    pub(super) fn active_position(&self) -> usize {
        self.active_tab
            .filter(|position| *position < self.sheet_order.len())
            .or_else(|| {
                self.sheet_order
                    .iter()
                    .position(|slot| matches!(slot, SheetSlot::Worksheet(_)))
            })
            .unwrap_or(0)
    }

    /// The chosen active tab, if any.
    #[must_use]
    pub const fn active_tab(&self) -> Option<usize> {
        self.active_tab
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::writer::Worksheet;

    #[test]
    fn the_chosen_tab_is_active_after_building() {
        let mut builder = Builder::new();
        builder.add_worksheet(Worksheet::new("First"));
        builder.add_worksheet(Worksheet::new("Second"));
        builder.set_active_tab(1);
        let package = builder.build().unwrap();
        assert_eq!(
            package.workbook().unwrap().active_catalog_position(),
            Some(1)
        );
    }

    #[test]
    fn only_the_active_tab_is_selected() {
        for active in [None, Some(1)] {
            let mut builder = Builder::new();
            for name in ["First", "Second", "Third"] {
                builder.add_worksheet(Worksheet::new(name));
            }
            if let Some(active) = active {
                builder.set_active_tab(active);
            }
            let package = builder.build().unwrap();
            let workbook = package.workbook().unwrap();
            for index in 0..3 {
                let selected = workbook.worksheet(index).unwrap().views()[0].tab_selected;
                assert_eq!(selected, index == active.unwrap_or(0), "{active:?} {index}");
            }
        }
    }
}
