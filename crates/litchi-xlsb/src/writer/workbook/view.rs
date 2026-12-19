//! Workbook view choices of the builder.

use super::model::Builder;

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
}
