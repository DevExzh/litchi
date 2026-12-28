//! Table and cell precedence for the reader and target writers.

use super::{CellMargins, TableBorders};

impl CellMargins {
    /// Inherit each margin that is not set on this cell or region.
    #[must_use]
    pub fn over(self, fallback: Self) -> Self {
        Self {
            top: self.top.or(fallback.top),
            left: self.left.or(fallback.left),
            bottom: self.bottom.or(fallback.bottom),
            right: self.right.or(fallback.right),
        }
    }
}

impl TableBorders {
    /// Use the fallback for each edge without a direct line.
    #[must_use]
    pub fn over(self, fallback: Self) -> Self {
        Self {
            top: self.top.or(fallback.top),
            left: self.left.or(fallback.left),
            bottom: self.bottom.or(fallback.bottom),
            right: self.right.or(fallback.right),
            inside_horizontal: self.inside_horizontal.or(fallback.inside_horizontal),
            inside_vertical: self.inside_vertical.or(fallback.inside_vertical),
        }
    }

    /// Resolve cell lines over the table. The flags select outer edges in
    /// top, left, bottom, right order. Inner edges use the corresponding grid line.
    #[must_use]
    pub fn for_cell(self, cell: Self, [top, left, bottom, right]: [bool; 4]) -> Self {
        Self {
            top: cell.top.or(if top {
                self.top
            } else {
                self.inside_horizontal
            }),
            left: cell.left.or(if left {
                self.left
            } else {
                self.inside_vertical
            }),
            bottom: cell.bottom.or(if bottom {
                self.bottom
            } else {
                self.inside_horizontal
            }),
            right: cell.right.or(if right {
                self.right
            } else {
                self.inside_vertical
            }),
            ..Self::default()
        }
    }
}
