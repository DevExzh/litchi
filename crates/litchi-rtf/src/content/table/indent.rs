//! Row indentation and its fallback in the row grid.

use super::{MAX_TABLE_GEOMETRY_TWIPS, TableIndent, TableIndentUnit as Unit, TableRowGeometry};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Indent {
    Typed(TableIndent),
    Source(i32, i32),
}

impl TableRowGeometry {
    pub(crate) fn read_indent(&mut self, unit: i32, value: i32) {
        self.indent = Some(Indent::Source(unit, value));
    }

    /// Word reads unit 3 in twips. For the other known units it takes
    /// the beginning of the first cell's text from the row grid.
    #[must_use]
    pub const fn indent(self) -> Option<TableIndent> {
        let value = match self.indent {
            Some(Indent::Typed(value)) => return Some(value),
            Some(Indent::Source(3, value)) => value,
            Some(Indent::Source(0..=2, _)) => {
                let mut start = 0i32;
                if let Some(left) = self.left_edge_twips {
                    start = left;
                }
                if let Some(gap) = self.half_gap_twips {
                    start = start.saturating_add(gap as i32);
                }
                start
            },
            _ => return None,
        };
        if value.unsigned_abs() > MAX_TABLE_GEOMETRY_TWIPS.cast_unsigned() {
            return None;
        }
        Some(TableIndent {
            unit: Unit::Twips,
            value,
        })
    }

    pub(crate) fn wire_indent(self) -> Option<(i32, i32)> {
        match self.indent? {
            Indent::Source(code, value) => Some((code, value)),
            Indent::Typed(indent) => {
                let unit = match indent.unit() {
                    Unit::Nil => 0,
                    Unit::Auto => 1,
                    Unit::Percent => 2,
                    Unit::Twips => 3,
                };
                Some((unit, indent.value()))
            },
        }
    }

    /// The row has a source indent that cannot be represented in twips.
    #[must_use]
    pub const fn has_unresolved_indent(self) -> bool {
        self.indent.is_some() && self.indent().is_none()
    }
}
