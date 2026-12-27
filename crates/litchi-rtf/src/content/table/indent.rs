//! Row indentation and its fallback in the row grid.

use super::{MAX_TABLE_GEOMETRY_TWIPS, TableIndent, TableIndentUnit as Unit, TableRowGeometry};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Indent {
    Typed(TableIndent),
    Source(Option<i32>, Option<i32>),
}

impl TableRowGeometry {
    pub(crate) fn read_indent(&mut self, unit: Option<i32>, value: Option<i32>) {
        self.indent = Some(Indent::Source(unit, value));
    }

    // Word uses the half-gap only when neither horizontal padding
    // declares twips. Right padding alone leaves the left side at zero.
    pub(super) fn with_row_padding(mut self, padding: &super::TableEdgeDistances) -> Self {
        use super::TableDistanceUnit::Twips;
        self.indent_padding = match (padding.left.unit, padding.right.unit) {
            (Some(Twips), _) => Some(padding.left.value.unwrap_or(0)),
            (_, Some(Twips)) => Some(0),
            _ => None,
        };
        self
    }

    pub(crate) const fn effective_left_padding(self) -> u16 {
        match (self.indent_padding, self.half_gap_twips) {
            (Some(n), _) | (None, Some(n)) => n,
            _ => 0,
        }
    }

    /// Word reads unit 3 in twips. For the other known units it takes
    /// the beginning of the first cell's text from the row grid.
    #[must_use]
    pub const fn indent(self) -> Option<TableIndent> {
        let value = match self.indent {
            Some(Indent::Typed(value)) => return Some(value),
            Some(Indent::Source(Some(3), Some(value))) => value,
            Some(Indent::Source(Some(3), None)) => 0,
            Some(Indent::Source(None | Some(0..=2), _)) => {
                let mut start = 0i32;
                if let Some(left) = self.left_edge_twips {
                    start = left;
                }
                start.saturating_add(self.effective_left_padding() as i32)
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

    pub(crate) fn wire_indent(self) -> Option<(Option<i32>, Option<i32>)> {
        match self.indent? {
            Indent::Source(code, value) => Some((code, value)),
            Indent::Typed(indent) => {
                let unit = match indent.unit() {
                    Unit::Nil => 0,
                    Unit::Auto => 1,
                    Unit::Percent => 2,
                    Unit::Twips => 3,
                };
                Some((Some(unit), Some(indent.value())))
            },
        }
    }

    /// The numeric `\tblindtype` code if its unit is not recognized.
    #[must_use]
    pub const fn unknown_indent_unit(self) -> Option<i32> {
        match self.indent {
            Some(Indent::Source(Some(unit), _)) if unit < 0 || unit > 3 => Some(unit),
            _ => None,
        }
    }

    /// The row has a source indent that cannot be represented in twips.
    #[must_use]
    pub const fn has_unresolved_indent(self) -> bool {
        self.indent.is_some() && self.indent().is_none()
    }
}
