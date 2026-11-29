//! Shared formulas (`ShrFmla`, [MS-XLS] 2.4.260) as the worksheet reader
//! keeps them: the template token stream and the range of cells that use it.
//!
//! A Formula record of a shared-formula cell holds only a `PtgExp` pointing
//! at the first cell of its group. [`crate::shared_formula::SharedFormula::tokens`] is the template
//! those cells share; its relative references (`PtgRefN`, `PtgAreaN`) resolve
//! against each using cell, for example through
//! [`crate::formula_expr::decode`] with that cell as the origin.

/// One shared-formula template and the cells it covers.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SharedFormula {
    first_row: u16,
    last_row: u16,
    first_column: u8,
    last_column: u8,
    anchor: (u16, u16),
    tokens: Box<[u8]>,
}

impl SharedFormula {
    pub(crate) fn new(
        (first_row, last_row): (u16, u16),
        (first_column, last_column): (u8, u8),
        anchor: (u16, u16),
        tokens: &[u8],
    ) -> Self {
        Self {
            first_row,
            last_row,
            first_column,
            last_column,
            anchor,
            tokens: tokens.into(),
        }
    }

    /// The zero-based first and last rows of the covered range.
    #[must_use]
    pub const fn rows(&self) -> (u16, u16) {
        (self.first_row, self.last_row)
    }

    /// The zero-based first and last columns of the covered range.
    #[must_use]
    pub const fn columns(&self) -> (u8, u8) {
        (self.first_column, self.last_column)
    }

    /// The zero-based `(row, column)` the cells' `PtgExp` tokens name: the
    /// first cell that uses the formula.
    #[must_use]
    pub const fn anchor(&self) -> (u16, u16) {
        self.anchor
    }

    /// The template `rgce` token stream.
    #[must_use]
    pub fn tokens(&self) -> &[u8] {
        &self.tokens
    }

    /// Whether the zero-based cell lies inside the covered range.
    #[must_use]
    pub fn contains(&self, row: u32, column: u32) -> bool {
        (u32::from(self.first_row)..=u32::from(self.last_row)).contains(&row)
            && (u32::from(self.first_column)..=u32::from(self.last_column)).contains(&column)
    }
}

#[cfg(test)]
mod tests {
    use super::SharedFormula;

    #[test]
    fn covers_its_range() {
        let shared = SharedFormula::new((1, 4), (2, 3), (1, 2), &[0x4C, 0, 0, 0, 0xC0]);
        assert!(shared.contains(1, 2));
        assert!(shared.contains(4, 3));
        assert!(!shared.contains(5, 3));
        assert!(!shared.contains(1, 4));
        assert_eq!(shared.anchor(), (1, 2));
        assert_eq!(shared.tokens().len(), 5);
    }
}
