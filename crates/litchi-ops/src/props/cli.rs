//! Preserve the distinction between command-line and JSON assignments.

use super::{KeyRepr, Props, Result, wire_entries};

impl<'a> Props<'a> {
    /// Parse command-line `--prop` arguments. Spreadsheet cells can infer
    /// numbers from `value` here. Ordinary Rust and JSON strings stay text.
    ///
    /// # Errors
    ///
    /// Returns [`crate::Code::InvalidArgument`] for a malformed assignment.
    pub fn from_cli(assignments: &'a [String]) -> Result<Self> {
        let mut props = Self::from_props(wire_entries(assignments))?;
        for (key, _) in &mut props.pairs {
            if let KeyRepr::Text(name) = &key.0
                && name.eq_ignore_ascii_case("value")
            {
                key.0 = KeyRepr::CliValue(name.clone());
            }
        }
        Ok(props)
    }

    /// An untyped decimal token. Check for an explicit type in either order.
    #[cfg(any(
        feature = "xls",
        feature = "xlsx",
        feature = "xlsb",
        feature = "ods",
        feature = "numbers"
    ))]
    pub(crate) fn cell_decimal(&self) -> Option<&str> {
        let (_, value) = self
            .iter()
            .find(|(key, _)| matches!(key.0, KeyRepr::CliValue(_)))?;
        let text = value.as_text()?;
        (crate::import::number_syntax(text)
            && !self.iter().any(|(key, _)| key.eq_ignore_ascii_case("type")))
        .then_some(text)
    }

    #[cfg(any(feature = "xls", feature = "xlsx", feature = "xlsb", feature = "ods"))]
    pub(crate) fn cell_number(&self) -> Option<f64> {
        crate::import::workbook_number(self.cell_decimal()?.parse().ok()?)
    }
}
