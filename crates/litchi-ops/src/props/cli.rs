//! Preserve the distinction between command-line and JSON assignments.

use super::{Key, KeyRepr, Props, Result, invalid_entry, split_entry};

impl<'a> Props<'a> {
    /// Parse command-line `--prop` arguments. Spreadsheet cells can infer
    /// numbers from `value` here. Ordinary Rust and JSON strings stay text.
    ///
    /// # Errors
    ///
    /// Returns [`crate::Code::InvalidArgument`] for a malformed assignment.
    pub fn from_cli(assignments: &'a [String]) -> Result<Self> {
        let mut props = Self::with_capacity(assignments.len());
        for arg in assignments {
            let (name, value) = split_entry(arg).ok_or_else(invalid_entry)?;
            let key = if name.eq_ignore_ascii_case("value")
                && let Ok(bytes) = name.as_bytes().try_into()
            {
                Key(KeyRepr::CliValue(bytes))
            } else {
                Key::new(name)
            };
            props.push(key, value);
        }
        Ok(props)
    }

    /// CLI values and explicit types require an unambiguous value.
    /// Untyped API calls keep the format's existing ordered assignments.
    #[cfg(any(feature = "ods", feature = "numbers", feature = "odt"))]
    pub(crate) fn types_cell_value(&self) -> bool {
        self.iter().any(|(key, _)| {
            matches!(key.0, KeyRepr::CliValue(_)) || key.eq_ignore_ascii_case("type")
        })
    }

    /// A command-line decimal. Even an explicitly typed number may need
    /// the original spelling of an equal stored value.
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
        crate::import::number_syntax(text).then_some(text)
    }

    #[cfg(any(feature = "xls", feature = "xlsx", feature = "xlsb", feature = "ods"))]
    pub(crate) fn cell_number(&self) -> Option<(f64, &str)> {
        let token = self.cell_decimal()?;
        if self.iter().any(|(key, _)| key.eq_ignore_ascii_case("type")) {
            return None;
        }
        Some((crate::import::workbook_number(token.parse().ok()?)?, token))
    }
}

#[cfg(all(
    test,
    any(feature = "xls", feature = "xlsx", feature = "xlsb", feature = "ods")
))]
mod tests {
    use super::Props;

    #[test]
    fn only_untyped_command_line_values_use_import_number_syntax() {
        for (text, expected) in [
            ("3", 3.0),
            ("-3", -3.0),
            ("+3", 3.0),
            ("3.50", 3.5),
            (".5", 0.5),
            ("1e3", 1000.0),
            ("01234", 1234.0),
            ("12345678901234567890", 1.234_567_890_123_456_7e19),
        ] {
            let args = [format!("VaLuE={text}")];
            let props = Props::from_cli(&args).unwrap().into_owned();
            assert_eq!(props.cell_number(), Some((expected, text)));
            assert_eq!(props.as_slice()[0].0.as_str(), "VaLuE");
            assert_eq!(Props::from_wire([("value", text)]).cell_number(), None);
            let json = serde_json::to_string(&props).unwrap();
            let batch: Props<'_> = serde_json::from_str(&json).unwrap();
            assert_eq!(batch.cell_number(), None);
        }
        for text in [
            "0x10",
            "1,5",
            "50%",
            "NaN",
            "inf",
            "",
            " 3",
            "3 ",
            "true",
            "2026-01-02",
            "#N/A",
            "$5",
            "1e400",
            "1e-320",
        ] {
            let args = [format!("value={text}")];
            assert_eq!(
                Props::from_cli(&args).unwrap().cell_number(),
                None,
                "{text:?}"
            );
        }
        for args in [["type=string", "value=3"], ["value=3", "type=string"]] {
            assert_eq!(
                Props::from_cli(&args.map(String::from))
                    .unwrap()
                    .cell_number(),
                None
            );
        }
    }
}
