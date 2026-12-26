//! The cell `type` an Excel cell write accepts, with the texts and value
//! forms both workbook formats share.

use crate::value::{Scalar, Tokens};

/// A cell `type`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CellType {
    String,
    Number,
    Boolean,
    Date,
    Error,
    RichText,
}

/// The cell `type` an `add` or `set` writes, with OfficeCLI's
/// short spellings (`ExcelHandler.Set.Cells.cs`).
pub(crate) static CELL_TYPE: Tokens = Tokens::new(
    "cell type",
    &["string", "number", "boolean", "date", "error", "richtext"],
    &[("bool", 2), ("err", 4), ("num", 1), ("rich", 5), ("str", 0)],
);

pub(crate) const UNKNOWN: &str =
    "the cell type is string, number, boolean, date, error or richtext";
pub(crate) const NEEDS_RUNS: &str = "type=richtext needs runs, or a text value";
pub(crate) const RUNS_TYPE: &str = "runs is valid only with type=richtext";
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) const RUNS_VALUE: &str = "runs replaces the cell value: give one of them";
pub(crate) const NOT_FORMULA: &str = "type applies to a value, not a formula";
pub(crate) const NOT_CLEAR: &str = "type applies to a value, not clear";
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) const STORED_FORMULA: &str = "type converts a stored value, not a formula";
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) const ERROR_RUNS: &str = "an error value has no runs";
pub(crate) const ERROR_TEXT: &str = "an error value has no text form";
pub(crate) const NUMBER: &str = "the value is not a number";
pub(crate) const BOOLEAN: &str = "a boolean is true/false, yes/no or 1/0";
pub(crate) const DATE: &str = "a date is an ISO 8601 date or date-time";
pub(crate) const ERROR: &str = "the value is not an error value";
pub(crate) const ERROR_NAME: &str =
    "an error value is #NULL!, #DIV/0!, #VALUE!, #REF!, #NAME?, #NUM!, #N/A or #GETTING_DATA";
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) const RUNS: &str = "runs is a JSON array of run objects";

impl CellType {
    /// The type a coerced `type` value names.
    pub(crate) fn of(value: Option<Scalar<'_>>) -> Option<Self> {
        let Some(Scalar::Token(token)) = value else {
            return None;
        };
        // In the order of the tokens.
        [
            Self::String,
            Self::Number,
            Self::Boolean,
            Self::Date,
            Self::Error,
            Self::RichText,
        ]
        .get(CELL_TYPE.index(token)?)
        .copied()
    }
}

/// The boolean a text spells.
pub(crate) fn boolean(text: &str) -> Option<bool> {
    let text = text.trim();
    let spells = |words: [&str; 3]| words.iter().any(|word| text.eq_ignore_ascii_case(word));
    if spells(["true", "yes", "1"]) {
        Some(true)
    } else {
        spells(["false", "no", "0"]).then_some(false)
    }
}
