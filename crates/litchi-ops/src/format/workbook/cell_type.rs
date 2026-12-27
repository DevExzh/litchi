//! Cell type names, conversions and diagnostics shared by workbook writers.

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

// The range schema exposes only writable types. Admission also recognizes
// unsupported OfficeCLI types so warning mode can skip just that key.
#[cfg(feature = "xls")]
pub(crate) static XLS_TYPES: Tokens = Tokens::new(
    "cell type",
    CELL_TYPE.values().split_at(5).0,
    &[("bool", 2), ("err", 4), ("num", 1), ("str", 0)],
);

#[cfg(feature = "ods")]
pub(crate) static ODS_TYPES: Tokens = Tokens::new(
    "cell type",
    CELL_TYPE.values().split_at(4).0,
    &[("bool", 2), ("num", 1), ("str", 0)],
);

#[cfg(any(feature = "xls", feature = "ods"))]
pub(crate) const fn assignment<S>(setter: S) -> crate::registry::Entry<S> {
    crate::registry::Entry {
        spec: crate::node::spec::PropSpec::new("type", crate::value::ValueType::Token(&CELL_TYPE)),
        access: crate::registry::Access::SetAndAdd(setter),
        constraint: crate::registry::Constraint::None,
        clear: false,
    }
}

pub(crate) const UNKNOWN: &str =
    "the cell type is string, number, boolean, date, error or richtext";
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) const NEEDS_RUNS: &str = "type=richtext needs runs, or a text value";
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) const RUNS_TYPE: &str = "runs is valid only with type=richtext";
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) const RUNS_VALUE: &str = "runs replaces the cell value: give one of them";
pub(crate) const NOT_FORMULA: &str = "type applies to a value, not a formula";
pub(crate) const NOT_CLEAR: &str = "type applies to a value, not clear";
pub(crate) const STORED_FORMULA: &str = "type converts a stored value, not a formula";
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) const ERROR_RUNS: &str = "an error value has no runs";
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) const ERROR_TEXT: &str = "an error value has no text form";
pub(crate) const NUMBER: &str = "the value is not a number";
pub(crate) const BOOLEAN: &str = "a boolean is true/false, yes/no or 1/0";
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "ods"))]
pub(crate) const DATE: &str = "a date is an ISO 8601 date or date-time";
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
pub(crate) const ERROR: &str = "the value is not an error value";
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls"))]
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

/// Keep the spelling of a type error detected after combining all assignments.
#[cfg(any(feature = "xls", feature = "ods"))]
pub(crate) fn spelled(props: &crate::Props<'_>, error: crate::Error) -> crate::Error {
    if error.property_wire() == Some("type")
        && let Some((key, _)) = props
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case("type"))
    {
        return error.with_property_wire(key.as_str());
    }
    error
}
