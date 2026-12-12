//! Archive-free semantic values for table cells.
//!
//! The value vocabulary is shared by concrete iWork owners and contains no
//! archive, wire, or application-model dependencies.

use std::fmt;

mod decimal;
pub use decimal::{Decimal, DecimalError};

/// Failure returned when an iWork semantic scalar is not finite.
#[derive(Debug, Clone, Copy, PartialEq, Eq, thiserror::Error)]
#[error("semantic scalar must be finite")]
pub struct FiniteF64Error;

/// A compact finite `f64` owned by the shared semantic API.
///
/// The inner value is private so public cell and formula values cannot be
/// constructed with NaN or infinity. Use [`FiniteF64::new`] or
/// [`TryFrom::try_from`] at an input boundary, and [`FiniteF64::get`] when a
/// native `f64` is required. Concrete format adapters convert this value to
/// their private wire representation only at the archive boundary.
#[derive(Debug, Clone, Copy, PartialEq, PartialOrd)]
#[repr(transparent)]
pub struct FiniteF64(f64);

impl FiniteF64 {
    /// Construct a finite semantic scalar.
    ///
    /// # Errors
    ///
    /// Returns [`FiniteF64Error`] for NaN or either infinity.
    pub const fn new(value: f64) -> Result<Self, FiniteF64Error> {
        if value.is_finite() {
            Ok(Self(value))
        } else {
            Err(FiniteF64Error)
        }
    }

    /// Return the finite scalar as a native `f64`.
    #[must_use]
    pub const fn get(self) -> f64 {
        self.0
    }
}

impl TryFrom<f64> for FiniteF64 {
    type Error = FiniteF64Error;

    fn try_from(value: f64) -> Result<Self, Self::Error> {
        Self::new(value)
    }
}

impl From<FiniteF64> for f64 {
    fn from(value: FiniteF64) -> Self {
        value.get()
    }
}

/// A typed display cache stored alongside a native formula reference.
#[derive(Debug, Clone, PartialEq)]
pub enum FormulaCachedValue {
    /// A finite numeric result.
    Number(FiniteF64),
    /// A textual result.
    Text(String),
    /// A Boolean result.
    Boolean(bool),
    /// An iWork date represented in Apple-epoch seconds.
    Date(FiniteF64),
    /// An iWork duration represented in seconds.
    Duration(FiniteF64),
}

impl FormulaCachedValue {
    /// Construct a finite numeric formula result.
    pub fn number(value: f64) -> Result<Self, FiniteF64Error> {
        FiniteF64::new(value).map(Self::Number)
    }

    /// Construct a finite iWork date formula result.
    pub fn date(value: f64) -> Result<Self, FiniteF64Error> {
        FiniteF64::new(value).map(Self::Date)
    }

    /// Construct a finite iWork duration formula result.
    pub fn duration(value: f64) -> Result<Self, FiniteF64Error> {
        FiniteF64::new(value).map(Self::Duration)
    }

    /// Convert the cache into a concrete format's cell value.
    #[must_use]
    pub fn into_value<T>(self) -> T
    where
        T: From<Self>,
    {
        T::from(self)
    }
}

/// Seconds between the Unix epoch and Apple's 2001-01-01 UTC epoch.
pub const APPLE_EPOCH_UNIX_OFFSET_SECONDS: f64 = 978_307_200.0;

/// A typed value stored in a table cell.
#[derive(Debug, Clone, Default, PartialEq)]
pub enum Value {
    /// An empty semantic value; physical presence is represented separately.
    #[default]
    Empty,
    /// User-entered text.
    Text(String),
    /// Numeric value.
    Number(FiniteF64),
    /// A numeric value whose exact spelling would be lost as binary64.
    Decimal(Decimal),
    /// Boolean value.
    Boolean(bool),
    /// Seconds since Apple's 2001-01-01 UTC epoch.
    Date(FiniteF64),
    /// Duration in seconds.
    Duration(FiniteF64),
    /// Formula source or rendered formula expression.
    Formula(String),
    /// Producer-reported cell error text.
    Error(String),
}

impl Value {
    /// Constructs a finite numeric value.
    ///
    /// # Errors
    ///
    /// Returns [`FiniteF64Error`] when `value` is NaN or infinite.
    pub fn number(value: f64) -> Result<Self, FiniteF64Error> {
        FiniteF64::new(value)
            .map(Self::Number)
            .map_err(|_error| FiniteF64Error)
    }

    /// Constructs a finite Apple-epoch date value.
    ///
    /// # Errors
    ///
    /// Returns [`FiniteF64Error`] when `value` is NaN or infinite.
    pub fn date(value: f64) -> Result<Self, FiniteF64Error> {
        FiniteF64::new(value)
            .map(Self::Date)
            .map_err(|_error| FiniteF64Error)
    }

    /// Constructs a finite duration measured in seconds.
    ///
    /// # Errors
    ///
    /// Returns [`FiniteF64Error`] when `value` is NaN or infinite.
    pub fn duration(value: f64) -> Result<Self, FiniteF64Error> {
        FiniteF64::new(value)
            .map(Self::Duration)
            .map_err(|_error| FiniteF64Error)
    }

    /// Constructs a date from Unix epoch seconds.
    ///
    /// # Errors
    ///
    /// Returns [`FiniteF64Error`] when the converted Apple-epoch value is not
    /// finite.
    pub fn date_from_unix_seconds(unix_seconds: f64) -> Result<Self, FiniteF64Error> {
        Self::date(unix_seconds - APPLE_EPOCH_UNIX_OFFSET_SECONDS)
    }

    /// Converts a date to Unix epoch seconds.
    #[must_use]
    pub fn date_as_unix_seconds(&self) -> Option<f64> {
        match self {
            Self::Date(seconds) => {
                let unix_seconds = seconds.get() + APPLE_EPOCH_UNIX_OFFSET_SECONDS;
                unix_seconds.is_finite().then_some(unix_seconds)
            },
            Self::Empty
            | Self::Text(_)
            | Self::Number(_)
            | Self::Decimal(_)
            | Self::Boolean(_)
            | Self::Duration(_)
            | Self::Formula(_)
            | Self::Error(_) => None,
        }
    }

    /// Returns whether the value is an explicit or implicit empty cell.
    #[must_use]
    pub const fn is_empty(&self) -> bool {
        matches!(self, Self::Empty)
    }

    /// Returns the semantic kind of this value.
    #[must_use]
    pub const fn cell_type(&self) -> Type {
        match self {
            Self::Empty => Type::Empty,
            Self::Text(_) => Type::Text,
            Self::Number(_) | Self::Decimal(_) => Type::Number,
            Self::Boolean(_) => Type::Boolean,
            Self::Date(_) => Type::Date,
            Self::Duration(_) => Type::Duration,
            Self::Formula(_) => Type::Formula,
            Self::Error(_) => Type::Error,
        }
    }

    /// Returns the display text used by CSV and text projections.
    #[must_use]
    pub fn as_text(&self) -> String {
        match self {
            Self::Empty => String::new(),
            Self::Decimal(value) => value.to_string(),
            Self::Text(value) | Self::Formula(value) => value.clone(),
            Self::Number(value) | Self::Date(value) | Self::Duration(value) => {
                value.get().to_string()
            },
            Self::Boolean(value) => value.to_string(),
            Self::Error(value) => format!("ERROR: {value}"),
        }
    }

    /// Converts numeric-compatible values to binary64 without allocating.
    ///
    /// This is a lossy accessor. A decimal may round to a nearby value or
    /// signed zero, and overflow returns `None`. Match [`Value::Decimal`]
    /// directly to preserve its full precision and exponent.
    #[must_use]
    pub fn as_number(&self) -> Option<f64> {
        match self {
            Self::Number(value) | Self::Date(value) | Self::Duration(value) => Some(value.get()),
            Self::Decimal(value) => value.as_f64(),
            Self::Text(value) => value
                .parse::<f64>()
                .ok()
                .filter(|parsed| parsed.is_finite()),
            Self::Boolean(value) => Some(if *value { 1.0 } else { 0.0 }),
            Self::Empty | Self::Formula(_) | Self::Error(_) => None,
        }
    }

    /// Converts boolean-compatible values without allocating.
    #[must_use]
    pub fn as_boolean(&self) -> Option<bool> {
        match self {
            Self::Boolean(value) => Some(*value),
            Self::Number(value) => Some(value.get() != 0.0),
            Self::Decimal(value) => Some(value.coefficient() != 0),
            Self::Text(value) => {
                if value.eq_ignore_ascii_case("true")
                    || value.eq_ignore_ascii_case("yes")
                    || value == "1"
                {
                    Some(true)
                } else if value.eq_ignore_ascii_case("false")
                    || value.eq_ignore_ascii_case("no")
                    || value == "0"
                {
                    Some(false)
                } else {
                    None
                }
            },
            Self::Empty | Self::Date(_) | Self::Duration(_) | Self::Formula(_) | Self::Error(_) => {
                None
            },
        }
    }
}

impl fmt::Display for Value {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        let text = self.as_text();
        if text.contains([',', '"', '\n']) {
            write!(formatter, "\"{}\"", text.replace('"', "\"\""))
        } else {
            formatter.write_str(&text)
        }
    }
}

/// The semantic kind of a table-cell value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Type {
    /// An empty semantic value; physical presence is represented separately.
    Empty,
    /// User-entered text.
    Text,
    /// Numeric value.
    Number,
    /// Boolean value.
    Boolean,
    /// Date value.
    Date,
    /// Duration value.
    Duration,
    /// Formula value.
    Formula,
    /// Error value.
    Error,
}

impl Type {
    /// Returns a stable human-readable name.
    #[must_use]
    pub const fn name(self) -> &'static str {
        match self {
            Self::Empty => "Empty",
            Self::Text => "Text",
            Self::Number => "Number",
            Self::Boolean => "Boolean",
            Self::Date => "Date",
            Self::Duration => "Duration",
            Self::Formula => "Formula",
            Self::Error => "Error",
        }
    }
}

/// One typed mutation in a transactional cell batch.
#[derive(Debug, Clone, PartialEq)]
pub struct Update {
    /// Zero-based row coordinate.
    pub row: usize,
    /// Zero-based column coordinate.
    pub column: usize,
    /// Final value for the coordinate.
    pub value: Value,
}

impl Update {
    /// Creates an update for a zero-based coordinate.
    #[must_use]
    pub const fn new(row: usize, column: usize, value: Value) -> Self {
        Self { row, column, value }
    }

    /// Creates an update that explicitly clears a coordinate.
    #[must_use]
    pub const fn clear(row: usize, column: usize) -> Self {
        Self::new(row, column, Value::Empty)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn values_report_types_and_convert_without_surprises() {
        let empty = Value::default();
        assert!(empty.is_empty());
        assert_eq!(empty.cell_type(), Type::Empty);

        let date = Value::date_from_unix_seconds(APPLE_EPOCH_UNIX_OFFSET_SECONDS + 123.5)
            .expect("finite date should construct");
        assert_eq!(date.cell_type(), Type::Date);
        assert_eq!(
            date.date_as_unix_seconds(),
            Some(APPLE_EPOCH_UNIX_OFFSET_SECONDS + 123.5)
        );
        assert_eq!(Value::Text("true".to_owned()).as_boolean(), Some(true));
        assert_eq!(Value::Text("123.45".to_owned()).as_number(), Some(123.45));
    }

    #[test]
    fn numeric_projection_can_round_without_changing_the_exact_cell() {
        for (input, rounded) in [
            ("9007199254740993", Some(9007199254740992.0_f64)),
            ("-1e-400", Some(-0.0)),
            ("1e400", None),
        ] {
            let value = Value::Decimal(input.parse().unwrap());
            assert_eq!(
                value.as_number().map(f64::to_bits),
                rounded.map(f64::to_bits)
            );
            assert_eq!(value.as_boolean(), Some(true));
            assert_eq!(value.as_text(), input);
        }
    }

    #[test]
    fn display_escapes_csv_values() {
        assert_eq!(Value::Text("Simple".to_owned()).to_string(), "Simple");
        assert_eq!(
            Value::Text("Hello, World".to_owned()).to_string(),
            "\"Hello, World\""
        );
        assert_eq!(
            Value::Text("Say \"Hi\"".to_owned()).to_string(),
            "\"Say \"\"Hi\"\"\""
        );
    }

    #[test]
    fn updates_are_typed_and_clear_explicitly() {
        let update = Update::new(
            2,
            3,
            Value::number(42.0).expect("finite number should construct"),
        );
        assert_eq!(update.row, 2);
        assert_eq!(update.column, 3);
        assert_eq!(Update::clear(2, 3).value, Value::Empty);
    }

    #[test]
    fn scalar_constructors_reject_non_finite_input() {
        for value in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            assert!(Value::number(value).is_err());
            assert!(Value::date(value).is_err());
            assert!(Value::duration(value).is_err());
            assert!(Value::date_from_unix_seconds(value).is_err());
        }
    }

    #[test]
    fn finite_scalar_round_trips_through_owned_conversions() {
        use std::mem::size_of;

        let scalar = FiniteF64::try_from(3.5).expect("finite scalar should construct");
        assert_eq!(scalar.get(), 3.5);
        assert_eq!(f64::from(scalar), 3.5);
        assert_eq!(size_of::<FiniteF64>(), size_of::<f64>());
    }
}
