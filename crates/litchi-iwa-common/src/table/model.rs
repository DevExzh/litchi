//! Shared sparse semantic table model.
//!
//! This module is format-independent: coordinates, values, names, headers,
//! and bounded views contain no native archive identifiers or producer state.

use super::cell::value::{FiniteF64, FormulaCachedValue, Value};
use std::borrow::Cow;
use std::fmt;

/// Compact grid coordinates used by the shared model API.
pub use super::coordinate::{AddressError, Area, At, Error as CoordinateError};

/// The declared addressable extent of a table.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Dimensions {
    rows: u32,
    columns: u32,
}

impl Dimensions {
    /// Creates a table extent without allocating.
    #[must_use]
    pub const fn new(rows: u32, columns: u32) -> Self {
        Self { rows, columns }
    }

    /// Converts platform-sized dimensions without truncation.
    ///
    /// # Errors
    ///
    /// Returns [`Error::CoordinateOverflow`] if either dimension does not fit
    /// in the compact representation.
    pub fn try_from_usize(rows: usize, columns: usize) -> Result<Self> {
        let rows_u32 = u32::try_from(rows).map_err(|_conversion| Error::CoordinateOverflow {
            row: rows,
            column: columns,
        })?;
        let columns_u32 =
            u32::try_from(columns).map_err(|_conversion| Error::CoordinateOverflow {
                row: rows,
                column: columns,
            })?;
        Ok(Self::new(rows_u32, columns_u32))
    }

    /// Returns the declared row count.
    #[must_use]
    pub const fn rows(self) -> u32 {
        self.rows
    }

    /// Returns the declared column count.
    #[must_use]
    pub const fn columns(self) -> u32 {
        self.columns
    }

    /// Checks a zero-based row against the declared extent.
    ///
    /// This axis-specific check is useful to archive adapters while they are
    /// walking sparse rows: it does not require a valid column to be present
    /// (which matters for a zero-column table), and it returns the same typed
    /// coordinate error used by the rest of the semantic table API.
    ///
    /// # Errors
    ///
    /// Returns [`Error::CoordinateOverflow`] when `row` does not fit the
    /// compact coordinate representation or [`Error::OutOfBounds`] when the
    /// row lies outside this table's declared extent.
    pub fn check_row(self, row: usize) -> Result<()> {
        let position = At::try_from_usize(row, 0)?;
        if position.row >= self.rows {
            return Err(Error::OutOfBounds {
                position,
                dimensions: self,
            });
        }
        Ok(())
    }

    /// Checks a zero-based column against the declared extent.
    ///
    /// # Errors
    ///
    /// Returns [`Error::CoordinateOverflow`] when `column` does not fit the
    /// compact coordinate representation or [`Error::OutOfBounds`] when the
    /// column lies outside this table's declared extent.
    pub fn check_column(self, column: usize) -> Result<()> {
        let position = At::try_from_usize(0, column)?;
        if position.column >= self.columns {
            return Err(Error::OutOfBounds {
                position,
                dimensions: self,
            });
        }
        Ok(())
    }

    /// Returns the dense area when it fits in `usize`.
    #[must_use]
    pub const fn area(self) -> Option<usize> {
        (self.rows as usize).checked_mul(self.columns as usize)
    }

    /// Creates a checked zero-based, half-open rectangular range.
    ///
    /// # Errors
    ///
    /// Returns an error when the range is inverted or extends beyond this
    /// table's declared extent.
    pub fn range(self, start: At, end: At) -> Result<Area> {
        let range = Area::new(start, end)?;
        if end.row > self.rows || end.column > self.columns {
            return Err(Error::OutOfBounds {
                position: end,
                dimensions: self,
            });
        }
        Ok(range)
    }

    /// Parses and validates a human-readable A1 range against this extent.
    ///
    /// A single A1 cell selects one cell; a range such as `B2:D4` is
    /// interpreted as an inclusive A1 rectangle and returned as a half-open
    /// semantic range.
    ///
    /// # Errors
    ///
    /// Returns a typed address error for malformed syntax or
    /// [`Error::OutOfBounds`] when the parsed range exceeds this extent.
    pub fn range_a1(self, address: &str) -> Result<Area> {
        let range = Area::from_a1(address)?;
        if range.end.row > self.rows || range.end.column > self.columns {
            return Err(Error::OutOfBounds {
                position: range.end,
                dimensions: self,
            });
        }
        Ok(range)
    }

    fn contains(self, position: At) -> bool {
        position.row < self.rows && position.column < self.columns
    }
}

/// A saved formula result. A failed calculation can have an error marker
/// without a message. Absence of this enum means no result was stored.
#[derive(Debug, Clone, PartialEq)]
pub enum FormulaResult {
    /// A stored scalar, including an empty string.
    Value(FormulaCachedValue),
    /// An error with an optional message from the formula-error table.
    // A boxed slice leaves room for the tag without enlarging each cell.
    Error(Option<Box<str>>),
}

/// One materialized sparse cell.
#[derive(Debug, Clone, PartialEq)]
pub struct Cell {
    position: At,
    value: Value,
    formula_result: Option<FormulaResult>,
}

/// An unquoted cell display, borrowing any stored text.
///
/// Dates use calendar components and durations use hours, minutes and
/// seconds. This projection does not recalculate formulas or apply styles.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum CellText<'a> {
    /// Literal text, including Boolean spellings and the empty string.
    Text(&'a str),
    /// Numeric scalar.
    Number(FiniteF64),
    /// An Apple reference date, stored in seconds since 2001-01-01.
    Date(FiniteF64),
    /// Elapsed seconds, independent of any time zone.
    Duration(FiniteF64),
    /// Error message, displayed with an error prefix.
    Error(&'a str),
}

impl fmt::Display for CellText<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Text(text) => formatter.write_str(text),
            Self::Number(value) => write!(formatter, "{}", value.get()),
            Self::Date(value) => {
                let seconds = value.get();
                let nanos = (seconds.fract() * 1e9).round() as i64;
                match calendar_date(seconds as i64, nanos) {
                    Some(date) => write!(formatter, "{date}"),
                    None => write!(formatter, "{seconds}s"),
                }
            },
            Self::Duration(value) => write_duration(formatter, value.get()),
            Self::Error(message) => write!(formatter, "ERROR: {message}"),
        }
    }
}

// Keep the subsecond part separate until after adding the Apple epoch.
// A complete Gregorian cycle lets extended years use the same civil math.
struct CalendarDate {
    year: i32,
    dt: jiff::civil::DateTime,
}

fn calendar_date(seconds: i64, nanos: i64) -> Option<CalendarDate> {
    use super::cell::value::APPLE_EPOCH_UNIX_OFFSET_SECONDS;
    const CYCLE: i64 = 146097 * 86400;
    let whole = seconds.checked_add(APPLE_EPOCH_UNIX_OFFSET_SECONDS as i64)?;
    let whole = whole.checked_add(nanos / 1_000_000_000)?;
    let nanos = nanos % 1_000_000_000;
    let cycles = i32::try_from(whole.div_euclid(CYCLE)).ok()?;
    let stamp = jiff::Timestamp::new(whole.rem_euclid(CYCLE), nanos.try_into().ok()?).ok()?;
    let dt = jiff::tz::Offset::UTC.to_datetime(stamp);
    let year = cycles.checked_mul(400)?.checked_add(dt.year().into())?;
    (-262143..=262142)
        .contains(&year)
        .then_some(CalendarDate { year, dt })
}

impl fmt::Display for CalendarDate {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let dt = self.dt;
        if (0..=9999).contains(&self.year) {
            write!(f, "{:04}", self.year)?;
        } else {
            write!(f, "{:+05}", self.year)?;
        }
        write!(f, "-{:02}-{:02}", dt.month(), dt.day())?;
        if dt.time() != jiff::civil::Time::MIN {
            let ns = dt.subsec_nanosecond();
            let precision = if ns == 0 {
                0
            } else if ns % 1000000 == 0 {
                3
            } else if ns % 1000 == 0 {
                6
            } else {
                9
            };
            write!(f, " {:.*}", precision, dt.time())?;
        }
        Ok(())
    }
}

fn write_duration(out: &mut fmt::Formatter<'_>, seconds: f64) -> fmt::Result {
    let Ok(elapsed) = std::time::Duration::try_from_secs_f64(seconds.abs()) else {
        return write!(out, "{seconds}s");
    };
    if seconds.is_sign_negative() && !elapsed.is_zero() {
        out.write_str("-")?;
    }
    let whole = elapsed.as_secs();
    if whole >= 3600 {
        write!(out, "{}h ", whole / 3600)?;
    }
    if whole >= 60 {
        write!(out, "{}m ", whole / 60 % 60)?;
    }
    let nanos = (whole % 60) * 1_000_000_000 + u64::from(elapsed.subsec_nanos());
    write!(out, "{}s", nanos as f64 / 1e9)
}

impl Value {
    /// Unquoted display of a standalone value. A formula value contains
    /// just the expression. Use [`Cell::display_text`] for a stored result.
    #[must_use]
    pub fn display_text(&self) -> CellText<'_> {
        match self {
            Self::Empty => CellText::Text(""),
            Self::Text(text) | Self::Formula(text) => CellText::Text(text),
            Self::Number(value) => CellText::Number(*value),
            Self::Date(value) => CellText::Date(*value),
            Self::Duration(value) => CellText::Duration(*value),
            Self::Boolean(value) => CellText::Text(if *value { "true" } else { "false" }),
            Self::Error(message) => CellText::Error(message),
        }
    }
}

impl Cell {
    /// Creates a cell record.
    #[must_use]
    pub const fn new(position: At, value: Value) -> Self {
        Self {
            position,
            value,
            formula_result: None,
        }
    }

    /// Creates a formula cell with its typed display cache.
    #[must_use]
    pub const fn with_formula_cache(position: At, value: Value, cache: FormulaCachedValue) -> Self {
        Self::with_formula_result(position, value, FormulaResult::Value(cache))
    }

    /// Creates a formula cell with its saved scalar or calculation error.
    #[must_use]
    pub const fn with_formula_result(position: At, value: Value, result: FormulaResult) -> Self {
        Self {
            position,
            value,
            formula_result: Some(result),
        }
    }

    /// Returns the cell coordinate.
    #[must_use]
    pub const fn position(&self) -> At {
        self.position
    }

    /// Borrows the cell value.
    #[must_use]
    pub const fn value(&self) -> &Value {
        &self.value
    }

    /// Borrow the saved scalar or error marker, including the distinction
    /// between a missing message and an empty message.
    #[must_use]
    pub const fn formula_result(&self) -> Option<&FormulaResult> {
        self.formula_result.as_ref()
    }

    /// Borrows the scalar stored beside a formula. For a saved calculation
    /// error use [`Self::formula_error`].
    #[must_use]
    pub const fn formula_cache(&self) -> Option<&FormulaCachedValue> {
        match &self.formula_result {
            Some(FormulaResult::Value(value)) => Some(value),
            Some(FormulaResult::Error(_)) | None => None,
        }
    }

    /// Describes a failed calculation. When the file stores just the error
    /// marker, identify the failing expression without guessing an error code.
    #[must_use]
    pub fn formula_error(&self) -> Option<&str> {
        match (&self.formula_result, &self.value) {
            (Some(FormulaResult::Error(message)), Value::Formula(expression)) => Some(
                message
                    .as_deref()
                    .filter(|s| !s.is_empty())
                    .unwrap_or(expression),
            ),
            _ => None,
        }
    }

    /// Readable text for export. Uses a stored result when available, otherwise
    /// the formula itself. Dates are ISO dates or UTC timestamps and durations
    /// use elapsed hours, minutes and seconds. No formula is evaluated.
    #[must_use]
    pub fn display_text(&self) -> Cow<'_, str> {
        if let Some(error) = self.formula_error() {
            return Cow::Owned(CellText::Error(error).to_string());
        }
        if let Value::Formula(_) = self.value
            && let Some(cache) = self.formula_cache()
        {
            return match cache {
                FormulaCachedValue::Text(s) => Cow::Borrowed(s),
                FormulaCachedValue::Number(n) => Cow::Owned(n.get().to_string()),
                FormulaCachedValue::Boolean(b) => Cow::Borrowed(if *b { "TRUE" } else { "FALSE" }),
                FormulaCachedValue::Date(d) => Cow::Owned(date_text(d.get())),
                FormulaCachedValue::Duration(d) => Cow::Owned(duration_text(d.get())),
            };
        }
        match &self.value {
            Value::Empty => Cow::Borrowed(""),
            Value::Text(s) | Value::Formula(s) => Cow::Borrowed(s),
            Value::Boolean(b) => Cow::Borrowed(if *b { "TRUE" } else { "FALSE" }),
            Value::Date(d) => Cow::Owned(date_text(d.get())),
            Value::Duration(d) => Cow::Owned(duration_text(d.get())),
            value => Cow::Owned(value.as_text()),
        }
    }

    /// Return the unquoted display text for this cell. A formula uses its
    /// saved result, including an empty string, or its expression if absent.
    #[must_use]
    pub fn display_value(&self) -> CellText<'_> {
        if !matches!(self.value, Value::Formula(_)) {
            return self.value.display_text();
        }
        match self.formula_cache() {
            None => self
                .formula_error()
                .map_or_else(|| self.value.display_text(), CellText::Error),
            Some(FormulaCachedValue::Text(text)) => CellText::Text(text),
            Some(FormulaCachedValue::Number(value)) => CellText::Number(*value),
            Some(FormulaCachedValue::Date(value)) => CellText::Date(*value),
            Some(FormulaCachedValue::Duration(value)) => CellText::Duration(*value),
            Some(FormulaCachedValue::Boolean(value)) => {
                CellText::Text(if *value { "true" } else { "false" })
            },
        }
    }

    /// Returns the owned value.
    #[must_use]
    pub fn into_value(self) -> Value {
        self.value
    }
}

fn date_text(seconds: f64) -> String {
    let millis = (seconds * 1000.0).round() as i64;
    calendar_date(millis / 1000, millis % 1000 * 1000000)
        .map_or_else(|| seconds.to_string(), |date| date.to_string())
}

fn duration_text(seconds: f64) -> String {
    let negative = seconds < 0.0;
    let millis = (seconds.abs() * 1000.0).round();
    if millis >= u64::MAX as f64 {
        return format!("{seconds}s");
    }
    let millis = millis as u64;
    let hours = millis / 3_600_000;
    let minutes = millis / 60_000 % 60;
    let seconds = millis % 60_000;
    let mut parts = Vec::with_capacity(3);
    if hours != 0 {
        parts.push(format!("{hours}h"));
    }
    if minutes != 0 {
        parts.push(format!("{minutes}m"));
    }
    if seconds != 0 || parts.is_empty() {
        parts.push(format!("{}s", seconds as f64 / 1000.0));
    }
    let mut text = parts.join(" ");
    if negative && millis > 0 {
        text.insert(0, '-');
    }
    text
}

/// The result of looking up a coordinate without conflating missing and
/// explicitly stored empty cells.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum View<'a> {
    /// No semantic cell is stored at this coordinate.
    Missing,
    /// A semantic cell is stored, including [`Value::Empty`].
    Stored(&'a Value),
    /// The coordinate is covered by a format-owned merged region.
    ///
    /// Merge coverage is supplied by a concrete format sidecar; the leaf
    /// model never materializes follower cells.
    Covered,
}

/// Errors returned by checked sparse table operations.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum Error {
    /// An A1 selector is malformed.
    InvalidAddress {
        /// Syntax or domain failure.
        kind: AddressError,
        /// Byte offset at which parsing stopped.
        index: usize,
    },
    /// A coordinate is outside the table's declared extent.
    OutOfBounds {
        /// Requested coordinate.
        position: At,
        /// Declared table extent.
        dimensions: Dimensions,
    },
    /// A range has descending bounds.
    InvalidRange {
        /// Inclusive range start.
        start: At,
        /// Exclusive range end.
        end: At,
    },
    /// A coordinate or dimension cannot fit in the compact representation.
    CoordinateOverflow {
        /// Row coordinate or dimension.
        row: usize,
        /// Column coordinate or dimension.
        column: usize,
    },
    /// A dense view exceeds its caller-supplied materialization budget.
    BudgetExceeded {
        /// Requested cell count.
        requested: usize,
        /// Maximum permitted cell count.
        maximum: usize,
    },
    /// A builder received two cells at the same coordinate.
    DuplicatePosition {
        /// Repeated coordinate.
        position: At,
    },
    /// A sheet received two tables with the same semantic name.
    DuplicateTableName {
        /// Repeated table name.
        name: String,
    },
    /// A vector reservation failed before mutation.
    Allocation {
        /// Collection being reserved.
        resource: &'static str,
        /// Requested additional elements.
        amount: usize,
    },
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidAddress { kind, index } => {
                write!(formatter, "invalid A1 address at byte {index}: {kind}")
            },
            Self::OutOfBounds {
                position,
                dimensions,
            } => write!(
                formatter,
                "table coordinate ({}, {}) is outside {}x{}",
                position.row, position.column, dimensions.rows, dimensions.columns
            ),
            Self::InvalidRange { start, end } => write!(
                formatter,
                "table range ({}, {})..({}, {}) is inverted",
                start.row, start.column, end.row, end.column
            ),
            Self::CoordinateOverflow { row, column } => {
                write!(
                    formatter,
                    "table coordinate ({row}, {column}) overflows u32"
                )
            },
            Self::BudgetExceeded { requested, maximum } => write!(
                formatter,
                "dense table view requests {requested} cells, budget is {maximum}"
            ),
            Self::DuplicatePosition { position } => write!(
                formatter,
                "table contains duplicate coordinate ({}, {})",
                position.row, position.column
            ),
            Self::DuplicateTableName { name } => {
                write!(formatter, "sheet contains duplicate table name {name:?}")
            },
            Self::Allocation { resource, amount } => {
                write!(
                    formatter,
                    "table allocation failed for {resource}: {amount}"
                )
            },
        }
    }
}

impl From<CoordinateError> for Error {
    fn from(error: CoordinateError) -> Self {
        match error {
            CoordinateError::InvalidRange { start, end } => Self::InvalidRange { start, end },
            CoordinateError::CoordinateOverflow { row, column } => {
                Self::CoordinateOverflow { row, column }
            },
            CoordinateError::InvalidAddress { kind, index } => Self::InvalidAddress { kind, index },
        }
    }
}

impl std::error::Error for Error {}

/// Result type for checked table operations.
pub type Result<T> = std::result::Result<T, Error>;

/// An insertion failure that returns the rejected owned value to its caller.
#[derive(Debug, PartialEq)]
pub struct InsertError<T> {
    error: Error,
    value: T,
}

/// Result type for ownership-preserving insertion operations.
pub type InsertResult<T, V> = std::result::Result<T, InsertError<V>>;

impl<T> InsertError<T> {
    /// Creates an insertion error while retaining the rejected value.
    ///
    /// Concrete format adapters use this constructor when they add a
    /// collection-level validation step around the shared builder.
    #[must_use]
    pub fn new(error: Error, value: T) -> Self {
        Self { error, value }
    }

    /// Borrows the insertion error.
    #[must_use]
    pub const fn error(&self) -> &Error {
        &self.error
    }

    /// Returns the error and rejected value.
    #[must_use]
    pub fn into_parts(self) -> (Error, T) {
        (self.error, self.value)
    }
}

/// A caller-supplied limit for dense table materialization.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct GridBudget {
    max_cells: usize,
}

impl GridBudget {
    /// Creates a dense-view budget in cells.
    #[must_use]
    pub const fn new(max_cells: usize) -> Self {
        Self { max_cells }
    }

    /// Returns the maximum permitted cell count.
    #[must_use]
    pub const fn max_cells(self) -> usize {
        self.max_cells
    }
}

/// A checked dense view over a bounded range.
#[derive(Debug, Clone, Copy)]
pub struct Grid<'a> {
    table: &'a Table,
    range: Area,
}

impl<'a> Grid<'a> {
    /// Returns the view's bounded range.
    #[must_use]
    pub const fn range(self) -> Area {
        self.range
    }

    /// Looks up one coordinate inside this view.
    #[must_use]
    pub fn view(self, position: At) -> Option<View<'a>> {
        self.range
            .contains(position)
            .then(|| self.table.view(position))
    }

    /// Iterates row-major over every cell slot in the bounded range.
    #[must_use]
    pub fn iter(self) -> GridIter<'a> {
        GridIter {
            table: self.table,
            range: self.range,
            next: (!self.range.is_empty()).then_some(self.range.start),
        }
    }
}

/// Row-major iterator over a checked dense view.
#[derive(Debug, Clone)]
pub struct GridIter<'a> {
    table: &'a Table,
    range: Area,
    next: Option<At>,
}

impl<'a> Iterator for GridIter<'a> {
    type Item = View<'a>;

    fn next(&mut self) -> Option<Self::Item> {
        let position = self.next?;
        let column = position.column + 1;
        if column < self.range.end.column {
            self.next = Some(At::new(position.row, column));
        } else {
            let row = position.row + 1;
            self.next = (row < self.range.end.row).then_some(At::new(row, self.range.start.column));
        }
        Some(self.table.view(position))
    }
}

/// An immutable, sparse semantic table.
#[derive(Debug, Clone, PartialEq)]
pub struct Table {
    name: Box<str>,
    dimensions: Dimensions,
    cells: Box<[Cell]>,
    column_headers: Box<[String]>,
    row_headers: Box<[String]>,
}

impl Table {
    /// Creates an empty immutable table with a declared extent.
    #[must_use]
    pub fn new(name: impl Into<String>, dimensions: Dimensions) -> Self {
        Self {
            name: name.into().into_boxed_str(),
            dimensions,
            cells: Box::new([]),
            column_headers: Box::new([]),
            row_headers: Box::new([]),
        }
    }

    /// Creates a mutable builder for a table.
    #[must_use]
    pub fn builder(name: impl Into<String>, dimensions: Dimensions) -> Builder {
        Builder::new(name, dimensions)
    }

    /// Borrows the table name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Returns the declared extent.
    #[must_use]
    pub const fn dimensions(&self) -> Dimensions {
        self.dimensions
    }

    /// Returns the declared row count.
    #[must_use]
    pub const fn row_count(&self) -> u32 {
        self.dimensions.rows
    }

    /// Returns the declared column count.
    #[must_use]
    pub const fn column_count(&self) -> u32 {
        self.dimensions.columns
    }

    /// Borrow the stored record, including any saved formula result.
    #[must_use]
    pub fn stored_cell(&self, position: At) -> Option<&Cell> {
        self.cells
            .binary_search_by_key(&position, Cell::position)
            .ok()
            .map(|index| &self.cells[index])
    }

    /// Borrows a materialized value at a coordinate.
    #[must_use]
    pub fn get(&self, position: At) -> Option<&Value> {
        self.stored_cell(position).map(Cell::value)
    }

    /// Borrows the typed display cache stored beside a formula, when present.
    #[must_use]
    pub fn formula_cache(&self, position: At) -> Option<&FormulaCachedValue> {
        self.stored_cell(position).and_then(Cell::formula_cache)
    }

    /// Looks up a materialized value by a checked A1 selector.
    ///
    /// A syntactically valid but out-of-grid selector is an error; an
    /// in-grid coordinate with no stored value returns `Ok(None)`.
    ///
    /// # Errors
    ///
    /// Returns a typed address error or [`Error::OutOfBounds`].
    pub fn get_a1(&self, address: &str) -> Result<Option<&Value>> {
        let position = At::from_a1(address)?;
        if !self.dimensions.contains(position) {
            return Err(Error::OutOfBounds {
                position,
                dimensions: self.dimensions,
            });
        }
        Ok(self.get(position))
    }

    /// Looks up the presence-preserving view for a checked A1 selector.
    ///
    /// Unlike [`Self::get_a1`], this method distinguishes a missing cell from
    /// a materialized [`Value::Empty`] cell. A syntactically valid but
    /// out-of-grid selector is an error.
    ///
    /// # Errors
    ///
    /// Returns a typed address error or [`Error::OutOfBounds`].
    pub fn view_a1(&self, address: &str) -> Result<View<'_>> {
        let position = At::from_a1(address)?;
        if !self.dimensions.contains(position) {
            return Err(Error::OutOfBounds {
                position,
                dimensions: self.dimensions,
            });
        }
        Ok(self.view(position))
    }

    /// Returns the compact stored/missing view for a coordinate.
    #[must_use]
    pub fn view(&self, position: At) -> View<'_> {
        self.get(position).map_or(View::Missing, View::Stored)
    }

    /// Iterates over sparse cells in row-major order within a range.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidRange`] or [`Error::OutOfBounds`] when the
    /// range is not contained by the table's declared extent.
    pub fn cells(&self, range: Area) -> Result<impl Iterator<Item = &Cell> + '_> {
        let checked_range = self.dimensions.range(range.start, range.end)?;
        let first = self
            .cells
            .partition_point(|cell| cell.position() < checked_range.start);
        let non_empty = !checked_range.is_empty();
        Ok(self.cells[first..]
            .iter()
            .take_while(move |cell| non_empty && cell.position().row() < checked_range.end().row())
            .filter(move |cell| checked_range.contains(cell.position())))
    }

    /// Iterates over sparse cells selected by a checked A1 range.
    ///
    /// # Errors
    ///
    /// Returns a typed address error or [`Error::OutOfBounds`].
    pub fn cells_a1(&self, address: &str) -> Result<impl Iterator<Item = &Cell> + '_> {
        let range = self.dimensions.range_a1(address)?;
        self.cells(range)
    }

    /// Iterates over all materialized sparse cells in row-major order.
    #[must_use]
    pub fn iter_cells(&self) -> impl ExactSizeIterator<Item = &Cell> + '_ {
        self.cells.iter()
    }

    /// Returns the number of materialized cells.
    #[must_use]
    pub fn cell_count(&self) -> usize {
        self.cells.len()
    }

    /// Returns the number of materialized non-empty values.
    #[must_use]
    pub fn non_empty_cell_count(&self) -> usize {
        self.cells
            .iter()
            .filter(|cell| !cell.value().is_empty())
            .count()
    }

    /// Join nonempty cell displays with tabs within rows and newlines
    /// between rows. Missing cells and rows do not expand sparse ranges.
    /// Returns `None` if the result cannot fit in `max_bytes`.
    #[must_use]
    pub fn display_text(&self, max_bytes: usize) -> Option<String> {
        let mut text = String::new();
        let mut previous = None;
        for cell in self.iter_cells() {
            let value = cell.display_text();
            if value.is_empty() {
                continue;
            }
            let more = value.len().checked_add(usize::from(previous.is_some()))?;
            if more > max_bytes - text.len() {
                return None;
            }
            text.try_reserve(more).ok()?;
            let row = cell.position().row();
            if let Some(last) = previous {
                text.push(if row == last { '\t' } else { '\n' });
            }
            text.push_str(&value);
            previous = Some(row);
        }
        Some(text)
    }

    /// Projects the sparse table to RFC 4180-compatible CSV text.
    ///
    /// The projection walks only the declared addressable extent and never
    /// materializes a dense intermediate grid. Values use their canonical
    /// semantic display representation, including CSV quoting where needed.
    #[must_use]
    pub fn to_csv(&self) -> String {
        let mut csv = String::new();
        if !self.column_headers.is_empty() {
            for (index, header) in self.column_headers.iter().enumerate() {
                if index > 0 {
                    csv.push(',');
                }
                write_csv_field(&mut csv, header);
            }
            csv.push('\n');
        }

        // Finished tables retain cells in row-major order. Advancing one
        // cursor through that sparse slice avoids a binary search for every
        // addressable cell while preserving the distinction between a
        // missing cell and an explicitly stored empty value.
        let mut next_cell = 0;
        for row in 0..self.row_count() {
            let row_index = row as usize;
            if let Some(header) = self.row_headers.get(row_index)
                && !header.is_empty()
            {
                write_csv_field(&mut csv, header);
                csv.push(',');
            }

            for column in 0..self.column_count() {
                if column > 0 {
                    csv.push(',');
                }
                let position = At::new(row, column);
                if let Some(cell) = self.cells.get(next_cell)
                    && cell.position() == position
                {
                    csv.push_str(&cell.value().to_string());
                    next_cell += 1;
                }
            }
            csv.push('\n');
        }
        csv
    }

    /// Iterates over column headers in native order.
    #[must_use]
    pub fn column_headers(&self) -> impl ExactSizeIterator<Item = &str> + '_ {
        self.column_headers.iter().map(String::as_str)
    }

    /// Iterates over row headers in native order.
    #[must_use]
    pub fn row_headers(&self) -> impl ExactSizeIterator<Item = &str> + '_ {
        self.row_headers.iter().map(String::as_str)
    }

    /// Creates a dense view only when it fits the caller's budget.
    ///
    /// # Errors
    ///
    /// Returns [`Error::BudgetExceeded`] when the range area is larger than
    /// the supplied budget.
    pub fn grid(&self, range: Area, budget: GridBudget) -> Result<Grid<'_>> {
        let checked_range = self.dimensions.range(range.start, range.end)?;
        let requested = checked_range.area().ok_or(Error::BudgetExceeded {
            requested: usize::MAX,
            maximum: budget.max_cells,
        })?;
        if requested > budget.max_cells {
            return Err(Error::BudgetExceeded {
                requested,
                maximum: budget.max_cells,
            });
        }
        Ok(Grid {
            table: self,
            range: checked_range,
        })
    }

    /// Consumes the table and returns its immutable sparse cells.
    #[must_use]
    pub fn into_cells(self) -> Box<[Cell]> {
        self.cells
    }
}

/// A fallible mutable builder for an immutable sparse table.
#[derive(Debug, Clone, PartialEq)]
pub struct Builder {
    name: String,
    dimensions: Dimensions,
    cells: Vec<Cell>,
    column_headers: Vec<String>,
    row_headers: Vec<String>,
    sorted: bool,
}

impl Builder {
    /// Creates an empty builder with a declared extent.
    #[must_use]
    pub fn new(name: impl Into<String>, dimensions: Dimensions) -> Self {
        Self {
            name: name.into(),
            dimensions,
            cells: Vec::new(),
            column_headers: Vec::new(),
            row_headers: Vec::new(),
            sorted: true,
        }
    }

    /// Borrows the table name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Returns the declared extent.
    #[must_use]
    pub const fn dimensions(&self) -> Dimensions {
        self.dimensions
    }

    /// Changes the declared extent without moving sparse cells.
    ///
    /// # Errors
    ///
    /// Returns [`Error::OutOfBounds`] if a materialized cell would fall
    /// outside the requested extent.
    pub fn resize(&mut self, dimensions: Dimensions) -> Result<()> {
        if let Some(cell) = self
            .cells
            .iter()
            .find(|cell| !dimensions.contains(cell.position()))
        {
            return Err(Error::OutOfBounds {
                position: cell.position(),
                dimensions,
            });
        }
        self.dimensions = dimensions;
        Ok(())
    }

    /// Borrows a materialized value at a coordinate.
    #[must_use]
    pub fn get(&self, position: At) -> Option<&Value> {
        if self.sorted {
            match self.cells.binary_search_by_key(&position, Cell::position) {
                Ok(index) => Some(self.cells[index].value()),
                Err(_) => None,
            }
        } else {
            self.cells
                .iter()
                .find(|cell| cell.position() == position)
                .map(Cell::value)
        }
    }

    /// Iterates over the builder's current sparse cells.
    #[must_use]
    pub fn cells(&self) -> impl ExactSizeIterator<Item = &Cell> + '_ {
        self.cells.iter()
    }

    /// Returns the number of materialized cells.
    #[must_use]
    pub fn cell_count(&self) -> usize {
        self.cells.len()
    }

    /// Returns the number of materialized non-empty values.
    #[must_use]
    pub fn non_empty_cell_count(&self) -> usize {
        self.cells
            .iter()
            .filter(|cell| !cell.value().is_empty())
            .count()
    }

    /// Replaces or inserts one checked sparse value.
    ///
    /// # Errors
    ///
    /// Returns the rejected value when the coordinate is out of bounds or a
    /// reservation fails.
    pub fn set(
        &mut self,
        position: At,
        value: Value,
    ) -> std::result::Result<(), InsertError<Value>> {
        if !self.dimensions.contains(position) {
            return Err(InsertError::new(
                Error::OutOfBounds {
                    position,
                    dimensions: self.dimensions,
                },
                value,
            ));
        }

        if !self.sorted {
            self.cells.sort_unstable_by_key(Cell::position);
            self.sorted = true;
        }

        match self.cells.last().map(Cell::position) {
            Some(last) if position > last => {
                if let Err(_allocation) = self.cells.try_reserve(1) {
                    return Err(InsertError::new(
                        Error::Allocation {
                            resource: "table cells",
                            amount: 1,
                        },
                        value,
                    ));
                }
                self.cells.push(Cell::new(position, value));
            },
            Some(last) if position == last => {
                if let Some(cell) = self.cells.last_mut() {
                    cell.value = value;
                    cell.formula_result = None;
                }
            },
            _ => match self.cells.binary_search_by_key(&position, Cell::position) {
                Ok(index) => {
                    self.cells[index].value = value;
                    self.cells[index].formula_result = None;
                },
                Err(index) => {
                    if let Err(_allocation) = self.cells.try_reserve(1) {
                        return Err(InsertError::new(
                            Error::Allocation {
                                resource: "table cells",
                                amount: 1,
                            },
                            value,
                        ));
                    }
                    self.cells.insert(index, Cell::new(position, value));
                },
            },
        }
        Ok(())
    }

    /// Sets a typed display cache on an existing formula cell.
    ///
    /// # Errors
    ///
    /// Returns [`Error::OutOfBounds`] when the coordinate is outside the
    /// table or [`Error::InvalidRange`] when no materialized cell exists.
    pub fn set_formula_cache(&mut self, position: At, cache: FormulaCachedValue) -> Result<()> {
        self.set_formula_result(position, FormulaResult::Value(cache))
    }

    /// Sets a scalar or error result on an existing formula cell.
    ///
    /// # Errors
    ///
    /// Returns [`Error::OutOfBounds`] outside the table or [`Error::InvalidRange`]
    /// when no materialized cell exists at the position.
    pub fn set_formula_result(&mut self, position: At, result: FormulaResult) -> Result<()> {
        if !self.dimensions.contains(position) {
            return Err(Error::OutOfBounds {
                position,
                dimensions: self.dimensions,
            });
        }
        if !self.sorted {
            self.cells.sort_unstable_by_key(Cell::position);
            self.sorted = true;
        }
        let index = self
            .cells
            .binary_search_by_key(&position, Cell::position)
            .map_err(|_| Error::InvalidRange {
                start: position,
                end: position,
            })?;
        self.cells[index].formula_result = Some(result);
        Ok(())
    }

    /// Replaces or inserts one value selected by a checked A1 address.
    ///
    /// The rejected value is returned for both parse and allocation failures,
    /// preserving transactional ownership at the semantic boundary.
    ///
    /// # Errors
    ///
    /// Returns the rejected value with a typed address, bounds, or allocation
    /// error.
    pub fn set_a1(
        &mut self,
        address: &str,
        value: Value,
    ) -> std::result::Result<(), InsertError<Value>> {
        let position = match At::from_a1(address) {
            Ok(position) => position,
            Err(error) => return Err(InsertError::new(error.into(), value)),
        };
        self.set(position, value)
    }

    /// Appends a cell for high-throughput archive ingestion.
    ///
    /// Appended cells are sorted once by [`Self::finish`]. Duplicate
    /// coordinates are rejected by the finish operation.
    ///
    /// # Errors
    ///
    /// Returns the rejected cell when its coordinate is outside the declared
    /// extent or a reservation fails.
    pub fn push(&mut self, cell: Cell) -> std::result::Result<(), InsertError<Cell>> {
        if !self.dimensions.contains(cell.position()) {
            return Err(InsertError::new(
                Error::OutOfBounds {
                    position: cell.position(),
                    dimensions: self.dimensions,
                },
                cell,
            ));
        }
        if let Some(last) = self.cells.last().map(Cell::position) {
            self.sorted &= cell.position() >= last;
        }
        if let Err(_allocation) = self.cells.try_reserve(1) {
            return Err(InsertError::new(
                Error::Allocation {
                    resource: "table cells",
                    amount: 1,
                },
                cell,
            ));
        }
        self.cells.push(cell);
        Ok(())
    }

    /// Replaces column headers.
    ///
    /// # Errors
    ///
    /// Returns an allocation error before replacing the current headers.
    pub fn set_column_headers<I, S>(&mut self, headers: I) -> Result<()>
    where
        I: IntoIterator<Item = S>,
        S: Into<String>,
    {
        let header_iter = headers.into_iter();
        let (lower_bound, _) = header_iter.size_hint();
        let mut values = Vec::new();
        values
            .try_reserve(lower_bound)
            .map_err(|_allocation| Error::Allocation {
                resource: "table column headers",
                amount: lower_bound,
            })?;
        for header in header_iter {
            // `size_hint` is only a lower bound. Reserve before every push so
            // an iterator that under-reports its length cannot send Vec's
            // infallible growth path into a panic after the initial reserve.
            values
                .try_reserve(1)
                .map_err(|_allocation| Error::Allocation {
                    resource: "table column headers",
                    amount: values.len().saturating_add(1),
                })?;
            values.push(header.into());
        }
        self.column_headers = values;
        Ok(())
    }

    /// Iterates over column headers in native order.
    #[must_use]
    pub fn column_headers(&self) -> impl ExactSizeIterator<Item = &str> + '_ {
        self.column_headers.iter().map(String::as_str)
    }

    /// Replaces row headers.
    ///
    /// # Errors
    ///
    /// Returns an allocation error before replacing the current headers.
    pub fn set_row_headers<I, S>(&mut self, headers: I) -> Result<()>
    where
        I: IntoIterator<Item = S>,
        S: Into<String>,
    {
        let header_iter = headers.into_iter();
        let (lower_bound, _) = header_iter.size_hint();
        let mut values = Vec::new();
        values
            .try_reserve(lower_bound)
            .map_err(|_allocation| Error::Allocation {
                resource: "table row headers",
                amount: lower_bound,
            })?;
        for header in header_iter {
            // See `set_column_headers`: an inaccurate iterator lower bound
            // must not expose an infallible Vec growth operation.
            values
                .try_reserve(1)
                .map_err(|_allocation| Error::Allocation {
                    resource: "table row headers",
                    amount: values.len().saturating_add(1),
                })?;
            values.push(header.into());
        }
        self.row_headers = values;
        Ok(())
    }

    /// Iterates over row headers in native order.
    #[must_use]
    pub fn row_headers(&self) -> impl ExactSizeIterator<Item = &str> + '_ {
        self.row_headers.iter().map(String::as_str)
    }

    /// Consumes the builder and returns its sorted sparse cells.
    #[must_use]
    pub fn into_cells(mut self) -> Box<[Cell]> {
        self.cells.sort_unstable_by_key(Cell::position);
        self.cells.into_boxed_slice()
    }

    /// Sorts and seals the builder into an immutable table.
    ///
    /// # Errors
    ///
    /// Returns [`Error::DuplicatePosition`] if cells appended through
    /// [`Self::push`] contain the same coordinate more than once.
    pub fn finish(mut self) -> Result<Table> {
        self.cells.sort_unstable_by_key(Cell::position);
        for pair in self.cells.windows(2) {
            if pair[0].position() == pair[1].position() {
                return Err(Error::DuplicatePosition {
                    position: pair[0].position(),
                });
            }
        }
        Ok(Table {
            name: self.name.into_boxed_str(),
            dimensions: self.dimensions,
            cells: self.cells.into_boxed_slice(),
            column_headers: self.column_headers.into_boxed_slice(),
            row_headers: self.row_headers.into_boxed_slice(),
        })
    }
}

fn write_csv_field(output: &mut String, value: &str) {
    if value
        .bytes()
        .any(|byte| matches!(byte, b',' | b'"' | b'\n' | b'\r'))
    {
        output.push('"');
        for character in value.chars() {
            if character == '"' {
                output.push('"');
            }
            output.push(character);
        }
        output.push('"');
    } else {
        output.push_str(value);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn number(value: f64) -> Value {
        Value::number(value).expect("finite test number")
    }

    #[test]
    fn export_text_formats_apple_seconds_and_keeps_uncached_formulas() {
        let at = At::new(0, 0);
        for (seconds, expected) in [
            (0.0, "2001-01-01"),
            (-0.5, "2000-12-31 23:59:59.500"),
            (725_900_645.0, "2024-01-02 15:04:05"),
        ] {
            assert_eq!(
                Cell::new(at, Value::date(seconds).unwrap()).display_text(),
                expected
            );
        }
        for (seconds, expected) in [
            (5025.0, "1h 23m 45s"),
            (-90_000.125, "-25h 0.125s"),
            (0.0, "0s"),
        ] {
            let cell = Cell::with_formula_cache(
                at,
                Value::Formula("=A2".into()),
                FormulaCachedValue::duration(seconds).unwrap(),
            );
            assert_eq!(cell.display_text(), expected);
        }
        assert_eq!(
            Cell::new(at, Value::Formula("=A2".into())).display_text(),
            "=A2"
        );
        assert_eq!(date_text(f64::MAX), f64::MAX.to_string());
    }

    #[test]
    fn a_saved_error_is_distinct_from_an_absent_or_empty_result() {
        let at = At::new(0, 0);
        let formula = || Value::Formula("=A2".into());
        let mut table = Table::builder("Data", Dimensions::new(2, 1));
        table.set(at, formula()).unwrap();
        table
            .set_formula_result(at, FormulaResult::Error(Some("Invalid reference".into())))
            .unwrap();
        let cell = table.finish().unwrap();
        let cell = cell.stored_cell(at).unwrap();
        assert_eq!(cell.formula_error(), Some("Invalid reference"));
        assert_eq!(cell.display_text().to_string(), "ERROR: Invalid reference");
        assert_eq!(cell.formula_cache(), None);

        let mut table = Table::builder("Data", Dimensions::new(2, 1));
        table.set(at, formula()).unwrap();
        table
            .set_formula_result(at, FormulaResult::Error(None))
            .unwrap();
        table.set(at, formula()).unwrap();
        let cleared = table.finish().unwrap();
        let cell = cleared.stored_cell(at).unwrap();
        assert_eq!(cell.formula_error(), None);
        assert_eq!(cell.display_text().to_string(), "=A2");

        let empty =
            Cell::with_formula_cache(at, formula(), FormulaCachedValue::Text(String::new()));
        assert_eq!(empty.formula_error(), None);
        assert_eq!(empty.display_text().to_string(), "");
    }

    #[test]
    fn date_and_duration_text_preserve_signs_and_subseconds() {
        for (seconds, expected) in [
            (0.0, "2001-01-01"),
            (-86_400.0, "2000-12-31"),
            (-0.25, "2000-12-31 23:59:59.750"),
            (0.000_000_001, "2001-01-01 00:00:00.000000001"),
        ] {
            let cell = Cell::new(At::new(0, 0), Value::date(seconds).unwrap());
            assert_eq!(cell.display_value().to_string(), expected);
        }
        for (seconds, expected) in [
            (0.0, "0s"),
            (-62.5, "-1m 2.5s"),
            (3_661.1, "1h 1m 1.1s"),
            (90_000.0, "25h 0m 0s"),
        ] {
            let cell = Cell::new(At::new(0, 0), Value::duration(seconds).unwrap());
            assert_eq!(cell.display_value().to_string(), expected);
        }
        for value in [Value::date(f64::MAX), Value::duration(f64::MAX)] {
            let cell = Cell::new(At::new(0, 0), value.unwrap());
            assert_eq!(cell.display_value().to_string(), format!("{}s", f64::MAX));
        }
    }

    #[test]
    fn dimensions_check_each_axis_without_requiring_the_other_axis() {
        let dimensions = Dimensions::new(3, 0);
        assert!(dimensions.check_row(2).is_ok());
        assert!(matches!(
            dimensions.check_row(3),
            Err(Error::OutOfBounds { position, .. }) if position == At::new(3, 0)
        ));

        let dimensions = Dimensions::new(0, 3);
        assert!(dimensions.check_column(2).is_ok());
        assert!(matches!(
            dimensions.check_column(3),
            Err(Error::OutOfBounds { position, .. }) if position == At::new(0, 3)
        ));
    }

    #[test]
    fn compact_sparse_cells_are_sorted_and_replaced_without_duplicates() {
        let mut table = Builder::new("Test", Dimensions::new(4, 4));
        assert!(table.set(At::new(2, 1), number(2.0)).is_ok());
        assert!(table.set(At::new(0, 3), number(1.0)).is_ok());
        assert!(table.set(At::new(2, 1), number(3.0)).is_ok());

        let table = table.finish();
        assert!(table.is_ok());
        let table = table.unwrap_or_else(|error| panic!("unexpected table error: {error}"));
        let range = Area::new(At::new(0, 0), At::new(4, 4))
            .unwrap_or_else(|error| panic!("unexpected range error: {error}"));
        let positions: Vec<_> = table
            .cells(range)
            .unwrap_or_else(|error| panic!("unexpected cells error: {error}"))
            .map(Cell::position)
            .collect();
        assert_eq!(positions, [At::new(0, 3), At::new(2, 1)]);
        assert_eq!(table.get(At::new(2, 1)), Some(&number(3.0)));
        assert_eq!(table.cell_count(), 2);
        assert_eq!(
            table.iter_cells().map(Cell::position).collect::<Vec<_>>(),
            positions
        );
    }

    #[test]
    fn rectangular_sparse_cells_skip_off_column_values_without_stopping() {
        let mut builder = Builder::new("Test", Dimensions::new(4, 5));
        assert!(builder.set(At::new(0, 1), number(1.0)).is_ok());
        assert!(builder.set(At::new(0, 4), number(2.0)).is_ok());
        assert!(builder.set(At::new(1, 1), number(3.0)).is_ok());
        assert!(builder.set(At::new(2, 2), number(4.0)).is_ok());
        let table = builder
            .finish()
            .unwrap_or_else(|error| panic!("unexpected table error: {error}"));
        let range = Area::new(At::new(0, 1), At::new(3, 3))
            .unwrap_or_else(|error| panic!("unexpected range error: {error}"));

        let positions = table
            .cells(range)
            .unwrap_or_else(|error| panic!("unexpected cells error: {error}"))
            .map(Cell::position)
            .collect::<Vec<_>>();

        assert_eq!(positions, [At::new(0, 1), At::new(1, 1), At::new(2, 2)]);

        let empty = Area::new(At::new(0, 2), At::new(3, 2))
            .unwrap_or_else(|error| panic!("unexpected empty range error: {error}"));
        assert_eq!(
            table
                .cells(empty)
                .unwrap_or_else(|error| panic!("unexpected empty cells error: {error}"))
                .count(),
            0
        );
    }

    #[test]
    fn push_sorts_once_and_rejects_duplicate_coordinates() {
        let mut builder = Builder::new("Test", Dimensions::new(2, 2));
        assert!(builder.push(Cell::new(At::new(1, 1), number(2.0))).is_ok());
        assert!(builder.push(Cell::new(At::new(0, 0), number(1.0))).is_ok());
        let table = builder.finish();
        assert!(table.is_ok());

        let mut duplicate = Builder::new("Test", Dimensions::new(2, 2));
        assert!(
            duplicate
                .push(Cell::new(At::new(0, 0), Value::Empty))
                .is_ok()
        );
        assert!(
            duplicate
                .push(Cell::new(At::new(0, 0), number(1.0)))
                .is_ok()
        );
        assert!(matches!(
            duplicate.finish(),
            Err(Error::DuplicatePosition { .. })
        ));
    }

    #[test]
    fn views_distinguish_missing_and_explicit_empty() {
        let mut builder = Builder::new("Test", Dimensions::new(1, 2));
        assert!(builder.set(At::new(0, 0), Value::Empty).is_ok());
        let table = builder
            .finish()
            .unwrap_or_else(|error| panic!("unexpected table error: {error}"));
        assert!(matches!(
            table.view(At::new(0, 0)),
            View::Stored(&Value::Empty)
        ));
        assert!(matches!(table.view(At::new(0, 1)), View::Missing));
    }

    #[test]
    fn bounded_grid_is_lazy_and_budgeted() {
        let table = Table::new("Test", Dimensions::new(2, 3));
        let range = Area::new(At::new(0, 0), At::new(2, 2))
            .unwrap_or_else(|error| panic!("unexpected range error: {error}"));
        assert!(table.grid(range, GridBudget::new(3)).is_err());
        let grid = table
            .grid(range, GridBudget::new(4))
            .unwrap_or_else(|error| panic!("unexpected grid error: {error}"));
        assert_eq!(grid.iter().count(), 4);
    }

    #[test]
    fn bounded_grid_rejects_ranges_outside_the_declared_extent() {
        let table = Table::new("Test", Dimensions::new(2, 3));
        let range = Area::new(At::new(0, 0), At::new(3, 3))
            .unwrap_or_else(|error| panic!("unexpected range error: {error}"));
        assert!(matches!(
            table.grid(range, GridBudget::new(usize::MAX)),
            Err(Error::OutOfBounds { .. })
        ));
    }

    #[test]
    fn csv_projection_quotes_embedded_carriage_returns() {
        let mut builder = Builder::new("Breaks", Dimensions::new(1, 2));
        assert!(
            builder
                .set(At::new(0, 0), Value::Text("A\rB".to_owned()))
                .is_ok()
        );
        assert!(
            builder
                .set(At::new(0, 1), Value::Text("A\r\nB".to_owned()))
                .is_ok()
        );
        let table = builder
            .finish()
            .unwrap_or_else(|error| panic!("unexpected table error: {error}"));
        assert_eq!(table.to_csv(), "\"A\rB\",\"A\r\nB\"\n");
    }

    #[test]
    fn csv_projection_preserves_sparse_values_and_headers() {
        let mut builder = Builder::new("Test", Dimensions::new(2, 2));
        assert!(
            builder
                .set_column_headers(["Name, value", "Value\" "])
                .is_ok()
        );
        assert!(builder.set_row_headers(["first\nrow"]).is_ok());
        assert!(
            builder
                .set(At::new(0, 0), Value::Text("A, B".to_owned()))
                .is_ok()
        );
        assert!(builder.set(At::new(1, 1), number(2.0)).is_ok());
        let table = builder
            .finish()
            .unwrap_or_else(|error| panic!("unexpected table error: {error}"));

        assert_eq!(
            table.to_csv(),
            "\"Name, value\",\"Value\"\" \"\n\"first\nrow\",\"A, B\",\n,2\n"
        );
    }

    #[test]
    fn headers_use_fallible_growth_for_underreported_iterators() {
        let mut builder = Builder::new("Test", Dimensions::new(1, 1));
        let column_headers =
            std::iter::successors(Some(0usize), |index| (*index < 128).then_some(index + 1))
                .map(|index| format!("column-{index}"));
        let row_headers =
            std::iter::successors(Some(0usize), |index| (*index < 128).then_some(index + 1))
                .map(|index| format!("row-{index}"));

        assert!(builder.set_column_headers(column_headers).is_ok());
        assert!(builder.set_row_headers(row_headers).is_ok());
        assert_eq!(builder.column_headers().count(), 129);
        assert_eq!(builder.row_headers().count(), 129);
    }

    fn csv_projection_via_lookup(table: &Table) -> String {
        let mut csv = String::new();
        if !table.column_headers.is_empty() {
            for (index, header) in table.column_headers.iter().enumerate() {
                if index > 0 {
                    csv.push(',');
                }
                write_csv_field(&mut csv, header);
            }
            csv.push('\n');
        }

        for row in 0..table.row_count() {
            let row_index = row as usize;
            if let Some(header) = table.row_headers.get(row_index)
                && !header.is_empty()
            {
                write_csv_field(&mut csv, header);
                csv.push(',');
            }

            for column in 0..table.column_count() {
                if column > 0 {
                    csv.push(',');
                }
                if let Some(value) = table.get(At::new(row, column)) {
                    csv.push_str(&value.to_string());
                }
            }
            csv.push('\n');
        }
        csv
    }

    #[test]
    fn csv_projection_cursor_matches_lookup_for_sparse_out_of_order_cells() {
        let mut builder = Builder::new("Test", Dimensions::new(3, 4));
        assert!(
            builder
                .set_column_headers(["Col 1", "Col,2", "Col\"3", "Col4"])
                .is_ok()
        );
        assert!(builder.set_row_headers(["row0", "", "r,2"]).is_ok());
        for cell in [
            Cell::new(At::new(2, 3), Value::Text("tail".to_owned())),
            Cell::new(At::new(0, 2), Value::Text("first, value".to_owned())),
            Cell::new(At::new(1, 1), Value::Empty),
            Cell::new(At::new(0, 0), Value::Text("first".to_owned())),
            Cell::new(At::new(2, 0), Value::Text("last\nline".to_owned())),
        ] {
            assert!(builder.push(cell).is_ok());
        }
        let table = builder
            .finish()
            .unwrap_or_else(|error| panic!("unexpected table error: {error}"));

        assert_eq!(table.to_csv(), csv_projection_via_lookup(&table));
        assert_eq!(
            table.to_csv(),
            "Col 1,\"Col,2\",\"Col\"\"3\",Col4\nrow0,first,,\"first, value\",\n,,,\n\"r,2\",\"last\nline\",,,tail\n"
        );
    }

    #[test]
    fn csv_projection_cursor_matches_lookup_for_dense_cells() {
        let mut builder = Builder::new("Test", Dimensions::new(2, 3));
        assert!(builder.set_column_headers(["A", "B", "C"]).is_ok());
        assert!(builder.set_row_headers(["R1", "R2"]).is_ok());
        for (position, value) in [
            (At::new(0, 0), number(1.0)),
            (At::new(0, 1), Value::Text("two".to_owned())),
            (At::new(0, 2), Value::Text("three,".to_owned())),
            (At::new(1, 0), Value::Text("line\nbreak".to_owned())),
            (At::new(1, 1), Value::Boolean(true)),
            (At::new(1, 2), number(4.0)),
        ] {
            assert!(builder.set(position, value).is_ok());
        }
        let table = builder
            .finish()
            .unwrap_or_else(|error| panic!("unexpected table error: {error}"));

        assert_eq!(table.to_csv(), csv_projection_via_lookup(&table));
        assert_eq!(
            table.to_csv(),
            "A,B,C\nR1,1,two,\"three,\"\nR2,\"line\nbreak\",true,4\n"
        );
    }

    #[test]
    fn coordinates_and_ranges_are_checked() {
        let dimensions = Dimensions::new(2, 2);
        assert!(matches!(
            dimensions.range(At::new(0, 0), At::new(3, 2)),
            Err(Error::OutOfBounds { .. })
        ));
        assert!(matches!(
            Area::new(At::new(1, 0), At::new(0, 1)),
            Err(CoordinateError::InvalidRange { .. })
        ));
        assert!(matches!(
            At::try_from_usize(usize::MAX, 0),
            Err(CoordinateError::CoordinateOverflow { .. })
        ));
    }

    #[test]
    fn a1_selectors_are_checked_at_the_table_boundary() {
        let mut builder = Builder::new("Test", Dimensions::new(3, 3));
        assert!(
            builder
                .set_a1("$b$2", Value::Text("stored".to_owned()))
                .is_ok()
        );
        let table = builder
            .finish()
            .unwrap_or_else(|error| panic!("unexpected table error: {error}"));

        assert_eq!(
            table.get_a1("B2"),
            Ok(Some(&Value::Text("stored".to_owned())))
        );
        assert_eq!(table.get_a1("C3"), Ok(None));
        let cells = table
            .cells_a1("A1:C3")
            .unwrap_or_else(|error| panic!("unexpected cell range error: {error}"));
        assert_eq!(cells.count(), 1);
        assert!(matches!(table.get_a1("D1"), Err(Error::OutOfBounds { .. })));
    }

    #[test]
    fn a1_views_preserve_explicit_empty_presence() {
        let mut builder = Builder::new("Test", Dimensions::new(1, 2));
        assert!(builder.set_a1("A1", Value::Empty).is_ok());
        let table = builder
            .finish()
            .unwrap_or_else(|error| panic!("unexpected table error: {error}"));

        assert!(matches!(
            table.view_a1("A1"),
            Ok(View::Stored(&Value::Empty))
        ));
        assert!(matches!(table.view_a1("B1"), Ok(View::Missing)));
        assert!(matches!(
            table.view_a1("C1"),
            Err(Error::OutOfBounds { .. })
        ));
        assert!(matches!(
            table.view_a1("A0"),
            Err(Error::InvalidAddress { .. })
        ));
        assert_eq!(table.cell_count(), 1);
    }

    #[test]
    fn builder_preserves_values_when_a1_parsing_fails() {
        let mut builder = Builder::new("Test", Dimensions::new(1, 1));
        let rejected = builder
            .set_a1("A0", number(7.0))
            .err()
            .unwrap_or_else(|| panic!("invalid A1 address was accepted"));
        assert!(matches!(
            rejected.error(),
            Error::InvalidAddress {
                kind: AddressError::ZeroRow,
                ..
            }
        ));
        let (_error, value) = rejected.into_parts();
        assert_eq!(value, number(7.0));
    }
}
