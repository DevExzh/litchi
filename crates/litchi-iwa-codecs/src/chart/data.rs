//! Strict borrowed decoding of modern iWork chart grid data.
//!
//! A modern chart stores its data in the `TSCH.ChartArchive` unity extension
//! (field 10000) on a `TSCH.ChartDrawableArchive` message (route 5021).  The
//! selected `ChartGridArchive` is scanned by hand so row and value repetitions
//! remain borrowed source spans.  Buffa is used only for a bounded lazy view
//! of the selected chart `grid` span and each selected `GridValue` scalar.
//! Unknown fields, the native row/column id map, and all future data fields
//! stay source-authoritative.

use std::{fmt, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
pub use read::{decode_grid, decode_grid_with_report, decode_modern, decode_modern_with_report};
use read::{read_unchecked_numeric, same_float};

mod wire;
use wire::{Budget, WireValue, next_field, parse_unchecked_field};

/// Native route for `TSCH.ChartDrawableArchive`.
pub const MODERN_CHART_DRAWABLE_MESSAGE_TYPE: u32 = 5_021;
/// Native chart unity extension field on `TSCH.ChartDrawableArchive`.
pub const MODERN_CHART_EXTENSION_FIELD: u32 = 10_000;

const MODERN_GRID_FIELD: u32 = 7;
const GRID_ROW_NAME_FIELD: u32 = 1;
const GRID_COLUMN_NAME_FIELD: u32 = 2;
const GRID_ROW_FIELD: u32 = 3;
const GRID_ID_MAP_FIELD: u32 = 4;
const GRID_VALUE_FIELD: u32 = 1;
const GRID_VALUE_DATE_1_0_FIELD: u32 = 2;
const GRID_VALUE_DURATION_FIELD: u32 = 3;
const GRID_VALUE_DATE_FIELD: u32 = 4;

const MAX_RECURSION_LIMIT: u32 = 64;
const MAX_AUTOMATIC_LIMIT: usize = 64 * 1024 * 1024;

/// Finite limits applied to one complete modern chart-data decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    max_depth: u32,
    max_cells: usize,
    max_label_count: usize,
    max_text_bytes: usize,
    max_output_bytes: usize,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Build an explicit bytes/fields/work/depth/cells/labels/text policy.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_depth: u32,
        max_cells: usize,
        max_label_count: usize,
        max_text_bytes: usize,
    ) -> Self {
        Self {
            max_input_bytes,
            max_fields,
            max_work_bytes,
            max_depth,
            max_cells,
            max_label_count,
            max_text_bytes,
            max_output_bytes: max_input_bytes,
            max_allocations: max_input_bytes,
            max_retained_bytes: max_input_bytes,
            max_scratch_bytes: max_input_bytes,
        }
    }

    /// Build finite limits from the caller-owned source length.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        let fields = bytes
            .checked_mul(8)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .clamp(1, MAX_AUTOMATIC_LIMIT);
        let work = bytes
            .checked_mul(32)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .clamp(1, MAX_AUTOMATIC_LIMIT);
        let cells = bytes.clamp(1, MAX_AUTOMATIC_LIMIT);
        let output = bytes
            .checked_mul(2)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .clamp(1, MAX_AUTOMATIC_LIMIT);
        let retained = bytes
            .checked_mul(4)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .min(MAX_AUTOMATIC_LIMIT)
            .max(bytes);
        let scratch = bytes
            .checked_mul(4)
            .unwrap_or(MAX_AUTOMATIC_LIMIT)
            .min(MAX_AUTOMATIC_LIMIT)
            .max(bytes);
        Self::new(bytes, fields, work, 16, cells, bytes, bytes)
            .with_max_output_bytes(output)
            .with_max_allocations(1)
            .with_max_retained_bytes(retained)
            .with_max_scratch_bytes(scratch)
    }

    /// Aggregate source-byte ceiling.
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_input_bytes
    }

    /// Aggregate wire-field ceiling.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Aggregate strict-plus-Buffa work ceiling.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    /// Maximum protobuf nesting depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Maximum numeric cell count.
    #[must_use]
    pub const fn max_cells(self) -> usize {
        self.max_cells
    }

    /// Maximum row plus column label count.
    #[must_use]
    pub const fn max_label_count(self) -> usize {
        self.max_label_count
    }

    /// Maximum aggregate UTF-8 label bytes.
    #[must_use]
    pub const fn max_text_bytes(self) -> usize {
        self.max_text_bytes
    }

    /// Candidate output-byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    /// Logical allocation ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_allocations(self) -> usize {
        self.max_allocations
    }

    /// Source-plus-candidate retained-byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_retained_bytes(self) -> usize {
        self.max_retained_bytes
    }

    /// Candidate scratch-byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_scratch_bytes(self) -> usize {
        self.max_scratch_bytes
    }

    /// Replace the source-byte ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, maximum: usize) -> Self {
        self.max_input_bytes = maximum;
        self
    }

    /// Compatibility spelling for message-oriented callers.
    #[must_use]
    pub const fn with_max_message_bytes(self, maximum: usize) -> Self {
        self.with_max_input_bytes(maximum)
    }

    /// Replace the wire-field ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Replace the work ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Replace the nesting ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, maximum: u32) -> Self {
        self.max_depth = maximum;
        self
    }

    /// Compatibility spelling for callers using Buffa terminology.
    #[must_use]
    pub const fn with_recursion_limit(self, maximum: u32) -> Self {
        self.with_max_depth(maximum)
    }

    /// Replace the cell ceiling.
    #[must_use]
    pub const fn with_max_cells(mut self, maximum: usize) -> Self {
        self.max_cells = maximum;
        self
    }

    /// Replace the row/column label-count ceiling.
    #[must_use]
    pub const fn with_max_label_count(mut self, maximum: usize) -> Self {
        self.max_label_count = maximum;
        self
    }

    /// Replace the aggregate UTF-8 label-byte ceiling.
    #[must_use]
    pub const fn with_max_text_bytes(mut self, maximum: usize) -> Self {
        self.max_text_bytes = maximum;
        self
    }

    /// Replace the candidate output-byte ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the logical allocation ceiling.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    /// Replace the source-plus-candidate retained-byte ceiling.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.max_retained_bytes = maximum;
        self
    }

    /// Replace the candidate scratch-byte ceiling.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.max_scratch_bytes = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_input_bytes)
            // Unknown fields are structurally bounded by the strict pass and
            // must remain ignorable for future native GridValue fields.
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_input_bytes))
            .with_recursion_limit(self.max_depth.min(MAX_RECURSION_LIMIT))
    }
}

/// A lazily reparsed borrowed list of repeated UTF-8 labels.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct LabelList<'source> {
    source: &'source [u8],
    field_number: u32,
    length: usize,
}

impl fmt::Debug for LabelList<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("LabelList")
            .field("field_number", &self.field_number)
            .field("length", &self.length)
            .field("source_len", &self.source.len())
            .finish()
    }
}

impl<'source> LabelList<'source> {
    const fn new(source: &'source [u8], field_number: u32, length: usize) -> Self {
        Self {
            source,
            field_number,
            length,
        }
    }

    /// Number of validated labels.
    #[must_use]
    pub const fn len(self) -> usize {
        self.length
    }

    /// Whether no label was present.
    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.length == 0
    }

    /// Borrow one validated label by ordinal.
    #[must_use]
    pub fn get(self, index: usize) -> Option<&'source str> {
        (index < self.length)
            .then(|| self.iter().nth(index))
            .flatten()
    }

    /// Iterate labels in native wire order.
    #[must_use]
    pub fn iter(self) -> LabelIter<'source> {
        LabelIter {
            remaining: self.source,
            field_number: self.field_number,
            emitted: 0,
            length: self.length,
        }
    }
}

/// Iterator returned by [`LabelList::iter`].
#[derive(Clone, Copy)]
pub struct LabelIter<'source> {
    remaining: &'source [u8],
    field_number: u32,
    emitted: usize,
    length: usize,
}

impl fmt::Debug for LabelIter<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("LabelIter")
            .field("field_number", &self.field_number)
            .field("emitted", &self.emitted)
            .field("length", &self.length)
            .field("remaining_len", &self.remaining.len())
            .finish()
    }
}

impl<'source> Iterator for LabelIter<'source> {
    type Item = &'source str;

    fn next(&mut self) -> Option<Self::Item> {
        while self.emitted < self.length && !self.remaining.is_empty() {
            let field = parse_unchecked_field(&mut self.remaining).ok()??;
            if field.number != self.field_number {
                continue;
            }
            let WireValue::LengthDelimited(bytes) = field.value else {
                return None;
            };
            let text = str::from_utf8(bytes).ok()?;
            self.emitted += 1;
            return Some(text);
        }
        None
    }
}

/// A borrowed row sequence. Every row has exactly the number of values in
/// [`ChartDataSnapshot::column_labels`].
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct GridRows<'source> {
    source: &'source [u8],
    length: usize,
    columns: usize,
}

impl fmt::Debug for GridRows<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("GridRows")
            .field("length", &self.length)
            .field("columns", &self.columns)
            .field("source_len", &self.source.len())
            .finish()
    }
}

impl<'source> GridRows<'source> {
    /// Number of validated rows.
    #[must_use]
    pub const fn len(self) -> usize {
        self.length
    }

    /// Whether no row is present.
    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.length == 0
    }

    /// Iterate rows in native wire order.
    #[must_use]
    pub fn iter(self) -> GridRowIter<'source> {
        GridRowIter {
            remaining: self.source,
            emitted: 0,
            length: self.length,
            columns: self.columns,
        }
    }
}

/// One borrowed row from a modern chart grid.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct GridRow<'source> {
    source: &'source [u8],
    length: usize,
}

impl fmt::Debug for GridRow<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("GridRow")
            .field("value_count", &self.length)
            .field("source_len", &self.source.len())
            .finish()
    }
}

impl<'source> GridRow<'source> {
    /// Number of validated values in this row.
    #[must_use]
    pub const fn len(self) -> usize {
        self.length
    }

    /// Whether this row contains no numeric cells.
    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.length == 0
    }

    /// Iterate values in native wire order.
    #[must_use]
    pub fn values(self) -> GridValueIter<'source> {
        GridValueIter {
            remaining: self.source,
            emitted: 0,
            length: self.length,
        }
    }
}

/// Borrowed modern chart data with no generated repeated-field allocation.
#[derive(Clone, Copy, PartialEq, Eq)]
pub struct ChartDataSnapshot<'source> {
    source: &'source [u8],
    grid_source: &'source [u8],
    row_labels: LabelList<'source>,
    column_labels: LabelList<'source>,
    rows: GridRows<'source>,
}

impl fmt::Debug for ChartDataSnapshot<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ChartDataSnapshot")
            .field("source_len", &self.source.len())
            .field("grid_source_len", &self.grid_source.len())
            .field("row_label_count", &self.row_labels.len())
            .field("column_label_count", &self.column_labels.len())
            .field("row_count", &self.rows.len())
            .field("column_count", &self.rows.columns)
            .finish()
    }
}

impl<'source> ChartDataSnapshot<'source> {
    /// Exact caller-owned input bytes.
    #[must_use]
    pub const fn source(self) -> &'source [u8] {
        self.source
    }

    /// Exact embedded `ChartGridArchive` bytes.
    #[must_use]
    pub const fn grid_source(self) -> &'source [u8] {
        self.grid_source
    }

    /// Borrowed row labels.
    #[must_use]
    pub const fn row_labels(self) -> LabelList<'source> {
        self.row_labels
    }

    /// Compatibility spelling matching the owned chart-data facade.
    #[must_use]
    pub const fn row_names(self) -> LabelList<'source> {
        self.row_labels()
    }

    /// Borrowed column labels.
    #[must_use]
    pub const fn column_labels(self) -> LabelList<'source> {
        self.column_labels
    }

    /// Compatibility spelling matching the owned chart-data facade.
    #[must_use]
    pub const fn column_names(self) -> LabelList<'source> {
        self.column_labels()
    }

    /// Borrowed rectangular row sequence.
    #[must_use]
    pub const fn rows(self) -> GridRows<'source> {
        self.rows
    }

    /// Compatibility spelling for callers that model rows as values.
    #[must_use]
    pub const fn values(self) -> GridRows<'source> {
        self.rows()
    }

    /// Number of rows in the rectangular grid.
    #[must_use]
    pub const fn row_count(self) -> usize {
        self.rows.length
    }

    /// Number of columns in the rectangular grid.
    #[must_use]
    pub const fn column_count(self) -> usize {
        self.rows.columns
    }
}

/// Iterator returned by [`GridRows::iter`].
#[derive(Clone, Copy)]
pub struct GridRowIter<'source> {
    remaining: &'source [u8],
    emitted: usize,
    length: usize,
    columns: usize,
}

impl fmt::Debug for GridRowIter<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("GridRowIter")
            .field("emitted", &self.emitted)
            .field("length", &self.length)
            .field("columns", &self.columns)
            .field("remaining_len", &self.remaining.len())
            .finish()
    }
}

impl<'source> Iterator for GridRowIter<'source> {
    type Item = GridRow<'source>;

    fn next(&mut self) -> Option<Self::Item> {
        while self.emitted < self.length && !self.remaining.is_empty() {
            let field = parse_unchecked_field(&mut self.remaining).ok()??;
            if field.number != GRID_ROW_FIELD {
                continue;
            }
            let WireValue::LengthDelimited(source) = field.value else {
                return None;
            };
            self.emitted += 1;
            return Some(GridRow {
                source,
                length: self.columns,
            });
        }
        None
    }
}

/// Iterator returned by [`GridRow::values`].
#[derive(Clone, Copy)]
pub struct GridValueIter<'source> {
    remaining: &'source [u8],
    emitted: usize,
    length: usize,
}

impl fmt::Debug for GridValueIter<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("GridValueIter")
            .field("emitted", &self.emitted)
            .field("length", &self.length)
            .field("remaining_len", &self.remaining.len())
            .finish()
    }
}

impl<'source> Iterator for GridValueIter<'source> {
    type Item = Option<f64>;

    fn next(&mut self) -> Option<Self::Item> {
        while self.emitted < self.length && !self.remaining.is_empty() {
            let field = parse_unchecked_field(&mut self.remaining).ok()??;
            if field.number != GRID_VALUE_FIELD {
                continue;
            }
            let WireValue::LengthDelimited(source) = field.value else {
                return None;
            };
            self.emitted += 1;
            return Some(read_unchecked_numeric(source));
        }
        None
    }
}

/// Complete accounting for one chart-data decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DecodeReport {
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    cell_count: usize,
    label_count: usize,
    text_bytes: usize,
    allocations: usize,
    retained_bytes: usize,
}

impl DecodeReport {
    /// Root encoded bytes retained by the snapshot.
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.source_bytes
    }

    /// Strictly visited fields, including ignored fields and groups.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate strict-plus-Buffa work charged before return.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nested message depth observed.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Validated numeric cell count.
    #[must_use]
    pub const fn cell_count(self) -> usize {
        self.cell_count
    }

    /// Validated row/column label count.
    #[must_use]
    pub const fn label_count(self) -> usize {
        self.label_count
    }

    /// Aggregate UTF-8 label bytes.
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    /// Generated-view allocations. Repeated fields are borrowed.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source bytes retained by the returned snapshot.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }
}

/// Resource axis rejected by chart-data ingress.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Source bytes exceed the configured ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Visited fields exceed the configured ceiling.
    Fields { observed: usize, maximum: usize },
    /// Work exceeds the configured ceiling.
    Work { observed: usize, maximum: usize },
    /// Nested message depth exceeds the configured ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Numeric cells exceed the configured ceiling.
    Cells { observed: usize, maximum: usize },
    /// Labels exceed the configured ceiling.
    Labels { observed: usize, maximum: usize },
    /// UTF-8 label bytes exceed the configured ceiling.
    Text { observed: usize, maximum: usize },
}

/// Failure from strict chart-data preflight or its private Buffa views.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
    report: DecodeReport,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Limit(DecodeLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    InvalidUtf8(&'static str),
    NonFiniteNumeric,
    NonRectangular {
        rows: usize,
        row_labels: usize,
        columns: usize,
        column_labels: usize,
    },
    Projection,
}

impl DecodeError {
    /// Complete accounting observed before failure.
    #[must_use]
    pub const fn report(&self) -> DecodeReport {
        self.report
    }

    /// Typed resource limit, when applicable.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return the missing required field, if applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            _ => None,
        }
    }

    /// Return the duplicated singular field, if applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Whether a finite numeric cell was rejected.
    #[must_use]
    pub const fn is_non_finite_numeric(&self) -> bool {
        matches!(self.kind, DecodeErrorKind::NonFiniteNumeric)
    }

    /// Whether row/column dimensions disagree.
    #[must_use]
    pub const fn is_non_rectangular(&self) -> bool {
        matches!(self.kind, DecodeErrorKind::NonRectangular { .. })
    }

    /// Return byte-limit values, if applicable.
    #[must_use]
    pub const fn input_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Bytes { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return field-limit values, if applicable.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return work-limit values, if applicable.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Work { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return cell-limit values, if applicable.
    #[must_use]
    pub const fn cell_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Cells { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return label-limit values, if applicable.
    #[must_use]
    pub const fn label_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Labels { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return text-limit values, if applicable.
    #[must_use]
    pub const fn text_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Text { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    /// Return nesting-limit values, if applicable.
    #[must_use]
    pub const fn depth_limit_values(&self) -> Option<(u32, u32)> {
        match self.kind {
            DecodeErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => {
                Some((observed, maximum))
            },
            _ => None,
        }
    }

    const fn new(kind: DecodeErrorKind, report: DecodeReport) -> Self {
        Self { kind, report }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Limit(DecodeLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "chart data input bytes {observed} exceed maximum {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "chart data visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "chart data requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "chart data nesting {observed} exceeds maximum {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Cells { observed, maximum }) => write!(
                formatter,
                "chart data contains {observed} cells; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Labels { observed, maximum }) => write!(
                formatter,
                "chart data contains {observed} labels; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Text { observed, maximum }) => write!(
                formatter,
                "chart data contains {observed} UTF-8 bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::InvalidUtf8(field) => write!(formatter, "{field} is invalid UTF-8"),
            DecodeErrorKind::NonFiniteNumeric => {
                formatter.write_str("chart numeric values must be finite")
            },
            DecodeErrorKind::NonRectangular {
                rows,
                row_labels,
                columns,
                column_labels,
            } => write!(
                formatter,
                "chart data is not rectangular: {rows} rows/{columns} values versus {row_labels} row labels/{column_labels} column labels"
            ),
            DecodeErrorKind::Projection => formatter
                .write_str("chart data strict preflight disagrees with the Buffa projection"),
        }
    }
}

impl std::error::Error for DecodeError {}

mod rewrite;

pub use rewrite::{
    PreparedChartDataRewrite, RewriteError, RewriteExecutionLimits, RewriteExecutionRequirements,
    RewriteLimit, RewriteOutput, RewriteReport, prepare_chart_data_rewrite,
};

#[cfg(test)]
mod tests;

#[cfg(test)]
mod rewrite_tests;
