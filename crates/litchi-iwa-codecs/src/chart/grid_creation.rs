//! Bounded Buffa authoring for a fresh inline chart grid.
//!
//! `ChartGridArchive` is one of the few IWA messages that is useful to
//! construct from an archive-free semantic value.  The native message has
//! repeated row, value, and identifier-map fields, so constructing its
//! generated representation would make the peak allocation proportional to
//! the whole grid before the output buffer is even available.  This codec
//! keeps the request borrowed and emits the repeated framing directly into
//! one caller-owned output allocation.
//!
//! The only generated value used here is the hidden Buffa `GridValueView`.
//! It is a scalar `ViewEncode` leaf; rows, values, labels, and identifier-map
//! entries never enter generated repeated vectors.  The writer's byte order
//! and field defaults intentionally match the native source builder.

use std::{error::Error, fmt, mem::size_of};

mod plan;
use plan::{check_execution_limits, check_options, plan_request};

mod emit;
use emit::{
    checked_add, emit_request, entry_payload_len, message_field_len, overflow_limit,
    scalar_value_encoded_len, string_field_len, varint_field_len,
};

const DEFAULT_OUTPUT_BYTES: usize = 64 * 1024 * 1024;
const DEFAULT_FIELDS: usize = 4 * 1024 * 1024;
const DEFAULT_WORK_BYTES: usize = 512 * 1024 * 1024;
const DEFAULT_RETAINED_BYTES: usize = 512 * 1024 * 1024;
const DEFAULT_SCRATCH_BYTES: usize = 64 * 1024 * 1024;
const DEFAULT_CELLS: usize = 1_000_000;
const DEFAULT_LABELS: usize = 1_000_000;
const DEFAULT_TEXT_BYTES: usize = 64 * 1024 * 1024;
const OUTPUT_ALLOCATIONS: usize = 1;

const GRID_VALUE_FIELD: u32 = 1;
const GRID_ROW_NAME_FIELD: u32 = 1;
const GRID_COLUMN_NAME_FIELD: u32 = 2;
const GRID_ROW_FIELD: u32 = 3;
const GRID_ID_MAP_FIELD: u32 = 4;
const ID_MAP_ROW_FIELD: u32 = 1;
const ID_MAP_COLUMN_FIELD: u32 = 2;
const ENTRY_UNIQUE_ID_FIELD: u32 = 1;
const ENTRY_INDEX_FIELD: u32 = 2;
const WIRE_VARINT: u8 = 0;
const WIRE_LENGTH_DELIMITED: u8 = 2;
const MAX_DEPTH: u32 = 3;
const UUID_BYTES: usize = 36;
const UUID_SUFFIX_MASK: u64 = 0x0000_ffff_ffff_ffff;
const UUID_PREFIX: &[u8] = b"00000000-0000-4000-8000-";

/// A borrowed semantic request for one freshly authored rectangular grid.
///
/// Labels and values remain owned by the caller for the complete preparation
/// and execution lifetime.  The codec never clones them and never exposes a
/// native row, column, or object identifier.
#[derive(Debug, Clone, Copy)]
pub struct ChartGridCreationRequest<'source> {
    row_labels: &'source [String],
    column_labels: &'source [String],
    values: &'source [Vec<Option<f64>>],
    seed: u64,
}

impl<'source> ChartGridCreationRequest<'source> {
    /// Construct a borrowed chart-grid authoring request.
    #[must_use]
    pub const fn new(
        row_labels: &'source [String],
        column_labels: &'source [String],
        values: &'source [Vec<Option<f64>>],
        seed: u64,
    ) -> Self {
        Self {
            row_labels,
            column_labels,
            values,
            seed,
        }
    }

    /// Borrow row labels in native order.
    #[must_use]
    pub const fn row_labels(self) -> &'source [String] {
        self.row_labels
    }

    /// Borrow column labels in native order.
    #[must_use]
    pub const fn column_labels(self) -> &'source [String] {
        self.column_labels
    }

    /// Borrow row-major optional numeric values.
    #[must_use]
    pub const fn values(self) -> &'source [Vec<Option<f64>>] {
        self.values
    }

    /// Return the deterministic identifier seed.
    #[must_use]
    pub const fn seed(self) -> u64 {
        self.seed
    }
}

/// Short alias for callers that use the grid terminology directly.
pub type GridCreationRequest<'source> = ChartGridCreationRequest<'source>;

/// Finite ceilings for one complete chart-grid creation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct EncodeOptions {
    /// Maximum encoded message bytes.
    pub max_output_bytes: usize,
    /// Maximum emitted protobuf fields.
    pub max_fields: usize,
    /// Maximum aggregate planning, Buffa, and emission work.
    pub max_work_bytes: usize,
    /// Maximum logical allocations.
    pub max_allocations: usize,
    /// Maximum request plus output bytes retained by the operation.
    pub max_retained_bytes: usize,
    /// Maximum output staging bytes.
    pub max_scratch_bytes: usize,
    /// Maximum numeric cells.
    pub max_cells: usize,
    /// Maximum row plus column labels.
    pub max_labels: usize,
    /// Maximum UTF-8 label bytes.
    pub max_text_bytes: usize,
    /// Maximum nested message depth.
    pub max_depth: u32,
}

impl EncodeOptions {
    /// Build an explicit finite policy.
    #[must_use]
    pub const fn new(
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_allocations: usize,
        max_retained_bytes: usize,
        max_scratch_bytes: usize,
        max_cells: usize,
        max_labels: usize,
        max_text_bytes: usize,
    ) -> Self {
        Self {
            max_output_bytes,
            max_fields,
            max_work_bytes,
            max_allocations,
            max_retained_bytes,
            max_scratch_bytes,
            max_cells,
            max_labels,
            max_text_bytes,
            max_depth: MAX_DEPTH,
        }
    }

    /// Build a conservative finite policy for one request.
    #[must_use]
    pub const fn for_request(_request: &ChartGridCreationRequest<'_>) -> Self {
        Self::new(
            DEFAULT_OUTPUT_BYTES,
            DEFAULT_FIELDS,
            DEFAULT_WORK_BYTES,
            OUTPUT_ALLOCATIONS,
            DEFAULT_RETAINED_BYTES,
            DEFAULT_SCRATCH_BYTES,
            DEFAULT_CELLS,
            DEFAULT_LABELS,
            DEFAULT_TEXT_BYTES,
        )
    }

    /// Return the output-byte ceiling.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    /// Return the emitted-field ceiling.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Return the work ceiling.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    /// Return the allocation ceiling.
    #[must_use]
    pub const fn max_allocations(self) -> usize {
        self.max_allocations
    }

    /// Return the retained-byte ceiling.
    #[must_use]
    pub const fn max_retained_bytes(self) -> usize {
        self.max_retained_bytes
    }

    /// Return the scratch-byte ceiling.
    #[must_use]
    pub const fn max_scratch_bytes(self) -> usize {
        self.max_scratch_bytes
    }

    /// Return the cell ceiling.
    #[must_use]
    pub const fn max_cells(self) -> usize {
        self.max_cells
    }

    /// Return the label-count ceiling.
    #[must_use]
    pub const fn max_labels(self) -> usize {
        self.max_labels
    }

    /// Return the label-count ceiling using the decoder terminology.
    #[must_use]
    pub const fn max_label_count(self) -> usize {
        self.max_labels()
    }

    /// Return the aggregate text ceiling.
    #[must_use]
    pub const fn max_text_bytes(self) -> usize {
        self.max_text_bytes
    }

    /// Return the nesting ceiling.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Replace the output-byte ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, value: usize) -> Self {
        self.max_output_bytes = value;
        self
    }

    /// Replace the output-byte ceiling with concise execution terminology.
    #[must_use]
    pub const fn with_output_bytes(self, value: usize) -> Self {
        self.with_max_output_bytes(value)
    }

    /// Replace the field ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, value: usize) -> Self {
        self.max_fields = value;
        self
    }

    /// Replace the field ceiling with concise execution terminology.
    #[must_use]
    pub const fn with_fields(self, value: usize) -> Self {
        self.with_max_fields(value)
    }

    /// Replace the work ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, value: usize) -> Self {
        self.max_work_bytes = value;
        self
    }

    /// Replace the work ceiling with concise execution terminology.
    #[must_use]
    pub const fn with_work_bytes(self, value: usize) -> Self {
        self.with_max_work_bytes(value)
    }

    /// Replace the allocation ceiling.
    #[must_use]
    pub const fn with_max_allocations(mut self, value: usize) -> Self {
        self.max_allocations = value;
        self
    }

    /// Replace the allocation ceiling with concise execution terminology.
    #[must_use]
    pub const fn with_allocations(self, value: usize) -> Self {
        self.with_max_allocations(value)
    }

    /// Replace the retained-byte ceiling.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, value: usize) -> Self {
        self.max_retained_bytes = value;
        self
    }

    /// Replace the retained-byte ceiling with concise execution terminology.
    #[must_use]
    pub const fn with_retained_bytes(self, value: usize) -> Self {
        self.with_max_retained_bytes(value)
    }

    /// Replace the scratch-byte ceiling.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, value: usize) -> Self {
        self.max_scratch_bytes = value;
        self
    }

    /// Replace the scratch-byte ceiling with concise execution terminology.
    #[must_use]
    pub const fn with_scratch_bytes(self, value: usize) -> Self {
        self.with_max_scratch_bytes(value)
    }

    /// Replace the cell ceiling.
    #[must_use]
    pub const fn with_max_cells(mut self, value: usize) -> Self {
        self.max_cells = value;
        self
    }

    /// Replace the label-count ceiling.
    #[must_use]
    pub const fn with_max_labels(mut self, value: usize) -> Self {
        self.max_labels = value;
        self
    }

    /// Replace the label-count ceiling using the decoder terminology.
    #[must_use]
    pub const fn with_max_label_count(self, value: usize) -> Self {
        self.with_max_labels(value)
    }

    /// Replace the aggregate text ceiling.
    #[must_use]
    pub const fn with_max_text_bytes(mut self, value: usize) -> Self {
        self.max_text_bytes = value;
        self
    }

    /// Replace the nesting ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, value: u32) -> Self {
        self.max_depth = value;
        self
    }

    /// Convert this preparation policy to execution ceilings.
    #[must_use]
    pub const fn execution_limits(self) -> ExecutionLimits {
        ExecutionLimits {
            output_bytes: self.max_output_bytes,
            fields: self.max_fields,
            work_bytes: self.max_work_bytes,
            allocations: self.max_allocations,
            retained_bytes: self.max_retained_bytes,
            scratch_bytes: self.max_scratch_bytes,
            cells: self.max_cells,
            labels: self.max_labels,
            text_bytes: self.max_text_bytes,
            max_depth: self.max_depth,
        }
    }
}

/// Exact resources required by one prepared chart-grid creation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ExecutionRequirements {
    /// Encoded `ChartGridArchive` bytes.
    pub output_bytes: usize,
    /// Emitted protobuf field count.
    pub fields: usize,
    /// Aggregate checked planning, Buffa, and streaming work.
    pub work_bytes: usize,
    /// Maximum nested message depth.
    pub max_depth: u32,
    /// Logical allocations, currently one output vector.
    pub allocations: usize,
    /// Borrowed request representation plus candidate bytes.
    pub retained_bytes: usize,
    /// Candidate output staging bytes.
    pub scratch_bytes: usize,
    /// Numeric cell count.
    pub cells: usize,
    /// Row plus column label count.
    pub labels: usize,
    /// Aggregate UTF-8 label bytes.
    pub text_bytes: usize,
}

impl ExecutionRequirements {
    /// Return exact execution ceilings.
    #[must_use]
    pub const fn exact(self) -> ExecutionLimits {
        ExecutionLimits {
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
            cells: self.cells,
            labels: self.labels,
            text_bytes: self.text_bytes,
            max_depth: self.max_depth,
        }
    }

    /// Compatibility alias for exact limits.
    #[must_use]
    pub const fn exact_limits(self) -> ExecutionLimits {
        self.exact()
    }

    /// Return the encoded byte count.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Return the field count.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Return the aggregate work count.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Return the logical allocation count.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Return retained bytes.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Return scratch bytes.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Return numeric cell count.
    #[must_use]
    pub const fn cells(self) -> usize {
        self.cells
    }

    /// Return row plus column labels.
    #[must_use]
    pub const fn labels(self) -> usize {
        self.labels
    }

    /// Compatibility spelling for label count.
    #[must_use]
    pub const fn label_count(self) -> usize {
        self.labels()
    }

    /// Return aggregate label text bytes.
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    /// Compatibility spelling for aggregate text.
    #[must_use]
    pub const fn text(self) -> usize {
        self.text_bytes()
    }
}

/// Caller-provided ceilings for the execution phase.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ExecutionLimits {
    /// Maximum encoded bytes.
    pub output_bytes: usize,
    /// Maximum fields.
    pub fields: usize,
    /// Maximum aggregate work.
    pub work_bytes: usize,
    /// Maximum logical allocations.
    pub allocations: usize,
    /// Maximum retained bytes.
    pub retained_bytes: usize,
    /// Maximum scratch bytes.
    pub scratch_bytes: usize,
    /// Maximum cells.
    pub cells: usize,
    /// Maximum labels.
    pub labels: usize,
    /// Maximum text bytes.
    pub text_bytes: usize,
    /// Maximum nesting depth.
    pub max_depth: u32,
}

impl ExecutionLimits {
    /// Build exact limits from requirements.
    #[must_use]
    pub const fn exact(requirements: ExecutionRequirements) -> Self {
        requirements.exact()
    }

    /// Replace output ceiling.
    #[must_use]
    pub const fn with_output_bytes(mut self, value: usize) -> Self {
        self.output_bytes = value;
        self
    }

    /// Replace output ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_output_bytes(self, value: usize) -> Self {
        self.with_output_bytes(value)
    }

    /// Replace field ceiling.
    #[must_use]
    pub const fn with_fields(mut self, value: usize) -> Self {
        self.fields = value;
        self
    }

    /// Replace field ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_fields(self, value: usize) -> Self {
        self.with_fields(value)
    }

    /// Replace work ceiling.
    #[must_use]
    pub const fn with_work_bytes(mut self, value: usize) -> Self {
        self.work_bytes = value;
        self
    }

    /// Replace work ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_work_bytes(self, value: usize) -> Self {
        self.with_work_bytes(value)
    }

    /// Replace allocation ceiling.
    #[must_use]
    pub const fn with_allocations(mut self, value: usize) -> Self {
        self.allocations = value;
        self
    }

    /// Replace allocation ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_allocations(self, value: usize) -> Self {
        self.with_allocations(value)
    }

    /// Replace retained-byte ceiling.
    #[must_use]
    pub const fn with_retained_bytes(mut self, value: usize) -> Self {
        self.retained_bytes = value;
        self
    }

    /// Replace retained-byte ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_retained_bytes(self, value: usize) -> Self {
        self.with_retained_bytes(value)
    }

    /// Replace scratch-byte ceiling.
    #[must_use]
    pub const fn with_scratch_bytes(mut self, value: usize) -> Self {
        self.scratch_bytes = value;
        self
    }

    /// Replace scratch-byte ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_scratch_bytes(self, value: usize) -> Self {
        self.with_scratch_bytes(value)
    }

    /// Replace cell ceiling.
    #[must_use]
    pub const fn with_cells(mut self, value: usize) -> Self {
        self.cells = value;
        self
    }

    /// Replace cell ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_cells(self, value: usize) -> Self {
        self.with_cells(value)
    }

    /// Replace label ceiling.
    #[must_use]
    pub const fn with_labels(mut self, value: usize) -> Self {
        self.labels = value;
        self
    }

    /// Replace label ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_labels(self, value: usize) -> Self {
        self.with_labels(value)
    }

    /// Replace label ceiling using decoder terminology.
    #[must_use]
    pub const fn with_max_label_count(self, value: usize) -> Self {
        self.with_max_labels(value)
    }

    /// Replace text ceiling.
    #[must_use]
    pub const fn with_text_bytes(mut self, value: usize) -> Self {
        self.text_bytes = value;
        self
    }

    /// Replace text ceiling using the options spelling.
    #[must_use]
    pub const fn with_max_text_bytes(self, value: usize) -> Self {
        self.with_text_bytes(value)
    }

    /// Replace nesting ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, value: u32) -> Self {
        self.max_depth = value;
        self
    }
}

/// One resource axis refused by preparation or execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum EncodeLimit {
    /// Encoded output bytes exceeded their ceiling.
    Output { observed: usize, maximum: usize },
    /// Emitted fields exceeded their ceiling.
    Fields { observed: usize, maximum: usize },
    /// Aggregate work exceeded its ceiling.
    Work { observed: usize, maximum: usize },
    /// Logical allocation count exceeded its ceiling.
    Allocations { observed: usize, maximum: usize },
    /// Retained bytes exceeded their ceiling.
    Retained { observed: usize, maximum: usize },
    /// Scratch bytes exceeded their ceiling.
    Scratch { observed: usize, maximum: usize },
    /// Numeric cell count exceeded its ceiling.
    Cells { observed: usize, maximum: usize },
    /// Label count exceeded its ceiling.
    Labels { observed: usize, maximum: usize },
    /// UTF-8 label bytes exceeded their ceiling.
    Text { observed: usize, maximum: usize },
    /// Message nesting exceeded its ceiling.
    Nesting { observed: u32, maximum: u32 },
}

/// Shape or scalar failure found before output allocation.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum InvalidInput {
    /// No row labels were supplied.
    EmptyRows,
    /// No column labels were supplied.
    EmptyColumns,
    /// Value-row count differs from row-label count.
    RowCountMismatch { expected: usize, actual: usize },
    /// One value row has the wrong width.
    ColumnCountMismatch {
        row: usize,
        expected: usize,
        actual: usize,
    },
    /// One cell contains NaN or infinity.
    NonFiniteNumeric { row: usize, column: usize },
    /// A row or column index cannot be represented by the native uint32 map.
    IndexTooLarge { axis: &'static str, index: usize },
}

/// Failure from bounded chart-grid authoring.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum EncodeError {
    /// The borrowed request is not a valid rectangular finite grid.
    InvalidInput(InvalidInput),
    /// A caller-selected resource ceiling was exceeded.
    Limit(EncodeLimit),
    /// The one output allocation could not be reserved.
    Allocation { amount: usize },
    /// Buffa rejected a scalar leaf encoding.
    Buffa(buffa::EncodeError),
    /// The static plan and streaming emitter disagreed.
    Verification,
}

impl EncodeError {
    /// Return the resource limit, if this is a limit failure.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<EncodeLimit> {
        match self {
            Self::Limit(limit) => Some(*limit),
            _ => None,
        }
    }

    /// Return the output allocation amount, if present.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self {
            Self::Allocation { amount } => Some(*amount),
            _ => None,
        }
    }
}

impl fmt::Display for EncodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidInput(input) => write!(formatter, "invalid chart-grid input: {input:?}"),
            Self::Limit(EncodeLimit::Output { observed, maximum }) => write!(
                formatter,
                "chart-grid output has {observed} bytes; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "chart-grid emits {observed} fields; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "chart-grid creation requires {observed} work bytes; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "chart-grid creation requires {observed} allocations; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Retained { observed, maximum }) => write!(
                formatter,
                "chart-grid creation retains {observed} bytes; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Scratch { observed, maximum }) => write!(
                formatter,
                "chart-grid creation stages {observed} bytes; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Cells { observed, maximum }) => write!(
                formatter,
                "chart-grid contains {observed} cells; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Labels { observed, maximum }) => write!(
                formatter,
                "chart-grid contains {observed} labels; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Text { observed, maximum }) => write!(
                formatter,
                "chart-grid labels contain {observed} UTF-8 bytes; maximum is {maximum}"
            ),
            Self::Limit(EncodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "chart-grid nesting {observed} exceeds maximum {maximum}"
            ),
            Self::Allocation { amount } => write!(
                formatter,
                "cannot allocate chart-grid output for {amount} bytes"
            ),
            Self::Buffa(error) => error.fmt(formatter),
            Self::Verification => formatter.write_str("chart-grid creation verification failed"),
        }
    }
}

impl Error for EncodeError {}

impl From<buffa::EncodeError> for EncodeError {
    fn from(error: buffa::EncodeError) -> Self {
        Self::Buffa(error)
    }
}

/// Encoded chart-grid bytes plus exact resource evidence.
#[derive(Debug, PartialEq, Eq)]
pub struct EncodeOutput {
    bytes: Vec<u8>,
    report: ExecutionRequirements,
}

impl EncodeOutput {
    /// Borrow the encoded `ChartGridArchive` payload.
    #[must_use]
    pub fn bytes(&self) -> &[u8] {
        &self.bytes
    }

    /// Consume the result and return encoded bytes.
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.bytes
    }

    /// Return exact creation requirements.
    #[must_use]
    pub const fn report(&self) -> ExecutionRequirements {
        self.report
    }
}

/// A request whose exact output plan has been prepared without allocation.
#[derive(Clone, Copy)]
pub struct PreparedChartGridCreation<'source> {
    request: ChartGridCreationRequest<'source>,
    requirements: ExecutionRequirements,
}

impl fmt::Debug for PreparedChartGridCreation<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedChartGridCreation")
            .field("rows", &self.request.row_labels.len())
            .field("columns", &self.request.column_labels.len())
            .field("seed", &self.request.seed)
            .field("requirements", &self.requirements)
            .finish()
    }
}

impl<'source> PreparedChartGridCreation<'source> {
    /// Return the exact aggregate execution requirements.
    #[must_use]
    pub const fn execution_requirements(self) -> ExecutionRequirements {
        self.requirements
    }

    /// Encode after checking every caller-provided execution ceiling.
    pub fn execute(self, limits: ExecutionLimits) -> Result<EncodeOutput, EncodeError> {
        check_execution_limits(self.requirements, limits)?;
        let mut output = Vec::new();
        output
            .try_reserve_exact(self.requirements.output_bytes)
            .map_err(|_| EncodeError::Allocation {
                amount: self.requirements.output_bytes,
            })?;
        if output.capacity() < self.requirements.output_bytes {
            return Err(EncodeError::Allocation {
                amount: self.requirements.output_bytes,
            });
        }

        let mut scalar_cache = buffa::SizeCache::new();
        emit_request(
            self.request,
            self.requirements,
            &mut output,
            &mut scalar_cache,
        )?;
        if output.len() != self.requirements.output_bytes {
            return Err(EncodeError::Verification);
        }
        Ok(EncodeOutput {
            bytes: output,
            report: self.requirements,
        })
    }

    /// Execute with the exact prepared ceilings.
    pub fn into_output(self) -> Result<EncodeOutput, EncodeError> {
        self.execute(self.requirements.exact())
    }
}

/// Prepare one borrowed grid without allocating output bytes.
pub fn prepare_chart_grid_creation<'source>(
    request: ChartGridCreationRequest<'source>,
    options: EncodeOptions,
) -> Result<PreparedChartGridCreation<'source>, EncodeError> {
    let plan = plan_request(request, options)?;
    check_options(plan, options)?;
    Ok(PreparedChartGridCreation {
        request,
        requirements: plan,
    })
}

/// Encode one borrowed chart grid using the exact finite policy supplied.
pub fn encode_chart_grid(
    request: ChartGridCreationRequest<'_>,
    options: EncodeOptions,
) -> Result<EncodeOutput, EncodeError> {
    prepare_chart_grid_creation(request, options)?.into_output()
}

#[cfg(test)]
mod tests;

#[cfg(test)]
mod parity_tests;
