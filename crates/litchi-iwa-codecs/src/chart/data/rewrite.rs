//! Source-preserving numeric chart-grid rewrites.
//!
//! The decoder in the parent module remains the source of truth for the
//! semantic shape.  This module only changes the selected `GridValue` field
//! (field 1) and copies every other wire span verbatim.  In particular, the
//! native labels, id map, date/duration fields, unknown fields, and envelope
//! framing remain caller-owned bytes.

use super::{
    ChartDataSnapshot, DecodeError, DecodeOptions, DecodeReport, GRID_ROW_FIELD, GRID_VALUE_FIELD,
    MODERN_CHART_EXTENSION_FIELD, MODERN_GRID_FIELD, decode_modern_with_report, same_float,
};
use std::{error::Error, fmt};

mod plan;
use plan::{Account, candidate_work, plan_chart, plan_grid, plan_root, plan_row, plan_value};

mod emit;
use emit::{MeasureSink, VecSink, add_len, emit_root, length_field_len};

mod wire;
use wire::{RawField, next_raw_field};

const ROOT_DEPTH: u32 = 1;
const CHART_DEPTH: u32 = 2;
const GRID_DEPTH: u32 = 3;
const ROW_DEPTH: u32 = 4;
const VALUE_DEPTH: u32 = 5;
const MAX_RECURSION_LIMIT: u32 = 64;

/// Exact finite resources required by one prepared chart-data rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    /// Candidate payload bytes.
    pub output_bytes: usize,
    /// Aggregate source, emission, and candidate field visits.
    pub fields: usize,
    /// Aggregate strict, projection, planning, emission, and readback work.
    pub work_bytes: usize,
    /// Maximum nested message depth needed by the transaction.
    pub max_depth: u32,
    /// Logical candidate allocations.
    pub allocations: usize,
    /// Source plus candidate bytes retained together.
    pub retained_bytes: usize,
    /// Candidate staging bytes charged before allocation.
    pub scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
    /// Convert exact requirements to caller-enforced execution ceilings.
    #[must_use]
    pub const fn exact(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits {
            output_bytes: self.output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: self.allocations,
            retained_bytes: self.retained_bytes,
            scratch_bytes: self.scratch_bytes,
        }
    }

    /// Compatibility alias for callers that spell this as exact limits.
    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        self.exact()
    }
}

/// Caller-provided ceilings checked before the candidate allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    /// Candidate payload bytes.
    pub output_bytes: usize,
    /// Aggregate field visits.
    pub fields: usize,
    /// Aggregate work bytes.
    pub work_bytes: usize,
    /// Maximum nested message depth.
    pub max_depth: u32,
    /// Logical allocations.
    pub allocations: usize,
    /// Source plus candidate retained bytes.
    pub retained_bytes: usize,
    /// Candidate staging bytes.
    pub scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    /// Build exact limits from one prepared requirement set.
    #[must_use]
    pub const fn exact(requirements: RewriteExecutionRequirements) -> Self {
        requirements.exact()
    }

    /// Replace the output-byte ceiling.
    #[must_use]
    pub const fn with_output_bytes(mut self, value: usize) -> Self {
        self.output_bytes = value;
        self
    }

    /// Replace the field ceiling.
    #[must_use]
    pub const fn with_fields(mut self, value: usize) -> Self {
        self.fields = value;
        self
    }

    /// Replace the work-byte ceiling.
    #[must_use]
    pub const fn with_work_bytes(mut self, value: usize) -> Self {
        self.work_bytes = value;
        self
    }

    /// Replace the nesting ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, value: u32) -> Self {
        self.max_depth = value;
        self
    }

    /// Replace the allocation ceiling.
    #[must_use]
    pub const fn with_allocations(mut self, value: usize) -> Self {
        self.allocations = value;
        self
    }

    /// Replace the retained-byte ceiling.
    #[must_use]
    pub const fn with_retained_bytes(mut self, value: usize) -> Self {
        self.retained_bytes = value;
        self
    }

    /// Replace the scratch-byte ceiling.
    #[must_use]
    pub const fn with_scratch_bytes(mut self, value: usize) -> Self {
        self.scratch_bytes = value;
        self
    }
}

/// Resource axis rejected by a rewrite preparation or execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum RewriteLimit {
    /// Source bytes exceed the configured input ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Field visits exceed the configured ceiling.
    Fields { observed: usize, maximum: usize },
    /// Work exceeds the configured ceiling.
    Work { observed: usize, maximum: usize },
    /// Candidate output exceeds the configured ceiling.
    Output { observed: usize, maximum: usize },
    /// Nested message depth exceeds the configured ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Logical allocations exceed the configured ceiling.
    Allocations { observed: usize, maximum: usize },
    /// Source plus candidate retention exceeds the configured ceiling.
    Retained { observed: usize, maximum: usize },
    /// Candidate staging exceeds the configured ceiling.
    Scratch { observed: usize, maximum: usize },
}

/// Failure from chart-data decode, shape validation, planning, or execution.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum RewriteError {
    /// The source failed strict chart-data decoding.
    Decode(DecodeError),
    /// A finite rewrite resource ceiling was exceeded.
    Limit(RewriteLimit),
    /// The request dimensions differ from the decoded rectangular grid.
    Shape {
        expected_rows: usize,
        actual_rows: usize,
        expected_columns: usize,
        actual_columns: usize,
    },
    /// A requested cell is not finite.
    NonFiniteNumeric { row: usize, column: usize },
    /// Candidate output could not be reserved exactly.
    Allocation { amount: usize },
    /// The source-preserving planner and emitter disagreed.
    Projection,
}

impl RewriteError {
    /// Return a typed rewrite resource failure, if present.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<RewriteLimit> {
        match self {
            Self::Limit(limit) => Some(*limit),
            _ => None,
        }
    }

    /// Return the wrapped source decode error, if present.
    #[must_use]
    pub const fn decode_error(&self) -> Option<&DecodeError> {
        match self {
            Self::Decode(error) => Some(error),
            _ => None,
        }
    }

    /// Return a failed candidate allocation size, if present.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self {
            Self::Allocation { amount } => Some(*amount),
            _ => None,
        }
    }

    /// Whether the requested shape differs from the source shape.
    #[must_use]
    pub const fn is_shape_mismatch(&self) -> bool {
        matches!(self, Self::Shape { .. })
    }

    /// Whether the request contains a non-finite numeric value.
    #[must_use]
    pub const fn is_non_finite_numeric(&self) -> bool {
        matches!(self, Self::NonFiniteNumeric { .. })
    }

    const fn projection() -> Self {
        Self::Projection
    }
}

impl fmt::Display for RewriteError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Decode(error) => error.fmt(formatter),
            Self::Limit(RewriteLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "chart-data rewrite input has {observed} bytes; maximum is {maximum}"
            ),
            Self::Limit(RewriteLimit::Fields { observed, maximum }) => write!(
                formatter,
                "chart-data rewrite visits {observed} fields; maximum is {maximum}"
            ),
            Self::Limit(RewriteLimit::Work { observed, maximum }) => write!(
                formatter,
                "chart-data rewrite requires {observed} work bytes; maximum is {maximum}"
            ),
            Self::Limit(RewriteLimit::Output { observed, maximum }) => write!(
                formatter,
                "chart-data rewrite output has {observed} bytes; maximum is {maximum}"
            ),
            Self::Limit(RewriteLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "chart-data rewrite nesting {observed} exceeds maximum {maximum}"
            ),
            Self::Limit(RewriteLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "chart-data rewrite requires {observed} allocations; maximum is {maximum}"
            ),
            Self::Limit(RewriteLimit::Retained { observed, maximum }) => write!(
                formatter,
                "chart-data rewrite retains {observed} bytes; maximum is {maximum}"
            ),
            Self::Limit(RewriteLimit::Scratch { observed, maximum }) => write!(
                formatter,
                "chart-data rewrite requires {observed} scratch bytes; maximum is {maximum}"
            ),
            Self::Shape {
                expected_rows,
                actual_rows,
                expected_columns,
                actual_columns,
            } => write!(
                formatter,
                "chart-data rewrite shape is {actual_rows}x{actual_columns}; expected {expected_rows}x{expected_columns}"
            ),
            Self::NonFiniteNumeric { row, column } => {
                write!(
                    formatter,
                    "chart-data rewrite cell ({row}, {column}) is not finite"
                )
            },
            Self::Allocation { amount } => write!(
                formatter,
                "cannot allocate chart-data rewrite output for {amount} bytes"
            ),
            Self::Projection => {
                formatter.write_str("chart-data rewrite source-preserving projection disagreed")
            },
        }
    }
}

impl Error for RewriteError {
    fn source(&self) -> Option<&(dyn Error + 'static)> {
        match self {
            Self::Decode(error) => Some(error),
            _ => None,
        }
    }
}

impl From<DecodeError> for RewriteError {
    fn from(error: DecodeError) -> Self {
        Self::Decode(error)
    }
}

/// Candidate bytes and complete execution accounting.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RewriteOutput {
    output: Vec<u8>,
    report: RewriteReport,
}

impl RewriteOutput {
    /// Borrow candidate bytes.
    #[must_use]
    pub fn output(&self) -> &[u8] {
        &self.output
    }

    /// Alias for [`Self::output`].
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        self.output()
    }

    /// Return candidate bytes, consuming this output.
    #[must_use]
    pub fn into_output(self) -> Vec<u8> {
        self.output
    }

    /// Alias for [`Self::into_output`].
    #[must_use]
    pub fn into_bytes(self) -> Vec<u8> {
        self.into_output()
    }

    /// Return complete execution accounting.
    #[must_use]
    pub const fn report(&self) -> RewriteReport {
        self.report
    }
}

/// Complete accounting for one prepared rewrite execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
    changed: bool,
}

impl RewriteReport {
    /// Source payload bytes.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Candidate payload bytes.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Aggregate field visits.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate work bytes.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nested message depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Logical candidate allocations.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source plus candidate bytes retained together.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Candidate staging bytes.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether at least one numeric field changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// A rewrite prepared without allocating candidate output.
#[derive(Clone, Copy)]
pub struct PreparedChartDataRewrite<'source, 'request> {
    source: &'source [u8],
    values: &'request [Vec<Option<f64>>],
    options: DecodeOptions,
    source_report: DecodeReport,
    requirements: RewriteExecutionRequirements,
    changed: bool,
    request_work: usize,
    emitter_fields: usize,
    emitter_work: usize,
    candidate_fields: usize,
    candidate_work: usize,
}

impl fmt::Debug for PreparedChartDataRewrite<'_, '_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("PreparedChartDataRewrite")
            .field("source_bytes", &self.source.len())
            .field("rows", &self.values.len())
            .field("changed", &self.changed)
            .field("requirements", &self.requirements)
            .finish()
    }
}

impl PreparedChartDataRewrite<'_, '_> {
    /// Return source-only decode accounting.
    #[must_use]
    pub const fn prepare_report(self) -> DecodeReport {
        self.source_report
    }

    /// Return exact aggregate transaction requirements.
    ///
    /// These requirements include the source decode returned by
    /// [`Self::prepare_report`], request validation, both source-preserving
    /// planning/emission passes, candidate readback, and the output buffer.
    /// A package ledger that has already charged `prepare_report` should
    /// charge only the remaining axes from this value.
    #[must_use]
    pub const fn execution_requirements(self) -> RewriteExecutionRequirements {
        self.requirements
    }

    /// Allocate and validate the candidate after checking all caller limits.
    pub fn execute(self, limits: RewriteExecutionLimits) -> Result<RewriteOutput, RewriteError> {
        check_execution_limits(self.requirements, limits)?;
        let mut output = reserve_output(self.requirements.output_bytes)?;

        if !self.changed {
            output.extend_from_slice(self.source);
        } else {
            let mut sink = VecSink { output };
            let mut account = Account::new(limits.fields, limits.work_bytes);
            let planned = plan_root(self.source, self.values, &mut account)?;
            if planned.output_len != self.requirements.output_bytes {
                return Err(RewriteError::projection());
            }
            emit_root(self.source, self.values, &mut sink, &mut account)?;
            output = sink.output;
            if output.len() != self.requirements.output_bytes
                || account.fields != self.emitter_fields
                || account.work != self.emitter_work
            {
                return Err(RewriteError::projection());
            }

            let readback_options = self
                .options
                .with_max_input_bytes(output.len().max(self.options.max_input_bytes()))
                .with_max_fields(self.candidate_fields.max(self.options.max_fields()))
                .with_max_work_bytes(self.candidate_work.max(self.options.max_work_bytes()));
            let (snapshot, report) = decode_modern_with_report(&output, &readback_options)?;
            let (matches, request_work) = snapshot_matches_request(snapshot, self.values);
            if report.fields() != self.candidate_fields
                || report.work_bytes() != self.candidate_work
                || request_work != self.request_work
                || !matches
            {
                return Err(RewriteError::projection());
            }
        }

        Ok(RewriteOutput {
            output,
            report: RewriteReport {
                input_bytes: self.source.len(),
                output_bytes: self.requirements.output_bytes,
                fields: self.requirements.fields,
                work_bytes: self.requirements.work_bytes,
                max_depth: self.requirements.max_depth,
                allocations: self.requirements.allocations,
                retained_bytes: self.requirements.retained_bytes,
                scratch_bytes: self.requirements.scratch_bytes,
                changed: self.changed,
            },
        })
    }
}

/// Prepare a same-shape, source-preserving numeric grid rewrite.
pub fn prepare_chart_data_rewrite<'source, 'request>(
    source: &'source [u8],
    values: &'request [Vec<Option<f64>>],
    options: DecodeOptions,
) -> Result<PreparedChartDataRewrite<'source, 'request>, RewriteError> {
    check_option_limits(options)?;
    let (snapshot, source_report) = decode_modern_with_report(source, &options)?;
    let (changed, request_cell_work) =
        validate_request(snapshot, values, options.max_work_bytes())?;
    let request_work = snapshot
        .grid_source()
        .len()
        .checked_add(request_cell_work)
        .ok_or(RewriteError::Limit(RewriteLimit::Work {
            observed: usize::MAX,
            maximum: options.max_work_bytes(),
        }))?;

    if !changed {
        let retained_bytes =
            source
                .len()
                .checked_mul(2)
                .ok_or(RewriteError::Limit(RewriteLimit::Retained {
                    observed: usize::MAX,
                    maximum: options.max_retained_bytes(),
                }))?;
        let requirements = RewriteExecutionRequirements {
            output_bytes: source.len(),
            fields: source_report.fields(),
            work_bytes: source_report
                .work_bytes()
                .checked_add(request_work)
                .and_then(|value| value.checked_add(source.len()))
                .ok_or(RewriteError::Limit(RewriteLimit::Work {
                    observed: usize::MAX,
                    maximum: options.max_work_bytes(),
                }))?,
            max_depth: source_report.max_depth(),
            allocations: usize::from(!source.is_empty()),
            retained_bytes,
            scratch_bytes: source.len(),
        };
        check_option_execution_limits(requirements, options)?;
        return Ok(PreparedChartDataRewrite {
            source,
            values,
            options,
            source_report,
            requirements,
            changed: false,
            request_work,
            emitter_fields: 0,
            emitter_work: 0,
            candidate_fields: source_report.fields(),
            candidate_work: source_report.work_bytes(),
        });
    }

    // Planning is source-only. It derives every nested candidate size and
    // readback work cost before any Vec is reserved.
    let account_fields = options.max_fields().saturating_sub(source_report.fields());
    let account_work = options
        .max_work_bytes()
        .saturating_sub(source_report.work_bytes())
        .saturating_sub(request_work);
    let mut account = Account::new(account_fields, account_work);
    let plan = plan_root(source, values, &mut account)?;
    let candidate_fields = source_report
        .fields()
        .checked_add(plan.added_fields)
        .and_then(|value| value.checked_sub(plan.removed_fields))
        .ok_or(RewriteError::Limit(RewriteLimit::Fields {
            observed: usize::MAX,
            maximum: options.max_fields(),
        }))?;
    let candidate_work = candidate_work(&plan)?;

    // This second source walk is the exact emitter operation that execute()
    // repeats. A measure sink gives its length without allocating candidate
    // bytes and keeps the source/request lifetime split intact.
    let mut sink = MeasureSink::default();
    emit_root(source, values, &mut sink, &mut account)?;
    if sink.len != plan.output_len {
        return Err(RewriteError::projection());
    }
    let emitter_fields = account.fields;
    let emitter_work = account.work;
    let retained_bytes = source
        .len()
        .checked_add(plan.output_len)
        .ok_or(RewriteError::Limit(RewriteLimit::Retained {
            observed: usize::MAX,
            maximum: options.max_retained_bytes(),
        }))?;
    let requirements = RewriteExecutionRequirements {
        output_bytes: plan.output_len,
        fields: source_report
            .fields()
            .checked_add(emitter_fields.checked_mul(2).ok_or(RewriteError::Limit(
                RewriteLimit::Fields {
                    observed: usize::MAX,
                    maximum: options.max_fields(),
                },
            ))?)
            .and_then(|value| value.checked_add(candidate_fields))
            .ok_or(RewriteError::Limit(RewriteLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields(),
            }))?,
        work_bytes: source_report
            .work_bytes()
            .checked_add(request_work)
            .and_then(|value| value.checked_add(emitter_work.checked_mul(2)?))
            .and_then(|value| value.checked_add(candidate_work))
            .and_then(|value| value.checked_add(plan.grid_len.checked_add(request_cell_work)?))
            .ok_or(RewriteError::Limit(RewriteLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes(),
            }))?,
        max_depth: source_report.max_depth().max(plan.max_depth),
        allocations: usize::from(plan.output_len != 0),
        retained_bytes,
        scratch_bytes: plan.output_len,
    };
    check_option_execution_limits(requirements, options)?;

    Ok(PreparedChartDataRewrite {
        source,
        values,
        options,
        source_report,
        requirements,
        changed: true,
        request_work: request_cell_work,
        emitter_fields,
        emitter_work,
        candidate_fields,
        candidate_work,
    })
}

fn validate_request(
    snapshot: ChartDataSnapshot<'_>,
    values: &[Vec<Option<f64>>],
    maximum_work: usize,
) -> Result<(bool, usize), RewriteError> {
    let expected_rows = snapshot.row_count();
    let expected_columns = snapshot.column_count();
    if values.len() != expected_rows {
        return Err(RewriteError::Shape {
            expected_rows,
            actual_rows: values.len(),
            expected_columns,
            actual_columns: values.first().map_or(0, Vec::len),
        });
    }
    let mut request_work = 0usize;
    for values in values {
        if values.len() != expected_columns {
            return Err(RewriteError::Shape {
                expected_rows,
                actual_rows: expected_rows,
                expected_columns,
                actual_columns: values.len(),
            });
        }
        request_work = request_work
            .checked_add(values.len())
            .and_then(|value| value.checked_add(values.len().checked_mul(8)?))
            .ok_or(RewriteError::Limit(RewriteLimit::Work {
                observed: usize::MAX,
                maximum: maximum_work,
            }))?;
    }
    let source_work = snapshot
        .grid_source()
        .len()
        .checked_add(request_work)
        .ok_or(RewriteError::Limit(RewriteLimit::Work {
            observed: usize::MAX,
            maximum: maximum_work,
        }))?;
    if source_work > maximum_work {
        return Err(RewriteError::Limit(RewriteLimit::Work {
            observed: source_work,
            maximum: maximum_work,
        }));
    }
    let mut changed = false;
    for (row, (source_row, requested)) in snapshot.rows().iter().zip(values).enumerate() {
        for (column, (current, requested)) in source_row.values().zip(requested).enumerate() {
            if requested.is_some_and(|value| !value.is_finite()) {
                return Err(RewriteError::NonFiniteNumeric { row, column });
            }
            changed |= !same_float(current, *requested);
        }
    }
    Ok((changed, request_work))
}

fn snapshot_matches_request(
    snapshot: ChartDataSnapshot<'_>,
    values: &[Vec<Option<f64>>],
) -> (bool, usize) {
    let mut request_work = 0usize;
    let mut matches = true;
    for (source_row, requested) in snapshot.rows().iter().zip(values) {
        request_work = request_work
            .saturating_add(requested.len())
            .saturating_add(requested.len().saturating_mul(8));
        for (current, requested) in source_row.values().zip(requested) {
            matches &= same_float(current, *requested);
        }
    }
    (matches, request_work)
}

fn check_option_limits(options: DecodeOptions) -> Result<(), RewriteError> {
    if options.max_depth() == 0 || options.max_depth() > MAX_RECURSION_LIMIT {
        return Err(RewriteError::Limit(RewriteLimit::Nesting {
            observed: options.max_depth(),
            maximum: MAX_RECURSION_LIMIT,
        }));
    }
    Ok(())
}

fn check_option_execution_limits(
    requirements: RewriteExecutionRequirements,
    options: DecodeOptions,
) -> Result<(), RewriteError> {
    if requirements.output_bytes > options.max_output_bytes() {
        return Err(RewriteError::Limit(RewriteLimit::Output {
            observed: requirements.output_bytes,
            maximum: options.max_output_bytes(),
        }));
    }
    if requirements.fields > options.max_fields() {
        return Err(RewriteError::Limit(RewriteLimit::Fields {
            observed: requirements.fields,
            maximum: options.max_fields(),
        }));
    }
    if requirements.work_bytes > options.max_work_bytes() {
        return Err(RewriteError::Limit(RewriteLimit::Work {
            observed: requirements.work_bytes,
            maximum: options.max_work_bytes(),
        }));
    }
    if requirements.max_depth > options.max_depth() {
        return Err(RewriteError::Limit(RewriteLimit::Nesting {
            observed: requirements.max_depth,
            maximum: options.max_depth(),
        }));
    }
    if requirements.allocations > options.max_allocations() {
        return Err(RewriteError::Limit(RewriteLimit::Allocations {
            observed: requirements.allocations,
            maximum: options.max_allocations(),
        }));
    }
    if requirements.retained_bytes > options.max_retained_bytes() {
        return Err(RewriteError::Limit(RewriteLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: options.max_retained_bytes(),
        }));
    }
    if requirements.scratch_bytes > options.max_scratch_bytes() {
        return Err(RewriteError::Limit(RewriteLimit::Scratch {
            observed: requirements.scratch_bytes,
            maximum: options.max_scratch_bytes(),
        }));
    }
    Ok(())
}

fn check_execution_limits(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), RewriteError> {
    if requirements.output_bytes > limits.output_bytes {
        return Err(RewriteError::Limit(RewriteLimit::Output {
            observed: requirements.output_bytes,
            maximum: limits.output_bytes,
        }));
    }
    if requirements.fields > limits.fields {
        return Err(RewriteError::Limit(RewriteLimit::Fields {
            observed: requirements.fields,
            maximum: limits.fields,
        }));
    }
    if requirements.work_bytes > limits.work_bytes {
        return Err(RewriteError::Limit(RewriteLimit::Work {
            observed: requirements.work_bytes,
            maximum: limits.work_bytes,
        }));
    }
    if requirements.max_depth > limits.max_depth {
        return Err(RewriteError::Limit(RewriteLimit::Nesting {
            observed: requirements.max_depth,
            maximum: limits.max_depth,
        }));
    }
    if requirements.allocations > limits.allocations {
        return Err(RewriteError::Limit(RewriteLimit::Allocations {
            observed: requirements.allocations,
            maximum: limits.allocations,
        }));
    }
    if requirements.retained_bytes > limits.retained_bytes {
        return Err(RewriteError::Limit(RewriteLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: limits.retained_bytes,
        }));
    }
    if requirements.scratch_bytes > limits.scratch_bytes {
        return Err(RewriteError::Limit(RewriteLimit::Scratch {
            observed: requirements.scratch_bytes,
            maximum: limits.scratch_bytes,
        }));
    }
    Ok(())
}

fn reserve_output(amount: usize) -> Result<Vec<u8>, RewriteError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_| RewriteError::Allocation { amount })?;
    Ok(output)
}
