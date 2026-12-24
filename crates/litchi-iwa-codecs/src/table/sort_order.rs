//! Strict, source-preserving ownership of `TST.TableModelArchive.sort_order`.
//!
//! The package owner resolves the table/model graph.  This module owns only
//! the field-44 wire projection: required sort scope, repeated index/direction
//! rules, canonicality, and an exact prepared rewrite.  Field 45 and every
//! other model field remain opaque source bytes.  Unknown scalar encodings and
//! balanced unknown groups are retained verbatim. `unknown overlong` scalar
//! encodings are accepted and copied without normalization.

use core::{fmt, mem::size_of};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod rewrite;
#[cfg(test)]
use rewrite::encode_varint;
pub use rewrite::{
    PreparedTableModelSortOrderRewrite, PreparedTableSortOrderRewrite, RewriteExecutionLimits,
    RewriteExecutionRequirements, RewriteOutput, canonical_table_sort_order,
    prepare_table_model_sort_order_rewrite, prepare_table_sort_order_rewrite,
    rewrite_table_model_sort_order, rewrite_table_sort_order,
};

mod read;
use read::{
    ParsedModel, ParsedRule, ParsedSort, collect_constructed_rules, force_buffa, parse_model,
    validate_input, validate_rules,
};

mod wire;
#[cfg(test)]
use wire::reserve_field_spans;
use wire::{Budget, FieldSpan, read_varint_value, scan_fields, varint_len};

const SORT_ORDER_FIELD: u32 = 44;
const SORT_TYPE_FIELD: u32 = 1;
const SORT_RULES_FIELD: u32 = 2;
const SORT_RULE_COLUMN_FIELD: u32 = 1;
const SORT_RULE_DIRECTION_FIELD: u32 = 2;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MAX_RECURSION: u32 = 64;
const MAX_CONSTRUCTED_RULES: usize = 1_024;
// A source can contain a very large length-delimited unknown field but only
// one span. Grow span vectors in small fallible batches so payload size does
// not turn into an eager allocation of span metadata.
const FIELD_SPAN_RESERVE_BATCH: usize = 32;

/// A persisted table-sort scope.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum SortScope {
    /// Sort the complete body table.
    EntireTable,
    /// Sort the row range selected by the caller/UI.
    SelectedRows,
}

impl SortScope {
    #[must_use]
    pub const fn native_value(self) -> i32 {
        match self {
            Self::EntireTable => 0,
            Self::SelectedRows => 1,
        }
    }

    fn from_native(value: i32) -> Result<Self, DecodeError> {
        match value {
            0 => Ok(Self::EntireTable),
            1 => Ok(Self::SelectedRows),
            _ => Err(DecodeError::invalid("sort scope")),
        }
    }
}

/// A persisted column sort direction.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum SortDirection {
    Ascending,
    Descending,
}

impl SortDirection {
    #[must_use]
    pub const fn native_value(self) -> i32 {
        match self {
            Self::Ascending => 0,
            Self::Descending => 1,
        }
    }

    fn from_native(value: i32) -> Result<Self, DecodeError> {
        match value {
            0 => Ok(Self::Ascending),
            1 => Ok(Self::Descending),
            _ => Err(DecodeError::invalid("sort direction")),
        }
    }
}

/// One ordered persisted sort rule.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SortRule {
    column: u32,
    direction: SortDirection,
}

impl SortRule {
    #[must_use]
    pub const fn new(column: u32, direction: SortDirection) -> Self {
        Self { column, direction }
    }

    #[must_use]
    pub const fn column(self) -> u32 {
        self.column
    }

    #[must_use]
    pub const fn direction(self) -> SortDirection {
        self.direction
    }
}

/// Validated non-empty semantic sort order.  An empty native marker decodes
/// to `None`; it is not exposed as an empty semantic value.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SortOrderSnapshot {
    scope: SortScope,
    rules: Vec<SortRule>,
}

impl SortOrderSnapshot {
    /// Construct a semantic order, rejecting empty and duplicate-column rules.
    /// Rule iterators are collected fallibly and are bounded to the codec's
    /// finite semantic rule ceiling.
    pub fn new(
        scope: SortScope,
        rules: impl IntoIterator<Item = SortRule>,
    ) -> Result<Self, DecodeError> {
        let rules = collect_constructed_rules(rules)?;
        validate_rules(scope, &rules, MAX_CONSTRUCTED_RULES, usize::MAX)?;
        Ok(Self { scope, rules })
    }

    #[must_use]
    pub const fn scope(&self) -> SortScope {
        self.scope
    }

    #[must_use]
    pub fn rules(&self) -> &[SortRule] {
        &self.rules
    }
}

/// Finite limits for strict source decoding and preparation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_rules: usize,
    max_columns: usize,
    max_allocations: usize,
}

impl DecodeOptions {
    /// Construct explicit input/output/field/work/nesting/rule/column limits.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_rules: usize,
        max_columns: usize,
    ) -> Self {
        Self {
            max_input_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_rules,
            max_columns,
            max_allocations: 16,
        }
    }

    /// Build a conservative finite policy from one source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(2).max(1),
            bytes.saturating_mul(8).max(1),
            bytes.saturating_mul(32).max(1),
            16,
            bytes.max(1),
            usize::try_from(u32::MAX).unwrap_or(usize::MAX),
        )
        .with_max_allocations(1024)
    }

    #[must_use]
    pub const fn with_max_input_bytes(mut self, value: usize) -> Self {
        self.max_input_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_max_output_bytes(mut self, value: usize) -> Self {
        self.max_output_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_max_fields(mut self, value: usize) -> Self {
        self.max_fields = value;
        self
    }

    #[must_use]
    pub const fn with_max_work_bytes(mut self, value: usize) -> Self {
        self.max_work_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_recursion_limit(mut self, value: u32) -> Self {
        self.recursion_limit = value;
        self
    }

    #[must_use]
    pub const fn with_max_rules(mut self, value: usize) -> Self {
        self.max_rules = value;
        self
    }

    #[must_use]
    pub const fn with_max_columns(mut self, value: usize) -> Self {
        self.max_columns = value;
        self
    }

    #[must_use]
    pub const fn with_max_allocations(mut self, value: usize) -> Self {
        self.max_allocations = value;
        self
    }

    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_input_bytes
    }

    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    #[must_use]
    pub const fn recursion_limit(self) -> u32 {
        self.recursion_limit
    }

    #[must_use]
    pub const fn max_rules(self) -> usize {
        self.max_rules
    }

    #[must_use]
    pub const fn max_columns(self) -> usize {
        self.max_columns
    }

    #[must_use]
    pub const fn max_allocations(self) -> usize {
        self.max_allocations
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_input_bytes)
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_input_bytes))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Alias used by package code that describes a strict rewrite policy.
pub type RewriteOptions = DecodeOptions;

/// Typed strict resource failures.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    InputBytes { observed: usize, maximum: usize },
    OutputBytes { observed: usize, maximum: usize },
    Fields { observed: usize, maximum: usize },
    WorkBytes { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
    Rules { observed: usize, maximum: usize },
    Columns { observed: usize, maximum: usize },
    Allocations { observed: usize, maximum: usize },
    RetainedBytes { observed: usize, maximum: usize },
    ScratchBytes { observed: usize, maximum: usize },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ErrorKind {
    Invalid(&'static str),
    Limit(DecodeLimit),
    Allocation { requested: usize },
    Projection,
}

/// Strict generated-free sort-order failure.  Diagnostics never include IDs
/// or source bytes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeError {
    kind: ErrorKind,
}

impl DecodeError {
    const fn invalid(reason: &'static str) -> Self {
        Self {
            kind: ErrorKind::Invalid(reason),
        }
    }

    const fn limit(limit: DecodeLimit) -> Self {
        Self {
            kind: ErrorKind::Limit(limit),
        }
    }

    const fn projection() -> Self {
        Self {
            kind: ErrorKind::Projection,
        }
    }

    const fn allocation(requested: usize) -> Self {
        Self {
            kind: ErrorKind::Allocation { requested },
        }
    }

    #[must_use]
    pub const fn resource_limit(self) -> Option<DecodeLimit> {
        match self.kind {
            ErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    #[must_use]
    pub const fn allocation_amount(self) -> Option<usize> {
        match self.kind {
            ErrorKind::Allocation { requested } => Some(requested),
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.kind {
            ErrorKind::Invalid(reason) => {
                write!(formatter, "invalid Numbers table sort-order {reason}")
            },
            ErrorKind::Limit(_) => {
                formatter.write_str("Numbers table sort-order resource limit exceeded")
            },
            ErrorKind::Allocation { requested } => {
                write!(
                    formatter,
                    "cannot allocate sort-order candidate for {requested} bytes"
                )
            },
            ErrorKind::Projection => {
                formatter.write_str("sort-order projection verification failed")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

/// Decode/preparation accounting.  Rewrite preparation reports conservative
/// upper bounds for candidate scratch/allocation/work stages; execution
/// replays those bounds before reserving the candidate Vec.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    rules: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeReport {
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }
    #[must_use]
    pub const fn rules(self) -> usize {
        self.rules
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Decode field 44 from a complete `TST.TableModelArchive` payload.
pub fn decode_table_sort_order(
    source: &[u8],
    options: DecodeOptions,
) -> Result<Option<SortOrderSnapshot>, DecodeError> {
    Ok(decode_table_sort_order_with_report(source, options)?.0)
}

/// Decode field 44 and return exact strict traversal accounting.
pub fn decode_table_sort_order_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(Option<SortOrderSnapshot>, DecodeReport), DecodeError> {
    let (semantic, _field_present, report) = decode_table_sort_order_internal(source, options)?;
    Ok((semantic, report))
}

/// Decode field 44 and report whether its outer field was present.
///
/// The semantic snapshot uses `None` for both an absent field and an explicit
/// empty sort marker, so callers that must compare raw/model presence should
/// use this companion result rather than infer presence from the snapshot.
pub fn decode_table_sort_order_with_presence(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(Option<SortOrderSnapshot>, bool), DecodeError> {
    let (semantic, field_present, _report) = decode_table_sort_order_internal(source, options)?;
    Ok((semantic, field_present))
}

fn decode_table_sort_order_internal(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(Option<SortOrderSnapshot>, bool, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(options);
    let model = parse_model(source, options, &mut budget)?;
    let semantic = match model.sort.as_ref() {
        Some(sort) => sort.semantic(&mut budget)?,
        None => None,
    };
    if let Some(sort) = &model.sort {
        force_buffa(&sort.payload, options, sort.scope)?;
    }
    Ok((
        semantic,
        model.sort.is_some(),
        budget.report(source.len(), source.len(), budget.allocations, source.len()),
    ))
}

/// Canonical model-field naming retained for package/boundary ratchets.
pub fn decode_table_model_sort_order(
    source: &[u8],
    options: DecodeOptions,
) -> Result<Option<SortOrderSnapshot>, DecodeError> {
    decode_table_sort_order(source, options)
}

/// Canonical model-field naming retained for package/boundary ratchets.
pub fn decode_table_model_sort_order_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(Option<SortOrderSnapshot>, DecodeReport), DecodeError> {
    decode_table_sort_order_with_report(source, options)
}

/// Canonical model-field naming retained for package/boundary ratchets.
pub fn decode_table_model_sort_order_with_presence(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(Option<SortOrderSnapshot>, bool), DecodeError> {
    decode_table_sort_order_with_presence(source, options)
}

#[cfg(test)]
mod tests;
