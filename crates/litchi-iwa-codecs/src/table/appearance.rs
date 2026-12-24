//! Strict, generated-free table-appearance wire ownership.
//!
//! The Numbers table appearance route touches three small protobuf envelopes:
//! `TST.TableModelArchive.table_style`, `TST.TableStyleArchive` (including
//! its `TSS.StyleArchive` parent edge and `TST.TableStylePropertiesArchive`),
//! and `TSS.StylesheetArchive`.  This module deliberately projects only the
//! scalar facts needed by a package owner.  Every rewrite copies untouched
//! source fields verbatim, including unknown groups and overlong unknown
//! scalar values.  Known selected fields use canonical keys, lengths, and
//! scalar encodings.
//!
//! Object/archive lookup, UUIDs, metadata, and package publication stay above
//! this codec.  No generated schema type crosses this boundary.

use core::fmt;

mod rewrite;
pub use rewrite::{
    PreparedRewrite, PreparedStylesheetAppend, PreparedTableModelStyleRewrite, RewriteReport,
    StylesheetStyleAppend, TableStyleVariationPayload, TableStyleVariationWrite,
    append_stylesheet_style, canonical_table_style_variation, prepare_stylesheet_append,
    prepare_table_model_style_rewrite, rewrite_table_model_style,
};
#[cfg(test)]
use rewrite::{
    bool_field, canonical_properties, children_entry, length_field, reference_payload, varint_field,
};
use rewrite::{encoded_varint_len, hash_identifier};

mod style;
use style::scan_model;
pub use style::{
    decode_table_model, decode_table_model_with_report, decode_table_style,
    decode_table_style_network, decode_table_style_network_with_report, decode_table_style_preset,
    decode_table_style_preset_with_report, decode_table_style_with_report,
    resolve_table_style_appearance,
};

mod stylesheet;
pub use stylesheet::{decode_stylesheet, decode_stylesheet_with_report};
use stylesheet::{parse_children_entry, scan_stylesheet};

mod wire;
use wire::{
    Budget, canonical_bool, canonical_value, ensure_input, parse_field,
    parse_model_style_reference, parse_reference, scan_fields,
};

const MODEL_STYLE_FIELD: u32 = 3;
const MODEL_STYLE_PRESET_FIELD: u32 = 48;
const MODEL_STYLE_REFERENCE_FIELD: u32 = 1;

const STYLE_SUPER_FIELD: u32 = 1;
const STYLE_NAME_FIELD: u32 = 1;
const STYLE_IDENTIFIER_FIELD: u32 = 2;
const STYLE_PARENT_FIELD: u32 = 3;
const STYLE_VARIATION_FIELD: u32 = 4;
const STYLE_STYLESHEET_FIELD: u32 = 5;
const STYLE_OVERRIDE_COUNT_FIELD: u32 = 10;
const STYLE_PROPERTIES_FIELD: u32 = 11;

const STYLE_PRESET_INDEX_FIELD: u32 = 1;
const STYLE_PRESET_IMAGE_FIELD: u32 = 2;
const STYLE_PRESET_NETWORK_FIELD: u32 = 3;

const STYLE_NETWORK_BODY_TEXT_FIELD: u32 = 1;
const STYLE_NETWORK_HEADER_ROW_TEXT_FIELD: u32 = 2;
const STYLE_NETWORK_HEADER_COLUMN_TEXT_FIELD: u32 = 3;
const STYLE_NETWORK_FOOTER_ROW_TEXT_FIELD: u32 = 4;
const STYLE_NETWORK_BODY_CELL_FIELD: u32 = 5;
const STYLE_NETWORK_HEADER_ROW_FIELD: u32 = 6;
const STYLE_NETWORK_HEADER_COLUMN_FIELD: u32 = 7;
const STYLE_NETWORK_FOOTER_ROW_FIELD: u32 = 8;
const STYLE_NETWORK_TABLE_STYLE_FIELD: u32 = 9;
const STYLE_NETWORK_TABLE_NAME_FIELD: u32 = 10;
const STYLE_NETWORK_TABLE_NAME_SHAPE_FIELD: u32 = 11;
const STYLE_NETWORK_PRESET_ID_FIELD: u32 = 12;
const STYLE_NETWORK_CATEGORY_LEVEL_1_TEXT_FIELD: u32 = 13;
const STYLE_NETWORK_CATEGORY_LEVEL_5_TEXT_FIELD: u32 = 17;
const STYLE_NETWORK_CATEGORY_LEVEL_1_STYLE_FIELD: u32 = 18;
const STYLE_NETWORK_CATEGORY_LEVEL_5_STYLE_FIELD: u32 = 22;
const STYLE_NETWORK_LABEL_LEVEL_1_TEXT_FIELD: u32 = 23;
const STYLE_NETWORK_LABEL_LEVEL_5_TEXT_FIELD: u32 = 27;
const STYLE_NETWORK_LABEL_LEVEL_1_STYLE_FIELD: u32 = 28;
const STYLE_NETWORK_LABEL_LEVEL_5_STYLE_FIELD: u32 = 32;
const STYLE_NETWORK_PIVOT_BODY_SUMMARY_ROW_FIELD: u32 = 33;
const STYLE_NETWORK_PIVOT_BODY_SUMMARY_COLUMN_FIELD: u32 = 34;
const STYLE_NETWORK_PIVOT_HEADER_COLUMN_SUMMARY_FIELD: u32 = 35;

const PROPERTIES_BANDED_ROWS_FIELD: u32 = 1;
const PROPERTIES_AUTO_RESIZE_FIELD: u32 = 22;
const PROPERTIES_BODY_HORIZONTAL_FIELD: u32 = 33;
const PROPERTIES_BODY_VERTICAL_FIELD: u32 = 34;
const PROPERTIES_LEGACY_HEADER_ROW_FIELD: u32 = 35;
const PROPERTIES_LEGACY_HEADER_COLUMN_FIELD: u32 = 36;
const PROPERTIES_LEGACY_FOOTER_ROW_FIELD: u32 = 37;
const PROPERTIES_HEADER_COLUMN_FIELD: u32 = 42;
const PROPERTIES_HEADER_ROW_FIELD: u32 = 43;
const PROPERTIES_FOOTER_ROW_FIELD: u32 = 44;

const SHEET_STYLES_FIELD: u32 = 1;
const SHEET_IDENTIFIED_STYLES_FIELD: u32 = 2;
const SHEET_PARENT_FIELD: u32 = 3;
const SHEET_CHILDREN_FIELD: u32 = 5;
const SHEET_VERSIONED_FIRST_FIELD: u32 = 7;
const SHEET_VERSIONED_LAST_FIELD: u32 = 22;
const IDENTIFIED_IDENTIFIER_FIELD: u32 = 1;
const IDENTIFIED_STYLE_FIELD: u32 = 2;
const CHILDREN_PARENT_FIELD: u32 = 1;
const CHILDREN_STYLE_FIELD: u32 = 2;
const VERSIONED_STYLES_FIELD: u32 = 1;
const VERSIONED_IDENTIFIED_STYLES_FIELD: u32 = 2;
const VERSIONED_CHILDREN_FIELD: u32 = 3;

const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MAX_DEFAULT_RECURSION: u32 = 64;
// Registry facts are kept in fixed stack storage so prepare never allocates.
// Native Numbers stylesheets routinely contain more than 256 registered
// styles, so the codec admits a bounded producer-sized registry while callers
// may still choose any lower `max_styles` ceiling.
const MAX_REGISTRY_FACTS: usize = 1_024;

/// Finite limits for one source decode or prepared rewrite.
///
/// The retained and scratch ceilings are logical operation-accounting axes.
/// Borrowed decode snapshots report zero retained bytes; owned variation and
/// prepared rewrite outputs report their conservative candidate envelopes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_styles: usize,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Construct a finite byte/field/work/nesting/style policy.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_styles: usize,
    ) -> Self {
        Self {
            max_input_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_styles,
            max_allocations: 64,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: usize::MAX,
        }
    }

    /// Build a conservative finite policy for one caller-owned payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(2).max(1),
            bytes.saturating_mul(8).max(1),
            bytes.saturating_mul(16).max(1),
            16,
            bytes.max(1),
        )
    }

    #[must_use]
    pub const fn with_max_output_bytes(mut self, value: usize) -> Self {
        self.max_output_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_max_input_bytes(mut self, value: usize) -> Self {
        self.max_input_bytes = value;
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
    pub const fn with_max_styles(mut self, value: usize) -> Self {
        self.max_styles = value;
        self
    }

    #[must_use]
    pub const fn with_max_allocations(mut self, value: usize) -> Self {
        self.max_allocations = value;
        self
    }

    /// Replace the logical retained-candidate ceiling used by rewrites.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, value: usize) -> Self {
        self.max_retained_bytes = value;
        self
    }

    /// Replace the logical scratch-byte ceiling used by rewrites.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, value: usize) -> Self {
        self.max_scratch_bytes = value;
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
    pub const fn max_styles(self) -> usize {
        self.max_styles
    }

    #[must_use]
    pub const fn max_allocations(self) -> usize {
        self.max_allocations
    }

    /// Return the logical retained-candidate ceiling used by rewrites.
    #[must_use]
    pub const fn max_retained_bytes(self) -> usize {
        self.max_retained_bytes
    }

    /// Return the logical scratch-byte ceiling used by rewrites.
    #[must_use]
    pub const fn max_scratch_bytes(self) -> usize {
        self.max_scratch_bytes
    }
}

/// Alias retained for package callers that use rewrite-specific terminology.
pub type RewriteOptions = DecodeOptions;

/// Typed finite failure from strict appearance parsing or rewriting.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Source bytes exceeded the input ceiling.
    InputBytes { observed: usize, maximum: usize },
    /// Candidate bytes exceeded the output ceiling.
    OutputBytes { observed: usize, maximum: usize },
    /// Strict field visits exceeded the aggregate ceiling.
    Fields { observed: usize, maximum: usize },
    /// Traversal/assembly work exceeded the aggregate ceiling.
    WorkBytes { observed: usize, maximum: usize },
    /// Protobuf/group nesting exceeded the configured ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Style registry entries exceeded the configured ceiling.
    Styles { observed: usize, maximum: usize },
    /// Output allocation count exceeded the configured ceiling.
    Allocations { observed: usize, maximum: usize },
    /// Candidate/source bytes retained by a prepared rewrite exceeded its
    /// configured logical ceiling.
    RetainedBytes { observed: usize, maximum: usize },
    /// Temporary rewrite scratch exceeded its configured logical ceiling.
    ScratchBytes { observed: usize, maximum: usize },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ErrorKind {
    Invalid(&'static str),
    Limit(DecodeLimit),
    Allocation { requested: usize },
}

/// Strict appearance codec failure. Diagnostics contain schema labels only;
/// source bytes and authored identifiers are never formatted.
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

    const fn allocation(requested: usize) -> Self {
        Self {
            kind: ErrorKind::Allocation { requested },
        }
    }

    /// Return the typed finite resource failure, if applicable.
    #[must_use]
    pub const fn resource_limit(self) -> Option<DecodeLimit> {
        match self.kind {
            ErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return an output allocation request refused by the codec.
    #[must_use]
    pub const fn allocation_requested(self) -> Option<usize> {
        match self.kind {
            ErrorKind::Allocation { requested } => Some(requested),
            _ => None,
        }
    }

    /// Whether the failure is a malformed/semantically invalid source.
    #[must_use]
    pub const fn is_invalid(self) -> bool {
        matches!(self.kind, ErrorKind::Invalid(_))
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.kind {
            ErrorKind::Invalid(reason) => {
                write!(formatter, "invalid table appearance wire: {reason}")
            },
            ErrorKind::Limit(DecodeLimit::InputBytes { observed, maximum }) => write!(
                formatter,
                "table appearance input is {observed} bytes; maximum is {maximum}"
            ),
            ErrorKind::Limit(DecodeLimit::OutputBytes { observed, maximum }) => write!(
                formatter,
                "table appearance output is {observed} bytes; maximum is {maximum}"
            ),
            ErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "table appearance visited {observed} fields; maximum is {maximum}"
            ),
            ErrorKind::Limit(DecodeLimit::WorkBytes { observed, maximum }) => write!(
                formatter,
                "table appearance requires {observed} work bytes; maximum is {maximum}"
            ),
            ErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "table appearance nesting is {observed}; maximum is {maximum}"
            ),
            ErrorKind::Limit(DecodeLimit::Styles { observed, maximum }) => write!(
                formatter,
                "table appearance registry has {observed} styles; maximum is {maximum}"
            ),
            ErrorKind::Limit(DecodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "table appearance requested {observed} allocations; maximum is {maximum}"
            ),
            ErrorKind::Limit(DecodeLimit::RetainedBytes { observed, maximum }) => write!(
                formatter,
                "table appearance retains {observed} bytes; maximum is {maximum}"
            ),
            ErrorKind::Limit(DecodeLimit::ScratchBytes { observed, maximum }) => write!(
                formatter,
                "table appearance requires {observed} scratch bytes; maximum is {maximum}"
            ),
            ErrorKind::Allocation { requested } => {
                write!(
                    formatter,
                    "table appearance output allocation of {requested} bytes failed"
                )
            },
        }
    }
}

impl std::error::Error for DecodeError {}

/// Aggregate strict consumption for a decode or rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DecodeReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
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
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Logical bytes retained by an owned rewrite result.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Logical temporary bytes required by a rewrite.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Limits used by a prepared plan's output phase.
///
/// Retained and scratch limits are kept separate from output bytes so package
/// owners can replay one aggregate transaction budget across codec stages.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionLimits {
    pub max_input_bytes: usize,
    pub max_output_bytes: usize,
    pub max_fields: usize,
    pub max_work_bytes: usize,
    pub max_depth: u32,
    pub max_allocations: usize,
    pub max_retained_bytes: usize,
    pub max_scratch_bytes: usize,
}

impl RewriteExecutionLimits {
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_depth: u32,
        max_allocations: usize,
    ) -> Self {
        Self {
            max_input_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            max_depth,
            max_allocations,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: usize::MAX,
        }
    }

    #[must_use]
    pub const fn exact(report: DecodeReport) -> Self {
        Self::new(
            report.input_bytes,
            report.output_bytes,
            report.fields,
            report.work_bytes,
            report.max_depth,
            report.allocations,
        )
        .with_retained_bytes(report.retained_bytes)
        .with_scratch_bytes(report.scratch_bytes)
    }

    #[must_use]
    pub const fn with_retained_bytes(mut self, value: usize) -> Self {
        self.max_retained_bytes = value;
        self
    }

    #[must_use]
    pub const fn with_scratch_bytes(mut self, value: usize) -> Self {
        self.max_scratch_bytes = value;
        self
    }
}

/// Exact preflight requirements. No candidate output allocation occurs while
/// computing this value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteExecutionRequirements {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl RewriteExecutionRequirements {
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
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Logical bytes retained by the executed candidate.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Logical temporary bytes required during execution and readback.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
    #[must_use]
    pub const fn exact_limits(self) -> RewriteExecutionLimits {
        RewriteExecutionLimits::new(
            self.input_bytes,
            self.output_bytes,
            self.fields,
            self.work_bytes,
            self.max_depth,
            self.allocations,
        )
        .with_retained_bytes(self.retained_bytes)
        .with_scratch_bytes(self.scratch_bytes)
    }
}

/// Requested direct semantic appearance values. `None` means inherit from a
/// parent style; `Some` means emit a canonical explicit bool in a variation.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct AppearanceOverrides {
    pub row_banding: Option<bool>,
    pub row_sizing: Option<bool>,
    pub body_horizontal: Option<bool>,
    pub body_vertical: Option<bool>,
    pub header_columns_horizontal: Option<bool>,
    pub header_rows_vertical: Option<bool>,
    pub footer_rows_vertical: Option<bool>,
}

/// Effective appearance after style-parent inheritance.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AppearanceSnapshot {
    pub row_banding: bool,
    pub row_sizing: bool,
    pub body_horizontal: bool,
    pub body_vertical: bool,
    pub header_columns_horizontal: bool,
    pub header_rows_vertical: bool,
    pub footer_rows_vertical: bool,
}

impl Default for AppearanceSnapshot {
    fn default() -> Self {
        Self {
            row_banding: false,
            row_sizing: false,
            body_horizontal: true,
            body_vertical: true,
            header_columns_horizontal: true,
            header_rows_vertical: true,
            footer_rows_vertical: true,
        }
    }
}

/// Borrowed TableModel style-edge projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableModelSnapshot<'source> {
    source: &'source [u8],
    style_identifier: u64,
    style_preset_identifier: Option<u64>,
}

impl<'source> TableModelSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }
    #[must_use]
    pub const fn style_identifier(self) -> u64 {
        self.style_identifier
    }
    #[must_use]
    pub const fn style_preset_identifier(self) -> Option<u64> {
        self.style_preset_identifier
    }
}

/// Borrowed `TST.TableStylePresetArchive` projection.
///
/// The preset index and image edge are validated as part of the strict wire
/// pass, but only the optional style-network edge is needed by package
/// appearance discovery. The source remains byte-authoritative.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableStylePresetSnapshot<'source> {
    source: &'source [u8],
    style_network_identifier: Option<u64>,
}

impl<'source> TableStylePresetSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    #[must_use]
    pub const fn style_network_identifier(self) -> Option<u64> {
        self.style_network_identifier
    }
}

/// Borrowed `TST.TableStyleNetworkArchive` projection.
///
/// All required and optional style edges are validated, while the required
/// table-style edge is the only fact consumed by the appearance owner.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableStyleNetworkSnapshot<'source> {
    source: &'source [u8],
    table_style_identifier: u64,
}

impl<'source> TableStyleNetworkSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    #[must_use]
    pub const fn table_style_identifier(self) -> u64 {
        self.table_style_identifier
    }
}

/// Borrowed TableStyle parent/stylesheet and direct-override projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableStyleSnapshot<'source> {
    source: &'source [u8],
    style_identifier: Option<&'source str>,
    parent_identifier: Option<u64>,
    stylesheet_identifier: Option<u64>,
    is_variation: bool,
    overrides: AppearanceOverrides,
}

impl<'source> TableStyleSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }
    #[must_use]
    pub const fn style_identifier(self) -> Option<&'source str> {
        self.style_identifier
    }
    #[must_use]
    pub const fn parent_identifier(self) -> Option<u64> {
        self.parent_identifier
    }
    #[must_use]
    pub const fn stylesheet_identifier(self) -> Option<u64> {
        self.stylesheet_identifier
    }
    #[must_use]
    pub const fn is_variation(self) -> bool {
        self.is_variation
    }
    #[must_use]
    pub const fn overrides(self) -> AppearanceOverrides {
        self.overrides
    }
}

/// A style node used by the allocation-free inheritance resolver.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableStyleNode<'source> {
    identifier: u64,
    style: TableStyleSnapshot<'source>,
}

impl<'source> TableStyleNode<'source> {
    #[must_use]
    pub const fn new(identifier: u64, style: TableStyleSnapshot<'source>) -> Self {
        Self { identifier, style }
    }
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }
    #[must_use]
    pub const fn style(self) -> TableStyleSnapshot<'source> {
        self.style
    }
}

/// Borrowed stylesheet registry facts.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct StylesheetSnapshot<'source> {
    source: &'source [u8],
    style_count: usize,
    parent_identifier: Option<u64>,
}

impl<'source> StylesheetSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }
    #[must_use]
    pub const fn style_count(self) -> usize {
        self.style_count
    }
    #[must_use]
    pub const fn parent_identifier(self) -> Option<u64> {
        self.parent_identifier
    }
}

#[cfg(test)]
mod tests;
