//! Strict source-preserving projection of the Pages table hidden-state graph.
//!
//! Pages stores user-hidden rows and columns in a small graph rooted at
//! `TST.TableInfoArchive.hidden_states_uuid` and
//! `TST.TableModelArchive.hidden_states_owner`.  The graph is deliberately
//! handled here instead of through owned messages: a rewrite changes
//! only selected graph fields, while every unrelated field (including unknown
//! fields and groups) is copied byte-for-byte from the caller-owned source.
//!
//! The hidden Buffa sidecar contains only singular scalar/envelope fields.
//! Repeated hidden states are parsed by the bounded wire walker below, so an
//! input-sized `RepeatedView`/owned generated collection can never cross this
//! boundary.

use core::{fmt, mem::size_of};
use std::{num::NonZeroU64, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod identifiers;
pub use identifiers::{CfuuidSnapshot, ReferenceSnapshot, Uuid, UuidSnapshot};
use identifiers::{
    cross_check_cfuuid, cross_check_reference, cross_check_uuid, parse_cfuuid, parse_reference,
    parse_uuid,
};

mod dependencies;
pub use dependencies::{
    FilterSetSnapshot, FormulaOwnerDependenciesSnapshot, HiddenStateFormulaOwnerSnapshot,
    validate_column_row_uid_map_message_type,
};
use dependencies::{
    cross_check_filter_set, cross_check_formula_owner_dependencies,
    cross_check_hidden_state_formula_owner, parse_filter_set, parse_formula_owner_dependencies,
    parse_hidden_state_formula_owner,
};

mod state;
pub use state::{
    AxisDirection, HiddenStateExtentSnapshot, HiddenStatesOwnerSnapshot, HiddenStatesSnapshot,
    RowOrColumnDirection, RowOrColumnStateSnapshot,
};
use state::{
    ParsedHiddenStates, ParsedState, cross_check_extent, cross_check_owner, cross_check_row_state,
    parse_extent, parse_owner, parse_row_state,
};

mod model;
pub use model::{TableInfoSnapshot, TableModelSnapshot};
use model::{cross_check_table_info, cross_check_table_model, parse_table_info, parse_table_model};

mod limits;
use limits::Budget;
pub use limits::{DecodeReport, RewriteExecutionLimits, RewriteExecutionRequirements};

mod rewrite;
pub use rewrite::{
    PreparedRewrite, RewriteOutput, prepare_hidden_state_extent_rewrite,
    prepare_hidden_states_owner_rewrite, prepare_row_or_column_state_rewrite,
    prepare_table_info_rewrite, prepare_table_model_rewrite, rewrite_hidden_state_extent,
    rewrite_hidden_states_owner, rewrite_row_or_column_state, rewrite_table_info,
    rewrite_table_model,
};
use rewrite::{RewriteDesired, RewriteKind};

mod read;
pub use read::{
    decode_filter_set, decode_filter_set_with_report, decode_formula_owner_dependencies,
    decode_formula_owner_dependencies_with_report, decode_hidden_state_extent,
    decode_hidden_state_extent_with_report, decode_hidden_state_formula_owner,
    decode_hidden_state_formula_owner_with_report, decode_hidden_states_owner,
    decode_hidden_states_owner_with_report, decode_row_or_column_state,
    decode_row_or_column_state_with_report, decode_table_info, decode_table_info_with_report,
    decode_table_model, decode_table_model_with_report, qualify_column_row_uid_map,
    qualify_column_row_uid_map_with_report,
};

mod encode;
pub use encode::{
    encode_filter_set, encode_hidden_state_formula_owner, measure_filter_set,
    measure_hidden_state_formula_owner,
};

mod wire;
use wire::{
    FieldSpan, child_depth, decode_int32_checked, field_bytes, field_f64, field_string,
    field_varint, field_wire, optional_bool, read_varint, require_bool, scan_fields, singular,
    validate_input, varint_len,
};

mod collect;
use collect::{
    charge_extent_clone, charge_hidden_states_clone, charge_owner_clone, collect_hidden_states,
    collect_states, collect_u32, reject_duplicate_row_state_uids, reject_duplicate_state_uids,
    reserve_states,
};

mod accounting;
use accounting::{
    CandidateVerificationAccounting, DesiredAccounting, MeasureContext,
    account_canonical_hidden_states, account_canonical_owner, account_canonical_row_state,
};

mod validate;
#[cfg(test)]
use validate::{account_desired, validate_desired_accounting};
use validate::{
    validate_desired, validate_extent_desired, validate_owner_desired, validate_row_state_desired,
    validate_table_info_desired, validate_table_model_desired,
};

mod measure;
use measure::{measure_optional_bool_field, measure_rewrite};

mod canonical;
use canonical::{
    add_len, canonical_extent_len, canonical_hidden_states_len, canonical_owner_len,
    canonical_reference, canonical_reference_len, canonical_row_state_len, canonical_uuid,
    canonical_uuid_len, emit_hidden_states_canonical, emit_length_delimited,
    emit_length_delimited_header, emit_optional_bool, emit_optional_reference, emit_optional_u32,
    emit_owner_canonical, emit_reference_canonical, emit_row_state_canonical, emit_varint_field,
    length_delimited_len, varint_field_len,
};
#[cfg(test)]
use canonical::{canonical_owner, encode_varint};

mod measure_state;
use measure_state::{
    measure_extent, measure_extent_with_context, measure_hidden_states, measure_optional_bool,
    measure_owner, measure_owner_with_context, measure_row_state, measure_row_state_with_context,
};

mod emit;
use emit::emit_rewrite;

mod index;
use index::{
    ExtentIndexEntry, RewriteIndexPlan, UidIndexEntry, build_rewrite_index_plan, find_uid_index,
    is_matched, mark_match, new_match_marks, uid_key,
};

mod preserve;
use preserve::{
    emit_optional_bool_field_preserving, emit_optional_reference_field_preserving,
    emit_optional_u32_field_preserving, emit_reference_field_preserving, emit_u32_field_preserving,
    emit_uuid_field_preserving, measure_reference_payload_rewrite_with_context,
    measure_uuid_payload_rewrite_with_context, source_reference_matches, source_uuid_matches,
    source_varint_matches,
};

mod source;
use source::{
    for_each_field_for_emit, parse_field_for_emit, source_field_payload, state_uid_from_payload,
};

const TABLE_INFO_SUPER_FIELD: u32 = 1;
const TABLE_INFO_MODEL_FIELD: u32 = 2;
const TABLE_INFO_VIEW_UIDS_FIELD: u32 = 6;
const TABLE_INFO_HIDDEN_STATES_UUID_FIELD: u32 = 8;

const TABLE_MODEL_TABLE_ID_FIELD: u32 = 1;
const TABLE_MODEL_TABLE_STYLE_FIELD: u32 = 3;
const TABLE_MODEL_BASE_DATA_STORE_FIELD: u32 = 4;
const TABLE_MODEL_ROWS_FIELD: u32 = 6;
const TABLE_MODEL_COLUMNS_FIELD: u32 = 7;
const TABLE_MODEL_FILTERED_ROWS_FIELD: u32 = 40;
const TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD: u32 = 46;
const TABLE_MODEL_TABLE_NAME_FIELD: u32 = 8;
const TABLE_MODEL_DEFAULT_ROW_HEIGHT_FIELD: u32 = 16;
const TABLE_MODEL_DEFAULT_COLUMN_WIDTH_FIELD: u32 = 17;
const TABLE_MODEL_BODY_CELL_STYLE_FIELD: u32 = 18;
const TABLE_MODEL_HEADER_ROW_STYLE_FIELD: u32 = 19;
const TABLE_MODEL_HEADER_COLUMN_STYLE_FIELD: u32 = 20;
const TABLE_MODEL_FOOTER_ROW_STYLE_FIELD: u32 = 21;
const TABLE_MODEL_BODY_TEXT_STYLE_FIELD: u32 = 24;
const TABLE_MODEL_HEADER_ROW_TEXT_STYLE_FIELD: u32 = 25;
const TABLE_MODEL_HEADER_COLUMN_TEXT_STYLE_FIELD: u32 = 26;
const TABLE_MODEL_FOOTER_ROW_TEXT_STYLE_FIELD: u32 = 27;
const TABLE_MODEL_HIDDEN_ROWS_FIELD: u32 = 14;
const TABLE_MODEL_HIDDEN_COLUMNS_FIELD: u32 = 15;
const TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD: u32 = 34;
const TABLE_MODEL_ROW_FORMULA_OWNER_FIELD: u32 = 35;
const TABLE_MODEL_USER_HIDDEN_ROWS_FIELD: u32 = 41;
const TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD: u32 = 42;
const TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD: u32 = 70;

const UUID_LOWER_FIELD: u32 = 1;
const UUID_UPPER_FIELD: u32 = 2;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;

const OWNER_UID_FIELD: u32 = 1;
const OWNER_STATES_FIELD: u32 = 2;
const STATE_UID_FIELD: u32 = 1;
const STATE_COLUMN_EXTENT_FIELD: u32 = 2;
const STATE_ROW_EXTENT_FIELD: u32 = 3;
const EXTENT_UID_FIELD: u32 = 1;
const EXTENT_BASE_STATES_FIELD: u32 = 2;
const EXTENT_DIRECTION_FIELD: u32 = 3;
const EXTENT_NEEDS_FILTER_UPDATE_FIELD: u32 = 6;
const EXTENT_FILTER_SET_FIELD: u32 = 8;
const ROW_STATE_UID_FIELD: u32 = 1;
const ROW_STATE_USER_HIDDEN_FIELD: u32 = 2;
const ROW_STATE_FILTERED_FIELD: u32 = 3;
const ROW_STATE_PIVOT_HIDDEN_FIELD: u32 = 4;

const FORMULA_OWNER_UID_FIELD: u32 = 1;
const FORMULA_OWNER_INTERNAL_ID_FIELD: u32 = 2;
const FORMULA_OWNER_KIND_FIELD: u32 = 3;
const FORMULA_OWNER_REFERENCE_FIELD: u32 = 11;
const FORMULA_OWNER_BASE_UID_FIELD: u32 = 12;
const HIDDEN_FORMULA_OWNER_ID_FIELD: u32 = 1;
const HIDDEN_FORMULA_OWNER_NEEDS_UPDATE_FIELD: u32 = 3;
const FILTER_SET_TYPE_FIELD: u32 = 1;
const FILTER_SET_ENABLED_FIELD: u32 = 2;
const FILTER_SET_NEEDS_FORMULA_REWRITE_FIELD: u32 = 4;
const FILTER_SET_OFFSETS_FIELD: u32 = 5;

/// Native archive message IDs used by the Pages hidden-state object graph.
/// The IDs are routing metadata and are never inferred from payload bytes.
pub const COLUMN_ROW_UID_MAP_MESSAGE_TYPE: u32 = 6_267;
/// Legacy Numbers UID-map routing ID; callers must opt in explicitly.
pub const LEGACY_COLUMN_ROW_UID_MAP_MESSAGE_TYPE: u32 = 6_200;
pub const FORMULA_OWNER_DEPENDENCIES_MESSAGE_TYPE: u32 = 4_008;
pub const HIDDEN_STATE_FORMULA_OWNER_MESSAGE_TYPE: u32 = 6_204;
pub const FILTER_SET_MESSAGE_TYPE: u32 = 6_220;

const MAX_RECURSION: u32 = 64;
const MAX_CONSTRUCTED_STATES: usize = 16_384;
const BUFFA_MAX_MESSAGE_BYTES: usize = buffa::MAX_MESSAGE_BYTES as usize;
const MAX_CFUUID_BYTES: usize = 16;
// A TableModel rewrite with a matched owner and row records is the deepest
// source-preserving path. Its complete raw call graph is preparation's model
// -> owner -> hidden-state -> extent -> state-UID/row measurement; execution's
// owner premeasure; owner emission's hidden-state premeasure; hidden-state
// emission's extent premeasure; and extent emission's state-UID/row
// measurement plus row emission. `source_leaf`/`count_message_fields` add the
// nested UUID/message walks. Counting those visits gives a 17-pass ceiling for
// every source byte; each pass is bounded by the containing message span,
// including unknown fields and unknown groups. The initial strict
// `scan_fields` admission is one additional source pass. Raw walks are charged
// as byte work, strict source admissions by `Budget`, and candidate admissions
// by `CandidateVerificationAccounting`.
const SOURCE_REWRITE_RAW_PASS_BOUND: usize = 17;
const SOURCE_REWRITE_STRICT_PASS_COUNT: usize = 1;
const SOURCE_REWRITE_AGGREGATE_FIELD_PASS_BOUND: usize =
    SOURCE_REWRITE_STRICT_PASS_COUNT + SOURCE_REWRITE_RAW_PASS_BOUND;

const fn clamp_buffa_message_bytes(value: usize) -> usize {
    if value > BUFFA_MAX_MESSAGE_BYTES {
        BUFFA_MAX_MESSAGE_BYTES
    } else {
        value
    }
}

/// Finite policy for strict hidden-state reads and source-preserving rewrites.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_states: usize,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Construct a finite input/output, field/work/nesting/state policy.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_states: usize,
    ) -> Self {
        Self {
            max_input_bytes: clamp_buffa_message_bytes(max_input_bytes),
            max_output_bytes: clamp_buffa_message_bytes(max_output_bytes),
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_states,
            max_allocations: 1024,
            max_retained_bytes: max_output_bytes,
            max_scratch_bytes: {
                let scratch = max_input_bytes.saturating_mul(4);
                if scratch == 0 { 1 } else { scratch }
            },
        }
    }

    /// Build a conservative source-sized policy for one trusted payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(2).max(1),
            bytes.saturating_mul(8).max(1),
            bytes.saturating_mul(64).max(1),
            16,
            bytes.clamp(1, MAX_CONSTRUCTED_STATES),
        )
    }

    #[must_use]
    pub const fn with_max_input_bytes(mut self, value: usize) -> Self {
        self.max_input_bytes = clamp_buffa_message_bytes(value);
        self
    }

    #[must_use]
    pub const fn with_max_output_bytes(mut self, value: usize) -> Self {
        self.max_output_bytes = clamp_buffa_message_bytes(value);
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
    pub const fn with_max_states(mut self, value: usize) -> Self {
        self.max_states = value;
        self
    }

    #[must_use]
    pub const fn with_max_allocations(mut self, value: usize) -> Self {
        self.max_allocations = value;
        self
    }

    #[must_use]
    pub const fn with_max_retained_bytes(mut self, value: usize) -> Self {
        self.max_retained_bytes = value;
        self
    }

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
    pub const fn max_states(self) -> usize {
        self.max_states
    }

    #[must_use]
    pub const fn max_allocations(self) -> usize {
        self.max_allocations
    }

    #[must_use]
    pub const fn max_retained_bytes(self) -> usize {
        self.max_retained_bytes
    }

    #[must_use]
    pub const fn max_scratch_bytes(self) -> usize {
        self.max_scratch_bytes
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(clamp_buffa_message_bytes(self.max_input_bytes))
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                clamp_buffa_message_bytes(self.max_input_bytes),
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Finite resource observations returned by strict reads and rewrites.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    InputBytes { observed: usize, maximum: usize },
    OutputBytes { observed: usize, maximum: usize },
    Fields { observed: usize, maximum: usize },
    WorkBytes { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
    States { observed: usize, maximum: usize },
    Allocations { observed: usize, maximum: usize },
    RetainedBytes { observed: usize, maximum: usize },
    ScratchBytes { observed: usize, maximum: usize },
}

/// Strict hidden-state graph failure. Diagnostics never include source bytes,
/// authored table names, or native object identifiers.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Invalid(&'static str),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    Limit(DecodeLimit),
    Allocation { requested: usize },
    Projection,
}

impl DecodeError {
    const fn wire(error: buffa::DecodeError) -> Self {
        Self {
            kind: DecodeErrorKind::Wire(error),
        }
    }

    const fn invalid(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Invalid(reason),
        }
    }

    const fn missing(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::MissingRequired(field),
        }
    }

    const fn duplicate(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateSingular(field),
        }
    }

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
        }
    }

    const fn limit(limit: DecodeLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Limit(limit),
        }
    }

    const fn allocation(requested: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { requested },
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    /// Return the finite resource failure, when applicable.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return a required schema field that was absent, when applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            _ => None,
        }
    }

    /// Return a duplicated singular schema field, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Return a canonical-wire failure reason, when applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            _ => None,
        }
    }

    /// Return the requested allocation amount, when applicable.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { requested } => Some(requested),
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Invalid(reason) => {
                write!(formatter, "invalid Pages hidden-state graph {reason}")
            },
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::Limit(_) => {
                formatter.write_str("Pages hidden-state graph resource limit exceeded")
            },
            DecodeErrorKind::Allocation { requested } => {
                write!(
                    formatter,
                    "cannot allocate Pages hidden-state graph storage for {requested} bytes"
                )
            },
            DecodeErrorKind::Projection => formatter.write_str(
                "Pages hidden-state graph strict preflight disagrees with the Buffa projection",
            ),
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        Self::wire(error)
    }
}

// Canonical names used by package adapters that call the native archive type
// explicitly. Keep these aliases source-compatible with the focused codecs.
pub use decode_hidden_states_owner as decode_hidden_state_owner;
pub use decode_hidden_states_owner_with_report as decode_hidden_state_owner_with_report;
pub use prepare_hidden_states_owner_rewrite as prepare_hidden_state_owner_rewrite;
pub use rewrite_hidden_states_owner as rewrite_hidden_state_owner;

#[cfg(test)]
mod tests;
