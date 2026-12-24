//! Strict, borrowed table-model discovery facts.
//!
//! The Keynote table-listing path needs only the identity/display name and
//! dimensions of a `TST.TableModelArchive`.  This codec deliberately keeps
//! that boundary smaller than the complete generated model: the strict raw
//! pass validates every field and preserves the caller-owned bytes, while the
//! two existing private Buffa lazy views provide a generated-free parity
//! check for the selected scalar fields.  No generated value or collection
//! crosses this module boundary.
//!
//! Unknown fields are accepted only when their framing is canonical.  Unknown
//! groups are consumed and retained by the caller-owned source bytes, subject
//! to the same finite nesting/field/work limits as known fields.  This is the
//! policy used by the existing table-name and table-header projections.

use std::{fmt, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod fields;
use fields::{KnownFieldKind, known_field};

mod rewrite;
pub use rewrite::{
    PreparedTableModelNameRewrite, TableModelNameRewriteLimits, TableModelNameRewriteOutput,
    TableModelNameRewriteReport, TableModelNameRewriteRequirements, TableModelNameWrite,
    prepare_table_model_name_rewrite, rewrite_table_model_name,
    rewrite_table_model_name_with_report, table_model_source_fingerprint,
};

mod read;
use read::decode_parsed_model_with_report;
pub use read::{
    decode_table_model, decode_table_model_discovery, decode_table_model_discovery_with_report,
    decode_table_model_facts, decode_table_model_facts_with_report, decode_table_model_with_report,
};

const TABLE_ID_FIELD: u32 = 1;
const TABLE_STYLE_FIELD: u32 = 3;
const BASE_DATA_STORE_FIELD: u32 = 4;
const TABLE_ROWS_FIELD: u32 = 6;
const TABLE_COLUMNS_FIELD: u32 = 7;
const TABLE_NAME_FIELD: u32 = 8;
const DEFAULT_ROW_HEIGHT_FIELD: u32 = 16;
const DEFAULT_COLUMN_WIDTH_FIELD: u32 = 17;
const BODY_CELL_STYLE_FIELD: u32 = 18;
const HEADER_ROW_STYLE_FIELD: u32 = 19;
const HEADER_COLUMN_STYLE_FIELD: u32 = 20;
const FOOTER_ROW_STYLE_FIELD: u32 = 21;
const BODY_TEXT_STYLE_FIELD: u32 = 24;
const HEADER_ROW_TEXT_STYLE_FIELD: u32 = 25;
const HEADER_COLUMN_TEXT_STYLE_FIELD: u32 = 26;
const FOOTER_ROW_TEXT_STYLE_FIELD: u32 = 27;
const MAX_RECURSION: u32 = 64;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const BUFFA_PARITY_PASSES: usize = 2;

const fn doubled_at_least_one(value: usize) -> usize {
    match value.checked_mul(2) {
        Some(0) => 1,
        Some(value) => value,
        None => usize::MAX,
    }
}

const REQUIRED_FIELDS_MASK: u32 = (1 << TABLE_ID_FIELD)
    | (1 << TABLE_STYLE_FIELD)
    | (1 << BASE_DATA_STORE_FIELD)
    | (1 << TABLE_ROWS_FIELD)
    | (1 << TABLE_COLUMNS_FIELD)
    | (1 << TABLE_NAME_FIELD)
    | (1 << DEFAULT_ROW_HEIGHT_FIELD)
    | (1 << DEFAULT_COLUMN_WIDTH_FIELD)
    | (1 << BODY_CELL_STYLE_FIELD)
    | (1 << HEADER_ROW_STYLE_FIELD)
    | (1 << HEADER_COLUMN_STYLE_FIELD)
    | (1 << FOOTER_ROW_STYLE_FIELD)
    | (1 << BODY_TEXT_STYLE_FIELD)
    | (1 << HEADER_ROW_TEXT_STYLE_FIELD)
    | (1 << HEADER_COLUMN_TEXT_STYLE_FIELD)
    | (1 << FOOTER_ROW_TEXT_STYLE_FIELD);

/// Finite limits for one borrowed table-model discovery decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    max_text_bytes: usize,
    recursion_limit: u32,
    max_output_bytes: usize,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Construct an explicit input/field/work/nesting policy.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
    ) -> Self {
        Self {
            max_input_bytes,
            max_fields,
            max_work_bytes,
            max_text_bytes: max_input_bytes,
            recursion_limit,
            max_output_bytes: doubled_at_least_one(max_input_bytes),
            max_allocations: 1,
            max_retained_bytes: doubled_at_least_one(max_input_bytes),
            max_scratch_bytes: doubled_at_least_one(max_input_bytes),
        }
    }

    /// Build a conservative source-sized policy for a trusted package scan.
    ///
    /// The work ceiling includes one strict source pass and the two private
    /// Buffa parity passes.  Callers with an aggregate operation budget should
    /// replace these values with their residual ceilings.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes,
            bytes
                .checked_mul(BUFFA_PARITY_PASSES + 1)
                .unwrap_or(usize::MAX)
                .max(1),
            MAX_RECURSION,
        )
    }

    /// Replace the input-byte ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, maximum: usize) -> Self {
        self.max_input_bytes = maximum;
        self
    }

    /// Replace the field-record ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Replace the aggregate strict-plus-Buffa work ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Replace the aggregate UTF-8 text-byte ceiling for borrowed strings.
    #[must_use]
    pub const fn with_max_text_bytes(mut self, maximum: usize) -> Self {
        self.max_text_bytes = maximum;
        self
    }

    /// Replace the maximum unknown-group nesting depth.
    #[must_use]
    pub const fn with_recursion_limit(mut self, maximum: u32) -> Self {
        self.recursion_limit = maximum;
        self
    }

    /// Replace the candidate-output byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the logical output-allocation ceiling used by prepared rewrites.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    /// Replace the retained-candidate byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.max_retained_bytes = maximum;
        self
    }

    /// Replace the logical scratch-byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.max_scratch_bytes = maximum;
        self
    }

    /// Return the input-byte ceiling.
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_input_bytes
    }

    /// Return the field-record ceiling.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Return the aggregate work ceiling.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    /// Return the aggregate UTF-8 text-byte ceiling for borrowed strings.
    #[must_use]
    pub const fn max_text_bytes(self) -> usize {
        self.max_text_bytes
    }

    /// Return the nesting ceiling.
    #[must_use]
    pub const fn recursion_limit(self) -> u32 {
        self.recursion_limit
    }

    /// Return the candidate-output byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    /// Return the logical output-allocation ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_allocations(self) -> usize {
        self.max_allocations
    }

    /// Return the retained-candidate byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_retained_bytes(self) -> usize {
        self.max_retained_bytes
    }

    /// Return the logical scratch-byte ceiling used by prepared rewrites.
    #[must_use]
    pub const fn max_scratch_bytes(self) -> usize {
        self.max_scratch_bytes
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_input_bytes)
            // The strict scanner owns unknown-field accounting.  Buffa's
            // lazy view is only the generated parity check; use the same
            // finite field ceiling so accepted canonical unknown framing is
            // not rejected merely because the parity view sees it.
            .with_unknown_field_limit(self.max_fields)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_input_bytes))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Exact facts needed by table discovery; all strings borrow the source.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TableModelDiscoverySnapshot<'source> {
    table_id: &'source str,
    table_name: &'source str,
    rows: u32,
    columns: u32,
}

impl<'source> TableModelDiscoverySnapshot<'source> {
    /// Required `TST.TableModelArchive.table_id`.
    #[must_use]
    pub const fn table_id(self) -> &'source str {
        self.table_id
    }

    /// Required `TST.TableModelArchive.table_name`.
    #[must_use]
    pub const fn table_name(self) -> &'source str {
        self.table_name
    }

    /// Required `TST.TableModelArchive.number_of_rows`.
    #[must_use]
    pub const fn rows(self) -> u32 {
        self.rows
    }

    /// Required `TST.TableModelArchive.number_of_columns`.
    #[must_use]
    pub const fn columns(self) -> u32 {
        self.columns
    }

    /// Compatibility spelling for callers that use the native field name.
    #[must_use]
    pub const fn number_of_rows(self) -> u32 {
        self.rows
    }

    /// Compatibility spelling for callers that use the native field name.
    #[must_use]
    pub const fn number_of_columns(self) -> u32 {
        self.columns
    }
}

/// Compatibility alias for package adapters that call these facts a model
/// snapshot.
pub type TableModelSnapshot<'source> = TableModelDiscoverySnapshot<'source>;

/// Compatibility alias for Keynote's private discovery terminology.
pub type TableModelFacts<'source> = TableModelDiscoverySnapshot<'source>;

/// Exact successful accounting for one source projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DecodeReport {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    text_bytes: usize,
    max_depth: u32,
}

impl DecodeReport {
    /// Bytes borrowed from the caller's source.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Field records visited, including fields nested in unknown groups.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate strict-scan and Buffa parity work reservation.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// UTF-8 bytes borrowed for the model's string fields.
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }

    /// Greatest unknown-group depth reached.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// This projection never allocates an output container.
    #[must_use]
    pub const fn allocations(self) -> usize {
        0
    }

    /// The snapshot retains only source borrows, not owned bytes.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        0
    }

    /// The strict scanner uses caller-owned slices and fixed stack state.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        0
    }
}

/// Typed resource observation from a bounded discovery decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// The source or configured Buffa message exceeded the byte ceiling.
    Bytes { observed: usize, maximum: usize },
    /// The strict scanner visited too many field records.
    Fields { observed: usize, maximum: usize },
    /// The strict and parity passes exceeded the work ceiling.
    Work { observed: usize, maximum: usize },
    /// Borrowed UTF-8 text exceeded the text-byte ceiling.
    Text { observed: usize, maximum: usize },
    /// The prepared rewrite exceeded its candidate-output byte ceiling.
    Output { observed: usize, maximum: usize },
    /// The prepared rewrite exceeded its logical allocation ceiling.
    Allocations { observed: usize, maximum: usize },
    /// The prepared rewrite exceeded its retained-byte ceiling.
    Retained { observed: usize, maximum: usize },
    /// The prepared rewrite exceeded its scratch-byte ceiling.
    Scratch { observed: usize, maximum: usize },
    /// An unknown group exceeded the configured nesting ceiling.
    Nesting { observed: u32, maximum: u32 },
}

/// Strict discovery failure.  Diagnostics contain no IDs or source bytes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(&'static str),
    Limit(DecodeLimit),
    Missing(&'static str),
    Duplicate(&'static str),
    NonCanonical(&'static str),
    FingerprintMismatch,
    Projection,
}

impl DecodeError {
    const fn wire(message: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Wire(message),
        }
    }

    const fn limit(limit: DecodeLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Limit(limit),
        }
    }

    const fn missing(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Missing(field),
        }
    }

    const fn duplicate(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Duplicate(field),
        }
    }

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
        }
    }

    const fn fingerprint_mismatch() -> Self {
        Self {
            kind: DecodeErrorKind::FingerprintMismatch,
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    /// Return the typed resource failure, if this decode was bounded out.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        if let DecodeErrorKind::Limit(limit) = self.kind {
            Some(limit)
        } else {
            None
        }
    }

    /// Return the missing required field, if applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        if let DecodeErrorKind::Missing(field) = self.kind {
            Some(field)
        } else {
            None
        }
    }

    /// Return the duplicated singular field, if applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        if let DecodeErrorKind::Duplicate(field) = self.kind {
            Some(field)
        } else {
            None
        }
    }

    /// Return the stable canonicality reason, if applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        if let DecodeErrorKind::NonCanonical(reason) = self.kind {
            Some(reason)
        } else {
            None
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.kind {
            DecodeErrorKind::Wire(message) => formatter.write_str(message),
            DecodeErrorKind::Limit(DecodeLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "table-model discovery input uses {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "table-model discovery visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "table-model discovery requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Text { observed, maximum }) => write!(
                formatter,
                "table-model discovery borrows {observed} text bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Output { observed, maximum }) => write!(
                formatter,
                "table-model name rewrite emits {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "table-model name rewrite requires {observed} allocations; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Retained { observed, maximum }) => write!(
                formatter,
                "table-model name rewrite retains {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Scratch { observed, maximum }) => write!(
                formatter,
                "table-model name rewrite requires {observed} scratch bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "table-model discovery reached nesting {observed}; maximum is {maximum}"
            ),
            DecodeErrorKind::Missing(field) => write!(formatter, "missing required field {field}"),
            DecodeErrorKind::Duplicate(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::FingerprintMismatch => {
                formatter.write_str("table-model rewrite source fingerprint changed")
            },
            DecodeErrorKind::Projection => {
                formatter.write_str("table-model discovery projection disagrees with Buffa")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

#[cfg(test)]
mod tests;
