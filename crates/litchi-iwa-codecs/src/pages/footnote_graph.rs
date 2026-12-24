//! Strict generated-free Pages body-footnote graph codec.
//!
//! This module owns the small source-authoritative wire seam needed by a
//! focused body-footnote owner.  It can create the four canonical payloads
//! for a new footnote graph and can replace the repeated body-table entries
//! without reconstructing any pre-existing protobuf message.  Existing entry
//! and root unknown fields, including balanced groups and overlong unknown
//! scalar values, are copied byte-for-byte.  Known fields are always emitted
//! with canonical keys, lengths, and scalar values.
//!
//! Sibling codecs use hidden Buffa projections.
//! This module only calls their generated-free APIs for candidate validation;
//! no generated type is present in its public surface.

use core::fmt;
use std::{mem::size_of, num::NonZeroU64, str};

use super::{
    body as pages_body_codec, footnote as pages_footnote_codec,
    footnote_marker as pages_footnote_marker_codec,
};
use crate::text::storage as text_storage_codec;

mod table;
pub use table::{
    BodyFootnoteEntryIter, BodyFootnoteEntrySnapshot, BodyFootnoteEntryWrite,
    BodyFootnoteTableSnapshot, BodyFootnoteTableWrite, decode_body_footnote_table,
    decode_body_footnote_table_with_report, decode_footnote_table_with_report,
};
use table::{ParsedEntry, parse_reference, scan_table_fields};

mod graph;
use graph::body_options;
pub use graph::{
    FootnoteGraphPayloads, FootnoteGraphWrite, GraphEncodeReport, encode_footnote_graph,
    encode_footnote_graph_with_report,
};

mod rewrite;
pub use rewrite::{
    rewrite_body_footnote_table, rewrite_body_footnote_table_with_report,
    rewrite_footnote_table_with_report,
};

mod wire;
use wire::{Budget, RawField, canonical_varint_len, parse_field, reserve_output, validate_input};

mod iter;
use iter::{parse_entry_unmetered, parse_field_unmetered};

mod canonical;
use canonical::{
    append_field_bytes, canonical_body_entry_payload, canonical_body_entry_payload_size,
    canonical_entry_payload, canonical_graph_field_count, canonical_marker_payload,
    canonical_marker_payload_size, canonical_reference_payload, canonical_reference_payload_size,
    canonical_storage_payload, canonical_storage_payload_size, field_bytes_len,
};
#[cfg(test)]
use canonical::{append_field_varint, canonical_reference, put_varint};

mod storage;
use storage::verify_storage_payload;

const FOOTNOTE_REFERENCE_SUPER_FIELD: u32 = 1;
const FOOTNOTE_REFERENCE_STORAGE_FIELD: u32 = 2;
const FOOTNOTE_REFERENCE_CUSTOM_MARK_FIELD: u32 = 3;
const TEXTUAL_KIND_FIELD: u32 = 2;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const STORAGE_KIND_FIELD: u32 = 1;
const STORAGE_STYLESHEET_FIELD: u32 = 2;
const STORAGE_TEXT_FIELD: u32 = 3;
const STORAGE_PARA_STYLE_FIELD: u32 = 5;
const STORAGE_PARA_DATA_FIELD: u32 = 6;
const STORAGE_LIST_STYLE_FIELD: u32 = 7;
const STORAGE_ATTACHMENT_TABLE_FIELD: u32 = 9;
const STORAGE_IN_DOCUMENT_FIELD: u32 = 10;
const STORAGE_PARA_STARTS_FIELD: u32 = 14;
const STORAGE_LANGUAGE_FIELD: u32 = 19;
const STORAGE_PARA_BIDI_FIELD: u32 = 24;
const STORAGE_DROP_CAP_FIELD: u32 = 28;
const TABLE_ENTRIES_FIELD: u32 = 1;
const BOUNDARY_CHARACTER_INDEX_FIELD: u32 = 1;
const BOUNDARY_OBJECT_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const FOOTNOTE_KIND: u64 = 2;
const FOOTNOTE_MARK_KIND: i32 = 2;
const FOOTNOTE_TEXT_PREFIX: &str = "\u{fffc} ";
const MAX_RECURSION: u32 = 64;

/// Finite policy shared by graph creation, table rewrites, and candidate
/// readback.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    max_nesting: u32,
    max_entries: usize,
}

impl DecodeOptions {
    /// Construct an explicit finite input/output, field, work, nesting, and
    /// body-entry policy.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_nesting: u32,
        max_entries: usize,
    ) -> Self {
        Self {
            max_input_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            max_nesting,
            max_entries,
        }
    }

    /// Build a conservative profile from one source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let input = source.len().max(1);
        Self::new(
            input,
            input.saturating_mul(2).max(1),
            input.saturating_mul(8).max(1),
            input.saturating_mul(32).max(1),
            8,
            input.max(1),
        )
    }

    /// Replace the candidate output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the source/candidate input ceiling used by readback.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, maximum: usize) -> Self {
        self.max_input_bytes = maximum;
        self
    }

    /// Replace the maximum number of body-footnote entries.
    #[must_use]
    pub const fn with_max_entries(mut self, maximum: usize) -> Self {
        self.max_entries = maximum;
        self
    }

    /// Maximum input bytes accepted by this policy.
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_input_bytes
    }

    /// Maximum candidate bytes accepted by this policy.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    /// Maximum strict field visits accepted by this policy.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Maximum aggregate traversal work accepted by this policy.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    /// Maximum protobuf/group nesting accepted by this policy.
    #[must_use]
    pub const fn max_nesting(self) -> u32 {
        self.max_nesting
    }

    /// Maximum body-table entry count accepted by this policy.
    #[must_use]
    pub const fn max_entries(self) -> usize {
        self.max_entries
    }
}

/// Typed finite resource failure from the graph codec.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Source payload exceeded its input ceiling.
    InputBytes { observed: usize, maximum: usize },
    /// Candidate payload exceeded its output ceiling.
    OutputBytes { observed: usize, maximum: usize },
    /// Strict field visits exceeded their ceiling.
    Fields { observed: usize, maximum: usize },
    /// Aggregate traversal/rewrite work exceeded its ceiling.
    WorkBytes { observed: usize, maximum: usize },
    /// Group or message nesting exceeded its ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Body-table entry count exceeded its ceiling.
    Entries { observed: usize, maximum: usize },
    /// Text bytes exceeded the finite graph-creation ceiling.
    TextBytes { observed: usize, maximum: usize },
}

/// Strict graph codec failure.  Diagnostics contain schema labels and finite
/// observations only; authored text and raw bytes are never formatted.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(&'static str),
    Limit(DecodeLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    DuplicateKey(&'static str),
    InvalidValue(&'static str),
    InvalidOrdering,
    InvalidCandidate,
    Allocation { amount: usize },
}

impl DecodeError {
    const fn wire(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Wire(reason),
        }
    }

    const fn limit(limit: DecodeLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Limit(limit),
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

    const fn duplicate_key(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateKey(field),
        }
    }

    const fn invalid(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::InvalidValue(reason),
        }
    }

    const fn ordering() -> Self {
        Self {
            kind: DecodeErrorKind::InvalidOrdering,
        }
    }

    const fn candidate() -> Self {
        Self {
            kind: DecodeErrorKind::InvalidCandidate,
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
        }
    }

    /// Return the finite resource observation, when applicable.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match self.kind {
            DecodeErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return the failed allocation amount, when applicable.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            _ => None,
        }
    }

    /// Return the missing required field, when applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.kind {
            DecodeErrorKind::Wire(reason) => {
                write!(formatter, "Pages footnote graph wire error: {reason}")
            },
            DecodeErrorKind::Limit(DecodeLimit::InputBytes { observed, maximum }) => write!(
                formatter,
                "Pages footnote graph input is {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::OutputBytes { observed, maximum }) => write!(
                formatter,
                "Pages footnote graph output is {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "Pages footnote graph visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::WorkBytes { observed, maximum }) => write!(
                formatter,
                "Pages footnote graph requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "Pages footnote graph nesting is {observed}; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::Entries { observed, maximum }) => write!(
                formatter,
                "Pages footnote graph has {observed} entries; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(DecodeLimit::TextBytes { observed, maximum }) => write!(
                formatter,
                "Pages footnote graph text is {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => write!(formatter, "duplicate {field}"),
            DecodeErrorKind::DuplicateKey(field) => write!(formatter, "duplicate {field}"),
            DecodeErrorKind::InvalidValue(reason) => {
                write!(formatter, "invalid Pages footnote graph value: {reason}")
            },
            DecodeErrorKind::InvalidOrdering => {
                formatter.write_str("Pages body-footnote entries are not strictly ordered")
            },
            DecodeErrorKind::InvalidCandidate => {
                formatter.write_str("Pages footnote graph candidate failed verification")
            },
            DecodeErrorKind::Allocation { amount } => write!(
                formatter,
                "cannot allocate {amount} Pages footnote graph bytes"
            ),
        }
    }
}

impl std::error::Error for DecodeError {}

/// Exact accounting for one strict body-table decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    entries: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeReport {
    /// Source payload bytes inspected.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Alias for source-byte terminology.
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.input_bytes
    }

    /// Strict field visits, including unknown groups.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate bounded traversal work.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum observed group/message depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Body-table entry count.
    #[must_use]
    pub const fn entries(self) -> usize {
        self.entries
    }

    /// Bytes retained by the returned borrowed snapshot.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary bytes used by the strict staging pass.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Conservative result resources computed before a candidate output buffer is
/// reserved.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeResourceUpperBound {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    entries: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeResourceUpperBound {
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.input_bytes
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
    pub const fn entries(self) -> usize {
        self.entries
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

/// Exact accounting for a body-table candidate rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BodyFootnoteTableRewriteReport {
    source: DecodeReport,
    result: DecodeReport,
    output_bytes: usize,
    rewrite_work_bytes: usize,
    entries_before: usize,
    entries_after: usize,
    inserted: usize,
    removed: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
    allocations: usize,
}

impl BodyFootnoteTableRewriteReport {
    /// Source decode accounting.
    #[must_use]
    pub const fn source(self) -> DecodeReport {
        self.source
    }

    /// Candidate decode accounting.
    #[must_use]
    pub const fn result(self) -> DecodeReport {
        self.result
    }

    /// Exact candidate payload size.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Work charged to size, emit, and verify the rewrite.
    #[must_use]
    pub const fn rewrite_work_bytes(self) -> usize {
        self.rewrite_work_bytes
    }

    /// Source entry count.
    #[must_use]
    pub const fn entries_before(self) -> usize {
        self.entries_before
    }

    /// Candidate entry count.
    #[must_use]
    pub const fn entries_after(self) -> usize {
        self.entries_after
    }

    /// Number of newly encoded entries.
    #[must_use]
    pub const fn inserted(self) -> usize {
        self.inserted
    }

    /// Number of source entries omitted by the candidate.
    #[must_use]
    pub const fn removed(self) -> usize {
        self.removed
    }

    /// Candidate bytes retained by the returned vector.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary staging bytes accounted by the rewrite.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Number of output-buffer allocations performed.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
}

#[cfg(test)]
mod tests;
