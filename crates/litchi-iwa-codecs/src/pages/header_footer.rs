//! Strict, borrowed routing for `TP.SectionTemplateArchive` header/footer
//! references.
//!
//! The native envelope has two repeated fields of complete `TSP.Reference`
//! messages (`headers = 1` and `footers = 2`).  This codec deliberately keeps
//! those repeated records on the caller-owned wire.  It validates the selected
//! known fields, cross-checks each reference with the hidden Buffa lazy view,
//! and never asks a generated type to own or encode the repeated records.

use core::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
pub use read::{
    decode_section_template, decode_section_template_archive, decode_section_template_with_report,
};
use read::{scan_reference, scan_template, scan_template_expected};

mod rewrite;
pub use rewrite::{
    rewrite_section_template, rewrite_section_template_archive,
    rewrite_section_template_with_report,
};
#[cfg(test)]
use wire::{output_allocations, reset_output_allocations};

mod budget;
use budget::encoded_varint_len as canonical_varint_len;
use budget::{Budget, encoded_varint_len};

#[path = "reference_wire.rs"]
mod wire;
use wire::{
    next_field, require_canonical_bool, require_canonical_int32, reserve_output, validate_input,
};

mod iter;
use iter::{UnmeteredValue, parse_unmetered_field, parse_unmetered_reference};

// The reference projection is schema-identical to TSP.Reference and is
// already generated in isolation for the Pages drawable-order codec.  Reusing
// it avoids a second generated closure and keeps this envelope handwritten.

const HEADERS_FIELD: u32 = 1;
const FOOTERS_FIELD: u32 = 2;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const ROOT_DEPTH: u32 = 1;
const REFERENCE_DEPTH: u32 = 2;
const MAX_RECURSION_LIMIT: u32 = 64;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Finite limits for one complete section-template payload or rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_input_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_references: usize,
}

impl DecodeOptions {
    /// Construct an explicit finite input/output, field, work, depth, and
    /// repeated-reference policy.
    #[must_use]
    pub const fn new(
        max_input_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
        max_references: usize,
    ) -> Self {
        Self {
            max_input_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_references,
        }
    }

    /// Build a conservative finite profile from one source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(2).max(1),
            bytes.saturating_mul(8).max(1),
            bytes.saturating_mul(32).max(1),
            8,
            bytes.max(1),
        )
    }

    /// Replace the candidate output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the repeated-reference ceiling.
    #[must_use]
    pub const fn with_max_references(mut self, maximum: usize) -> Self {
        self.max_references = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_input_bytes)
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(self.max_input_bytes))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// Borrowed scalar facts from one complete `TSP.Reference`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReferenceSnapshot<'source> {
    raw: &'source [u8],
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl<'source> ReferenceSnapshot<'source> {
    /// Required nonzero native identifier.
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    /// Optional deprecated reference type, preserving presence.
    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    /// Optional deprecated external marker, preserving presence.
    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }

    /// Exact nested reference bytes borrowed from the source payload.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

/// Borrowed complete section-template projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SectionTemplateSnapshot<'source> {
    source: &'source [u8],
    headers: usize,
    footers: usize,
}

impl<'source> SectionTemplateSnapshot<'source> {
    /// Exact source payload bytes retained by the snapshot contract.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    /// Number of repeated header references.
    #[must_use]
    pub const fn header_count(self) -> usize {
        self.headers
    }

    /// Number of repeated footer references.
    #[must_use]
    pub const fn footer_count(self) -> usize {
        self.footers
    }

    /// Alias for [`Self::header_count`].
    #[must_use]
    pub const fn headers_len(self) -> usize {
        self.headers
    }

    /// Alias for [`Self::footer_count`].
    #[must_use]
    pub const fn footers_len(self) -> usize {
        self.footers
    }

    /// Whether the envelope has neither header nor footer reference.
    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.headers == 0 && self.footers == 0
    }

    /// Borrow complete header references in source order.
    #[must_use]
    pub fn headers(self) -> ReferenceIter<'source> {
        ReferenceIter::new(self.source, HEADERS_FIELD, self.headers)
    }

    /// Borrow complete footer references in source order.
    #[must_use]
    pub fn footers(self) -> ReferenceIter<'source> {
        ReferenceIter::new(self.source, FOOTERS_FIELD, self.footers)
    }

    /// Alias for [`Self::headers`].
    #[must_use]
    pub fn header_references(self) -> ReferenceIter<'source> {
        self.headers()
    }

    /// Alias for [`Self::footers`].
    #[must_use]
    pub fn footer_references(self) -> ReferenceIter<'source> {
        self.footers()
    }

    /// Borrow only header identifiers without allocating.
    #[must_use]
    pub fn header_identifiers(self) -> IdentifierIter<'source> {
        IdentifierIter::new(self.headers())
    }

    /// Borrow only footer identifiers without allocating.
    #[must_use]
    pub fn footer_identifiers(self) -> IdentifierIter<'source> {
        IdentifierIter::new(self.footers())
    }
}

/// Allocation-free iterator over one repeated role's complete references.
#[derive(Debug, Clone, Copy)]
pub struct ReferenceIter<'source> {
    remaining: &'source [u8],
    field: u32,
    yielded: usize,
    maximum: usize,
}

impl<'source> ReferenceIter<'source> {
    const fn new(source: &'source [u8], field: u32, maximum: usize) -> Self {
        Self {
            remaining: source,
            field,
            yielded: 0,
            maximum,
        }
    }
}

impl<'source> Iterator for ReferenceIter<'source> {
    type Item = ReferenceSnapshot<'source>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.yielded >= self.maximum {
            return None;
        }
        while !self.remaining.is_empty() {
            let field = parse_unmetered_field(&mut self.remaining).ok()??;
            if field.number != self.field {
                continue;
            }
            let UnmeteredValue::LengthDelimited(payload) = field.value else {
                return None;
            };
            let reference = parse_unmetered_reference(payload).ok()?;
            self.yielded = self.yielded.saturating_add(1);
            return Some(reference);
        }
        None
    }
}

/// Allocation-free iterator over role identifiers.
#[derive(Debug, Clone, Copy)]
pub struct IdentifierIter<'source> {
    references: ReferenceIter<'source>,
}

impl<'source> IdentifierIter<'source> {
    const fn new(references: ReferenceIter<'source>) -> Self {
        Self { references }
    }
}

impl<'source> Iterator for IdentifierIter<'source> {
    type Item = u64;

    fn next(&mut self) -> Option<Self::Item> {
        self.references.next().map(ReferenceSnapshot::identifier)
    }
}

/// A raw, already validated replacement reference.
///
/// The bytes are borrowed so unknown nested fields, source ordering, groups,
/// and overlong unknown scalar values remain the caller's preservation
/// authority.  A replacement does not canonicalize or encode a generated
/// reference.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReferenceWrite<'source> {
    raw: &'source [u8],
}

impl<'source> ReferenceWrite<'source> {
    /// Borrow a raw reference payload. It is validated during rewrite.
    #[must_use]
    pub const fn new(raw: &'source [u8]) -> Self {
        Self { raw }
    }

    /// Return the exact replacement bytes.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

/// Exact repeated-list replacement request for a section template.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SectionTemplateWrite<'source> {
    headers: &'source [ReferenceWrite<'source>],
    footers: &'source [ReferenceWrite<'source>],
}

impl<'source> SectionTemplateWrite<'source> {
    /// Construct an exact header/footer replacement request.
    #[must_use]
    pub const fn new(
        headers: &'source [ReferenceWrite<'source>],
        footers: &'source [ReferenceWrite<'source>],
    ) -> Self {
        Self { headers, footers }
    }

    /// Requested header records.
    #[must_use]
    pub const fn headers(self) -> &'source [ReferenceWrite<'source>] {
        self.headers
    }

    /// Requested footer records.
    #[must_use]
    pub const fn footers(self) -> &'source [ReferenceWrite<'source>] {
        self.footers
    }
}

/// Exact consumption report for one strict decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeReport {
    /// Source payload bytes inspected.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Aggregate strict field visits.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate bounded traversal work.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum protobuf nesting observed.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Repeated references scanned.
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }

    /// Handwritten allocations performed by decode.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Bytes retained by the returned snapshot contract.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary scratch bytes allocated by the codec.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Exact consumption report for one source-authoritative rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    input_bytes: usize,
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
    changed: bool,
}

impl RewriteReport {
    /// Source payload bytes inspected.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Exact candidate payload bytes.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Aggregate strict field visits across rewrite phases.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate bounded rewrite work.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nesting observed across rewrite phases.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Aggregate repeated-reference visits.
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }

    /// Candidate output allocation events.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Bytes retained by the candidate.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary scratch bytes.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether the candidate differs from the source.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    /// Input protobuf payload exceeded its ceiling.
    InputBytes { observed: usize, maximum: usize },
    /// Candidate protobuf payload exceeded its ceiling.
    OutputBytes { observed: usize, maximum: usize },
    /// Strict field visits exceeded their ceiling.
    Fields { observed: usize, maximum: usize },
    /// Traversal work exceeded its ceiling.
    WorkBytes { observed: usize, maximum: usize },
    /// Protobuf nesting exceeded its ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Repeated references exceeded their ceiling.
    References { observed: usize, maximum: usize },
}

/// Strict wire, semantic, or finite-resource failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Limit(WireResourceLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    Allocation { amount: usize },
    Projection,
}

impl DecodeError {
    /// Return a typed finite-limit failure, when applicable.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<WireResourceLimit> {
        match self.kind {
            DecodeErrorKind::Limit(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return a failed output reservation amount, when applicable.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            _ => None,
        }
    }

    /// Return the duplicate known field, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Return a stable canonicality reason, when applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            _ => None,
        }
    }

    const fn limit(limit: WireResourceLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Limit(limit),
        }
    }

    const fn missing_required(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::MissingRequired(field),
        }
    }

    const fn duplicate_singular(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateSingular(field),
        }
    }

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Limit(WireResourceLimit::InputBytes { observed, maximum }) => write!(
                formatter,
                "Pages section-template input is {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::OutputBytes { observed, maximum }) => write!(
                formatter,
                "Pages section-template output is {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::Fields { observed, maximum }) => write!(
                formatter,
                "Pages section-template visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::WorkBytes { observed, maximum }) => write!(
                formatter,
                "Pages section-template requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "Pages section-template reached nesting {observed}; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::References { observed, maximum }) => write!(
                formatter,
                "Pages section-template visited {observed} references; maximum is {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => write!(formatter, "duplicate {field}"),
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::Allocation { amount } => {
                write!(
                    formatter,
                    "cannot allocate {amount} section-template output bytes"
                )
            },
            DecodeErrorKind::Projection => {
                formatter.write_str("section-template strict projection disagrees with Buffa")
            },
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        Self {
            kind: DecodeErrorKind::Wire(error),
        }
    }
}

#[cfg(test)]
mod tests;
