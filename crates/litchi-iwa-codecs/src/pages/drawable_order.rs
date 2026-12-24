//! Strict borrowed routing for `TP.DrawablesZOrderArchive`.
//!
//! The archive contains a repeated field of complete `TSP.Reference` messages.
//! This codec projects only their semantic identifiers, while retaining the
//! caller-owned source bytes as the preservation authority.  Rewrites accept
//! an exact identifier permutation and replace only each required identifier;
//! optional reference fields, unknown fields/groups, field order, and all
//! unrelated root bytes are copied verbatim.

use core::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
use read::scan_order;
pub use read::{
    decode_drawable_order, decode_drawable_order_with_report, decode_drawables_z_order,
    decode_drawables_z_order_with_report,
};

mod rewrite;
use rewrite::has_identifier_before;
pub use rewrite::{
    rewrite_drawable_order, rewrite_drawable_order_with_report, rewrite_drawables_z_order,
    rewrite_drawables_z_order_with_report,
};
#[cfg(test)]
use wire::{output_allocations, reset_output_allocations};

mod budget;
use budget::{Budget, canonical_varint_len};

#[path = "reference_wire.rs"]
mod wire;
use wire::{
    next_field, require_canonical_bool, require_canonical_int32, reserve_output, validate_input,
};

mod iter;
use iter::{
    UnmeteredValue, find_reference_field, parse_unmetered_field, parse_unmetered_reference,
};

const DRAWABLES_FIELD: u32 = 1;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const ROOT_DEPTH: u32 = 1;
const REFERENCE_DEPTH: u32 = 2;
const MAX_RECURSION_LIMIT: u32 = 64;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Finite limits for one complete drawable-order payload or rewrite.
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
            bytes.saturating_mul(16).max(1),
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
    /// Required nonzero drawable identifier.
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    /// Optional deprecated type, preserving proto2 presence.
    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    /// Optional deprecated external marker, preserving proto2 presence.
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

/// Borrowed complete drawable-order projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DrawableOrderSnapshot<'source> {
    source: &'source [u8],
    references: usize,
}

impl<'source> DrawableOrderSnapshot<'source> {
    /// Exact source payload bytes retained by the snapshot contract.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    /// Number of repeated `drawables` references.
    #[must_use]
    pub const fn len(self) -> usize {
        self.references
    }

    /// Whether the order contains no drawable references.
    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.references == 0
    }

    /// Borrow complete references in their source order without allocating.
    #[must_use]
    pub fn references(self) -> ReferenceIter<'source> {
        ReferenceIter {
            remaining: self.source,
            yielded: 0,
            maximum: self.references,
        }
    }

    /// Borrow only identifiers in source order without allocating.
    #[must_use]
    pub fn identifiers(self) -> IdentifierIter<'source> {
        IdentifierIter {
            references: self.references(),
        }
    }
}

/// Allocation-free iterator over complete borrowed references.
#[derive(Debug, Clone, Copy)]
pub struct ReferenceIter<'source> {
    remaining: &'source [u8],
    yielded: usize,
    maximum: usize,
}

impl<'source> Iterator for ReferenceIter<'source> {
    type Item = ReferenceSnapshot<'source>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.yielded >= self.maximum {
            return None;
        }
        while !self.remaining.is_empty() {
            let field = parse_unmetered_field(&mut self.remaining).ok()??;
            if field.number != DRAWABLES_FIELD {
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

/// Allocation-free iterator over drawable identifiers.
#[derive(Debug, Clone, Copy)]
pub struct IdentifierIter<'source> {
    references: ReferenceIter<'source>,
}

impl<'source> Iterator for IdentifierIter<'source> {
    type Item = u64;

    fn next(&mut self) -> Option<Self::Item> {
        self.references.next().map(ReferenceSnapshot::identifier)
    }
}

/// Borrowed exact identifier permutation requested by a rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DrawableOrderWrite<'identifiers> {
    identifiers: &'identifiers [u64],
}

impl<'identifiers> DrawableOrderWrite<'identifiers> {
    /// Construct an exact permutation request.
    #[must_use]
    pub const fn new(identifiers: &'identifiers [u64]) -> Self {
        Self { identifiers }
    }

    /// Requested identifiers in back-to-front order.
    #[must_use]
    pub const fn identifiers(self) -> &'identifiers [u64] {
        self.identifiers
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

    /// Handwritten allocations performed by the decode.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Bytes retained by the returned output/snapshot contract.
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

/// Exact consumption report for a source-authoritative rewrite.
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

    /// Aggregate strict field visits across all rewrite passes.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate bounded work across all rewrite passes.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum nesting observed across all passes.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Aggregate repeated-reference visits across all passes.
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }

    /// Output-buffer allocation events.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Bytes retained by the returned candidate.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary scratch bytes allocated by this codec.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether at least one identifier changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Typed finite resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    /// Input protobuf payload exceeded its configured ceiling.
    InputBytes { observed: usize, maximum: usize },
    /// Candidate protobuf payload exceeded its configured ceiling.
    OutputBytes { observed: usize, maximum: usize },
    /// Strict field visits exceeded their configured ceiling.
    Fields { observed: usize, maximum: usize },
    /// Traversal work exceeded its configured ceiling.
    WorkBytes { observed: usize, maximum: usize },
    /// Nesting exceeded its configured ceiling.
    Nesting { observed: u32, maximum: u32 },
    /// Repeated references exceeded their configured ceiling.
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
    DuplicateIdentifier(u64),
    InvalidPermutation,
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

    /// Return the failed output reservation amount, when applicable.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            _ => None,
        }
    }

    /// Return the duplicated identifier, when applicable.
    #[must_use]
    pub const fn duplicate_identifier(&self) -> Option<u64> {
        match self.kind {
            DecodeErrorKind::DuplicateIdentifier(identifier) => Some(identifier),
            _ => None,
        }
    }

    /// Whether the supplied permutation is not an exact unique source order.
    #[must_use]
    pub const fn is_invalid_permutation(&self) -> bool {
        matches!(self.kind, DecodeErrorKind::InvalidPermutation)
    }

    const fn limit(limit: WireResourceLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Limit(limit),
        }
    }

    const fn invalid_permutation() -> Self {
        Self {
            kind: DecodeErrorKind::InvalidPermutation,
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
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

    const fn duplicate_identifier_error(identifier: u64) -> Self {
        Self {
            kind: DecodeErrorKind::DuplicateIdentifier(identifier),
        }
    }

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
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
                "Pages drawable-order input is {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::OutputBytes { observed, maximum }) => write!(
                formatter,
                "Pages drawable-order output is {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::Fields { observed, maximum }) => write!(
                formatter,
                "Pages drawable-order visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::WorkBytes { observed, maximum }) => write!(
                formatter,
                "Pages drawable-order requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "Pages drawable-order reached nesting {observed}; maximum is {maximum}"
            ),
            DecodeErrorKind::Limit(WireResourceLimit::References { observed, maximum }) => write!(
                formatter,
                "Pages drawable-order visited {observed} references; maximum is {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => write!(formatter, "duplicate {field}"),
            DecodeErrorKind::DuplicateIdentifier(identifier) => {
                write!(formatter, "duplicate drawable identifier {identifier}")
            },
            DecodeErrorKind::InvalidPermutation => {
                formatter.write_str("drawable-order identifiers are not an exact permutation")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::Allocation { amount } => {
                write!(
                    formatter,
                    "cannot allocate {amount} drawable-order output bytes"
                )
            },
            DecodeErrorKind::Projection => {
                formatter.write_str("drawable-order strict projection disagrees with Buffa")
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
