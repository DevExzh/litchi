//! Bounded, source-borrowing wire seams for the Keynote media lifecycle graph.
//!
//! The native `KN.SlideArchive`, `KN.BuildArchive`, and
//! `KN.BuildChunkArchive` messages are larger than the small graph needed by a
//! media duplicate/remove transaction.  This module deliberately projects only
//! the reference and UUID edges used by that transaction.  A strict handwritten
//! pass still walks every field (including unknown groups), while a hidden
//! Buffa lazy view cross-checks the selected fields without materialising a
//! generated repeated collection.  The input bytes remain the preservation
//! authority: rewrites copy every untouched field span verbatim and replace
//! only selected canonical scalar edges.
//!
//! No package identity, object archive, UUID registry, movie title/caption
//! graph, or data-map ownership rule belongs here.  The Keynote package owner
//! supplies those witnesses and publishes a candidate only after its package
//! transaction has validated them.

use core::{fmt, mem::size_of};

use buffa::DecodeOptions as BuffaDecodeOptions;

mod rewrite;
#[cfg(test)]
use rewrite::validate_slide_edit;
pub use rewrite::{
    PreparedSlideLifecycleRewrite, RewriteReport, prepare_slide_lifecycle_rewrite, rewrite_build,
    rewrite_build_chunk, rewrite_build_chunk_with_report, rewrite_build_with_report,
    rewrite_slide_lifecycle, rewrite_slide_lifecycle_with_report,
};
use rewrite::{charge_slide_lookup_work, find_remap, rewrite_report, should_remove};

mod read;
pub use read::{
    decode_build, decode_build_chunk, decode_build_chunk_with_report, decode_build_with_report,
    decode_slide_lifecycle, decode_slide_lifecycle_with_report,
};
use read::{parse_build, parse_build_chunk, parse_reference, parse_slide};

mod wire;
use wire::{
    Budget, Field, Parser, canonical_bool, canonical_int32, encoded_varint_len, validate_input,
};

mod emit;
use emit::{
    charge_rewrite_reserve, checked_add_output, emit_build, emit_build_chunk, emit_slide,
    emit_varint_field, ensure_output, measure_build, measure_build_chunk, measure_slide,
    reserve_output, varint_field_size,
};

/// Bounded lazy scalar seam for the native `KN.SlideNodeArchive` build cache.
#[doc(hidden)]
pub mod node_cache;

const MAX_RECURSION_LIMIT: u32 = 64;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

const SLIDE_STYLE_FIELD: u32 = 1;
const SLIDE_BUILDS_FIELD: u32 = 2;
const SLIDE_DEPRECATED_BUILD_CHUNKS_FIELD: u32 = 3;
const SLIDE_TRANSITION_FIELD: u32 = 4;
const SLIDE_OWNED_DRAWABLES_FIELD: u32 = 7;
const SLIDE_IN_DOCUMENT_FIELD: u32 = 19;
const SLIDE_DRAWABLES_Z_ORDER_FIELD: u32 = 42;
const SLIDE_BUILD_CHUNKS_FIELD: u32 = 43;
const TRANSITION_ATTRIBUTES_FIELD: u32 = 2;

const BUILD_DRAWABLE_FIELD: u32 = 1;
const BUILD_DELIVERY_FIELD: u32 = 2;
const BUILD_ATTRIBUTES_FIELD: u32 = 4;

const CHUNK_BUILD_FIELD: u32 = 1;
const CHUNK_AUTOMATIC_FIELD: u32 = 5;
const CHUNK_REFERENT_FIELD: u32 = 6;
const CHUNK_IDENTIFIER_FIELD: u32 = 7;
const CHUNK_BUILD_ID_FIELD: u32 = 8;
const CHUNK_IDENTIFIER_UUID_FIELD: u32 = 1;
const CHUNK_IDENTIFIER_INDEX_FIELD: u32 = 2;

const UUID_LOWER_FIELD: u32 = 1;
const UUID_UPPER_FIELD: u32 = 2;

const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;

/// Finite source, output, field, work, topology, and nesting limits for one
/// media-lifecycle operation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    max_references: usize,
    max_depth: u32,
}

impl DecodeOptions {
    /// Construct an explicit finite policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_references: usize,
        max_depth: u32,
    ) -> Self {
        Self {
            max_message_bytes,
            max_output_bytes,
            max_fields,
            max_work_bytes,
            max_references,
            max_depth,
        }
    }

    /// Construct a conservative operation-local policy from one borrowed
    /// source payload.  Callers handling untrusted package data should tighten
    /// these ceilings to their package semantic limits.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(2).max(1),
            bytes.saturating_mul(8).max(1),
            bytes.saturating_mul(32).max(1),
            bytes.saturating_mul(2).max(1),
            16,
        )
    }

    /// Maximum source message bytes.
    #[must_use]
    pub const fn max_message_bytes(self) -> usize {
        self.max_message_bytes
    }

    /// Maximum candidate output bytes.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
    }

    /// Maximum complete strict field visits.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }

    /// Maximum aggregate decoder and rewrite work bytes.
    #[must_use]
    pub const fn max_work_bytes(self) -> usize {
        self.max_work_bytes
    }

    /// Maximum references retained by one semantic list.
    #[must_use]
    pub const fn max_references(self) -> usize {
        self.max_references
    }

    /// Maximum supported protobuf nesting depth.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Set a source-byte ceiling.
    #[must_use]
    pub const fn with_max_message_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Set a candidate-output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Set a strict field ceiling.
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }

    /// Set an aggregate work ceiling.
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }

    /// Set a per-list reference ceiling.
    #[must_use]
    pub const fn with_max_references(mut self, maximum: usize) -> Self {
        self.max_references = maximum;
        self
    }

    /// Set the nesting ceiling.
    #[must_use]
    pub const fn with_max_depth(mut self, maximum: u32) -> Self {
        self.max_depth = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            // Unknown bytes stay source-owned by the handwritten pass, while
            // this finite allowance keeps the lazy parity view bounded.
            .with_unknown_field_limit(self.max_fields)
            // The sidecar has no repeated owned fields.
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.max_depth)
    }
}

/// A bounded resource classification returned by [`DecodeError`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Input or nested message bytes exceeded the source ceiling.
    Bytes { observed: usize, maximum: usize },
    /// Strict field visits exceeded the field ceiling.
    Fields { observed: usize, maximum: usize },
    /// Aggregate parser, Buffa, and rewrite work exceeded the work ceiling.
    Work { observed: usize, maximum: usize },
    /// Candidate output exceeded the output ceiling.
    OutputBytes { observed: usize, maximum: usize },
    /// A semantic repeated reference list exceeded its topology ceiling.
    References { observed: usize, maximum: usize },
    /// Configured or observed nesting exceeded the finite ceiling.
    Nesting { observed: u32, maximum: u32 },
}

/// A strict Keynote lifecycle decode or rewrite failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Resource(DecodeLimit),
    Missing(&'static str),
    Duplicate(&'static str),
    WrongWire(&'static str),
    NonCanonical(&'static str),
    Unsupported(&'static str),
    Projection,
    Allocation(&'static str),
}

impl DecodeError {
    const fn invalid() -> Self {
        Self {
            kind: DecodeErrorKind::Unsupported("invalid Keynote lifecycle wire"),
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

    const fn wrong_wire(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::WrongWire(field),
        }
    }

    const fn noncanonical(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::NonCanonical(reason),
        }
    }

    const fn unsupported(reason: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Unsupported(reason),
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    const fn allocation(resource: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation(resource),
        }
    }

    const fn limited(limit: DecodeLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Resource(limit),
        }
    }

    /// Return the bounded-resource classification, when applicable.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        match &self.kind {
            DecodeErrorKind::Resource(limit) => Some(*limit),
            _ => None,
        }
    }

    /// Return the duplicated known field, when applicable.
    #[must_use]
    pub const fn duplicate_field(&self) -> Option<&'static str> {
        match &self.kind {
            DecodeErrorKind::Duplicate(field) => Some(*field),
            _ => None,
        }
    }

    /// Return the unsupported topology reason, when applicable.
    #[must_use]
    pub const fn unsupported_reason(&self) -> Option<&'static str> {
        match &self.kind {
            DecodeErrorKind::Unsupported(reason) => Some(*reason),
            _ => None,
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Resource(DecodeLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "Keynote lifecycle wire bytes exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "Keynote lifecycle wire fields exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "Keynote lifecycle wire work exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::OutputBytes { observed, maximum }) => write!(
                formatter,
                "Keynote lifecycle output bytes exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::References { observed, maximum }) => write!(
                formatter,
                "Keynote lifecycle references exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(DecodeLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "Keynote lifecycle nesting exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Missing(field) => write!(formatter, "missing required field {field}"),
            DecodeErrorKind::Duplicate(field) => write!(formatter, "duplicate field {field}"),
            DecodeErrorKind::WrongWire(field) => write!(formatter, "wrong wire type for {field}"),
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::Unsupported(reason) => {
                write!(formatter, "unsupported topology: {reason}")
            },
            DecodeErrorKind::Projection => formatter.write_str(
                "Keynote lifecycle strict wire pass disagrees with the Buffa lazy projection",
            ),
            DecodeErrorKind::Allocation(resource) => {
                write!(formatter, "allocation failed for {resource}")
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

/// Exact resource consumption for a successful decode.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    allocations: usize,
    retained_bytes: usize,
    scratch_bytes: usize,
}

impl DecodeReport {
    /// Source bytes inspected by the operation.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Strict fields visited, including unknown fields and group contents.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate bounded work charged by the operation.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Greatest nesting depth observed.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Number of fallible owned allocations performed by the handwritten pass.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Source bytes retained by borrowed snapshots.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary scratch bytes charged by this operation.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Exact 128-bit UUID scalar pair used by a build chunk.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Uuid {
    lower: u64,
    upper: u64,
}

impl Uuid {
    /// Construct a UUID from its native scalar halves.
    #[must_use]
    pub const fn new(lower: u64, upper: u64) -> Self {
        Self { lower, upper }
    }

    /// Lower 64-bit half.
    #[must_use]
    pub const fn lower(self) -> u64 {
        self.lower
    }

    /// Upper 64-bit half.
    #[must_use]
    pub const fn upper(self) -> u64 {
        self.upper
    }
}

/// A borrowed native `TSP.Reference` edge.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Reference<'source> {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
    raw: &'source [u8],
}

impl<'source> Reference<'source> {
    /// Native object identifier.
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    /// Deprecated native type scalar, when present.
    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    /// Deprecated external-reference flag, when present.
    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }

    /// Exact source payload of this reference, excluding its enclosing field.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

/// A borrowed UUID edge.  The exact source payload is retained for callers
/// that need to preserve an untouched nested span.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct UuidSnapshot<'source> {
    uuid: Uuid,
    raw: &'source [u8],
}

impl<'source> UuidSnapshot<'source> {
    /// Parsed UUID halves.
    #[must_use]
    pub const fn uuid(self) -> Uuid {
        self.uuid
    }

    /// Exact source UUID payload.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }
}

/// Borrowed scalar facts from one complete `KN.SlideArchive` payload.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SlideLifecycleSnapshot<'source> {
    source: &'source [u8],
    style: Reference<'source>,
    in_document: bool,
    owned_drawables: Vec<Reference<'source>>,
    drawables_z_order: Vec<Reference<'source>>,
    builds: Vec<Reference<'source>>,
    build_chunks: Vec<Reference<'source>>,
}

impl<'source> SlideLifecycleSnapshot<'source> {
    /// Exact validated source payload.
    #[must_use]
    pub const fn source(&self) -> &'source [u8] {
        self.source
    }

    /// Slide style reference.
    #[must_use]
    pub const fn style(&self) -> Reference<'source> {
        self.style
    }

    /// Native `inDocument` value.
    #[must_use]
    pub const fn in_document(&self) -> bool {
        self.in_document
    }

    /// Owned drawables in source order.
    #[must_use]
    pub fn owned_drawables(&self) -> impl ExactSizeIterator<Item = Reference<'source>> + '_ {
        self.owned_drawables.iter().copied()
    }

    /// Drawable z-order references in source order.
    #[must_use]
    pub fn drawables_z_order(&self) -> impl ExactSizeIterator<Item = Reference<'source>> + '_ {
        self.drawables_z_order.iter().copied()
    }

    /// Build object references in source order.
    #[must_use]
    pub fn builds(&self) -> impl ExactSizeIterator<Item = Reference<'source>> + '_ {
        self.builds.iter().copied()
    }

    /// Build-chunk object references in source order.
    #[must_use]
    pub fn build_chunks(&self) -> impl ExactSizeIterator<Item = Reference<'source>> + '_ {
        self.build_chunks.iter().copied()
    }
}

/// Borrowed scalar facts from one `KN.BuildArchive` payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BuildLifecycleSnapshot<'source> {
    source: &'source [u8],
    drawable: Option<Reference<'source>>,
}

impl<'source> BuildLifecycleSnapshot<'source> {
    /// Exact validated source payload.
    #[must_use]
    pub const fn source(self) -> &'source [u8] {
        self.source
    }

    /// Drawable reference, when the build has one.
    #[must_use]
    pub const fn drawable(self) -> Option<Reference<'source>> {
        self.drawable
    }
}

/// Borrowed scalar facts from one `KN.BuildChunkArchive` payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BuildChunkLifecycleSnapshot<'source> {
    source: &'source [u8],
    build: Reference<'source>,
    chunk_identifier: Option<UuidSnapshot<'source>>,
    build_id: Option<UuidSnapshot<'source>>,
}

impl<'source> BuildChunkLifecycleSnapshot<'source> {
    /// Exact validated source payload.
    #[must_use]
    pub const fn source(self) -> &'source [u8] {
        self.source
    }

    /// Referenced build object.
    #[must_use]
    pub const fn build(self) -> Reference<'source> {
        self.build
    }

    /// Nested `buildChunkIdentifier` UUID, when present.
    #[must_use]
    pub const fn chunk_identifier(self) -> Option<UuidSnapshot<'source>> {
        self.chunk_identifier
    }

    /// Direct `buildId` UUID, when present.
    #[must_use]
    pub const fn build_id(self) -> Option<UuidSnapshot<'source>> {
        self.build_id
    }
}

/// One checked object-identifier rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct IdentifierRewrite {
    source: u64,
    target: u64,
}

impl IdentifierRewrite {
    /// Construct a source-to-target rewrite request.  Zero values are
    /// rejected when the request is prepared against a source payload.
    #[must_use]
    pub const fn new(source: u64, target: u64) -> Self {
        Self { source, target }
    }

    /// Source identifier.
    #[must_use]
    pub const fn source(self) -> u64 {
        self.source
    }

    /// Target identifier.
    #[must_use]
    pub const fn target(self) -> u64 {
        self.target
    }
}

/// One checked UUID rewrite request.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct UuidRewrite {
    source: Uuid,
    target: Uuid,
}

impl UuidRewrite {
    /// Construct a source-to-target UUID rewrite request.
    #[must_use]
    pub const fn new(source: Uuid, target: Uuid) -> Self {
        Self { source, target }
    }

    /// Source UUID.
    #[must_use]
    pub const fn source(self) -> Uuid {
        self.source
    }

    /// Target UUID.
    #[must_use]
    pub const fn target(self) -> Uuid {
        self.target
    }
}

/// Selector-free, bounded slide-list edit.  The Keynote owner resolves the
/// public slide selector and all package-wide object witnesses before passing
/// these compact wire edits.
#[derive(Debug, Clone, Copy)]
pub struct SlideLifecycleEdit<'edit> {
    remove_identifiers: &'edit [u64],
    remap_identifiers: &'edit [IdentifierRewrite],
    append_owned_drawables: &'edit [u64],
    append_drawables_z_order: &'edit [u64],
    append_builds: &'edit [u64],
    append_build_chunks: &'edit [u64],
}

impl<'edit> SlideLifecycleEdit<'edit> {
    /// Construct an empty edit.
    #[must_use]
    pub const fn empty() -> Self {
        Self {
            remove_identifiers: &[],
            remap_identifiers: &[],
            append_owned_drawables: &[],
            append_drawables_z_order: &[],
            append_builds: &[],
            append_build_chunks: &[],
        }
    }

    /// Set identifiers whose reference fields are removed from every selected
    /// slide list.
    #[must_use]
    pub const fn with_removed_identifiers(mut self, identifiers: &'edit [u64]) -> Self {
        self.remove_identifiers = identifiers;
        self
    }

    /// Set selected object-identifier rewrites applied to every selected slide
    /// reference list.
    #[must_use]
    pub const fn with_identifier_remaps(mut self, remaps: &'edit [IdentifierRewrite]) -> Self {
        self.remap_identifiers = remaps;
        self
    }

    /// Append owned drawable identifiers in native source order.
    #[must_use]
    pub const fn with_owned_drawables(mut self, identifiers: &'edit [u64]) -> Self {
        self.append_owned_drawables = identifiers;
        self
    }

    /// Append drawable z-order identifiers.
    #[must_use]
    pub const fn with_drawables_z_order(mut self, identifiers: &'edit [u64]) -> Self {
        self.append_drawables_z_order = identifiers;
        self
    }

    /// Append build object identifiers.
    #[must_use]
    pub const fn with_builds(mut self, identifiers: &'edit [u64]) -> Self {
        self.append_builds = identifiers;
        self
    }

    /// Append build-chunk object identifiers.
    #[must_use]
    pub const fn with_build_chunks(mut self, identifiers: &'edit [u64]) -> Self {
        self.append_build_chunks = identifiers;
        self
    }
}

/// Build payload rewrite request.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BuildLifecycleEdit {
    drawable: IdentifierRewrite,
}

impl BuildLifecycleEdit {
    /// Rewrite one build's drawable edge.
    #[must_use]
    pub const fn drawable(rewrite: IdentifierRewrite) -> Self {
        Self { drawable: rewrite }
    }
}

/// Build-chunk payload rewrite request.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BuildChunkLifecycleEdit {
    build: Option<IdentifierRewrite>,
    uuid: Option<UuidRewrite>,
}

impl BuildChunkLifecycleEdit {
    /// Construct an edit with no selected edges.
    #[must_use]
    pub const fn empty() -> Self {
        Self {
            build: None,
            uuid: None,
        }
    }

    /// Rewrite the referenced build object.
    #[must_use]
    pub const fn with_build(mut self, rewrite: IdentifierRewrite) -> Self {
        self.build = Some(rewrite);
        self
    }

    /// Rewrite both native UUID edges when present.
    #[must_use]
    pub const fn with_uuid(mut self, rewrite: UuidRewrite) -> Self {
        self.uuid = Some(rewrite);
        self
    }
}

#[cfg(test)]
mod tests;
