//! Strict borrowed projection for the shared iWork movie-caption edge.
//!
//! The selected path is deliberately only
//! `TSD.MovieArchive.super` -> `TSD.DrawableArchive.caption` ->
//! `TSP.Reference.identifier`.  The movie's extension fields, all unrelated
//! drawable fields, and all unknown source bytes remain caller-owned.

use std::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "../input.rs"]
mod input;
use input::{take_exact, take_varint};

mod read;
pub use read::{
    decode_movie_caption, decode_movie_caption_identifier, decode_movie_caption_with_report,
};
use read::{decode_movie_caption_with_budget, validate_decode_input};

mod rewrite;
#[cfg(test)]
use rewrite::{output_allocations, reset_output_allocations};
pub use rewrite::{rewrite_movie_caption, rewrite_movie_caption_with_report};

mod wire;
use wire::{
    Budget, ParseItem, next_strict_field, parse_strict_field, require_canonical_bool,
    require_canonical_int32,
};

const MOVIE_DRAWABLE_SUPER_FIELD: u32 = 1;
const DRAWABLE_TITLE_FIELD: u32 = 10;
const DRAWABLE_CAPTION_FIELD: u32 = 11;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MAX_RECURSION_LIMIT: u32 = 64;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Finite limits for one movie-caption payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_output_bytes: usize,
}

impl DecodeOptions {
    /// Build an explicit finite bytes/fields/work/nesting policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
    ) -> Self {
        Self {
            max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            max_output_bytes: max_message_bytes,
        }
    }

    /// Build a conservative profile from one known source length.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(4).max(1),
            bytes.saturating_mul(8).max(1),
            8,
        )
    }

    /// Replace the aggregate candidate-output ceiling used by rewrites.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(0)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }

    fn descend(self, budget: &Budget) -> Result<Self, DecodeError> {
        if self.recursion_limit <= 1 {
            return Err(budget.nesting_limit());
        }
        Ok(Self {
            recursion_limit: self.recursion_limit - 1,
            ..self
        })
    }
}

/// Borrowed semantic facts from one MovieArchive drawable payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MovieCaptionSnapshot {
    drawable: Option<DrawableCaptionSnapshot>,
}

impl MovieCaptionSnapshot {
    /// Whether the required MovieArchive drawable `super` envelope was present.
    #[must_use]
    pub const fn has_drawable(self) -> bool {
        self.drawable.is_some()
    }

    /// The nested caption object's identifier, preserving absent edges.
    #[must_use]
    pub fn caption_identifier(self) -> Option<u64> {
        match self.drawable {
            Some(drawable) => drawable.caption.map(|reference| reference.identifier),
            None => None,
        }
    }

    /// The nested title object's identifier, preserving an absent title edge.
    #[must_use]
    pub fn title_identifier(self) -> Option<u64> {
        match self.drawable {
            Some(drawable) => drawable.title.map(|reference| reference.identifier),
            None => None,
        }
    }
}

/// One of the two optional MovieArchive drawable reference edges.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MovieCaptionSlot {
    /// The drawable title edge (field 10).
    Title,
    /// The drawable caption edge (field 11).
    Caption,
}

impl MovieCaptionSlot {
    const fn field(self) -> u32 {
        match self {
            Self::Title => DRAWABLE_TITLE_FIELD,
            Self::Caption => DRAWABLE_CAPTION_FIELD,
        }
    }

    const fn name(self) -> &'static str {
        match self {
            Self::Title => "TSD.DrawableArchive.title",
            Self::Caption => "TSD.DrawableArchive.caption",
        }
    }

    fn identifier(self, snapshot: MovieCaptionSnapshot) -> Option<u64> {
        match self {
            Self::Title => snapshot.title_identifier(),
            Self::Caption => snapshot.caption_identifier(),
        }
    }
}

/// Requested identifier for one movie-caption reference rewrite.
///
/// The write is deliberately limited to the selected reference edge. It does
/// not locate a movie object, inspect the caption graph, or update archive
/// metadata; those invariants remain owned by the caller.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MovieCaptionWrite {
    slot: MovieCaptionSlot,
    identifier: u64,
}

impl MovieCaptionWrite {
    /// Build a reference-identifier update.
    #[must_use]
    pub const fn new(identifier: u64) -> Self {
        Self {
            slot: MovieCaptionSlot::Caption,
            identifier,
        }
    }

    /// Build a title-edge identifier update.
    #[must_use]
    pub const fn title(identifier: u64) -> Self {
        Self {
            slot: MovieCaptionSlot::Title,
            identifier,
        }
    }

    /// Build a caption-edge identifier update.
    #[must_use]
    pub const fn caption(identifier: u64) -> Self {
        Self::new(identifier)
    }

    /// Build an identifier update for an explicit slot.
    #[must_use]
    pub const fn for_slot(slot: MovieCaptionSlot, identifier: u64) -> Self {
        Self { slot, identifier }
    }

    /// Return the requested caption-object identifier.
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }

    /// Return the selected MovieArchive edge.
    #[must_use]
    pub const fn slot(self) -> MovieCaptionSlot {
        self.slot
    }

    const fn field(self) -> u32 {
        self.slot.field()
    }
}

/// Exact input/output accounting for one successful movie-caption rewrite.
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
    /// Source payload bytes inspected before the rewrite.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Candidate payload bytes produced by the rewrite.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Strict field visits across source, sizing, emission, and readback.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate bounded work charged by the complete rewrite transaction.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum protobuf nesting depth observed by the strict scanner.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Output-buffer allocation events owned by this handwritten codec.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Candidate bytes retained by the returned output.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary scratch bytes allocated by this codec.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }

    /// Whether the selected reference identifier changed.
    #[must_use]
    pub const fn changed(self) -> bool {
        self.changed
    }
}

/// Exact finite consumption of one strict movie-caption decode.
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
    /// Source payload bytes inspected by the decoder.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Alias for callers that use the source terminology.
    #[must_use]
    pub const fn source_bytes(self) -> usize {
        self.input_bytes
    }

    /// Strict field visits, including unknown fields and group contents.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate bounded work charged by the decoder.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Maximum protobuf nesting depth observed by the strict scanner.
    #[must_use]
    pub const fn max_depth(self) -> u32 {
        self.max_depth
    }

    /// Handwritten output allocations performed by the decoder.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Borrowed source bytes retained by the snapshot contract.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary scratch bytes allocated by the decoder.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct DrawableCaptionSnapshot {
    title: Option<ReferenceSnapshot>,
    caption: Option<ReferenceSnapshot>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct ReferenceSnapshot {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

/// A byte or nesting resource classification for [`DecodeError`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    /// The source or configured Buffa message-byte ceiling was exceeded.
    Bytes {
        /// Observed source/configured bytes.
        observed: usize,
        /// Applied byte ceiling.
        maximum: usize,
    },
    /// The configured or traversed protobuf nesting ceiling was exceeded.
    Nesting {
        /// Observed configured/depth value.
        observed: u32,
        /// Applied nesting ceiling.
        maximum: u32,
    },
}

/// Failure from strict movie-caption preflight or the hidden Buffa view.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    Resource(WireResourceLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    FieldLimit { observed: usize, maximum: usize },
    WorkLimit { observed: usize, maximum: usize },
    OutputLimit { observed: usize, maximum: usize },
    Allocation { amount: usize },
    Projection,
}

impl DecodeError {
    /// Return the missing required schema field, when applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            _ => None,
        }
    }

    /// Return the duplicated singular schema field, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Return the canonical-wire failure reason, when applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            _ => None,
        }
    }

    /// Return exact field-limit observations, when applicable.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::FieldLimit { observed, maximum } => Some((observed, maximum)),
            _ => None,
        }
    }

    /// Return exact work-limit observations, when applicable.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::WorkLimit { observed, maximum } => Some((observed, maximum)),
            _ => None,
        }
    }

    /// Return the exact candidate-output limit observation, when applicable.
    #[must_use]
    pub const fn output_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::OutputLimit { observed, maximum } => Some((observed, maximum)),
            _ => None,
        }
    }

    /// Return the requested output allocation, when it could not be reserved.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { amount } => Some(amount),
            _ => None,
        }
    }

    /// Return the exact byte/nesting resource failure, when applicable.
    #[must_use]
    pub const fn wire_resource_limit(&self) -> Option<WireResourceLimit> {
        match self.kind {
            DecodeErrorKind::Resource(limit) => Some(limit),
            _ => None,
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

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    const fn output_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::OutputLimit { observed, maximum },
        }
    }

    const fn allocation(amount: usize) -> Self {
        Self {
            kind: DecodeErrorKind::Allocation { amount },
        }
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::Resource(WireResourceLimit::Bytes { observed, maximum }) => write!(
                formatter,
                "iWork movie-caption projection byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Resource(WireResourceLimit::Nesting { observed, maximum }) => write!(
                formatter,
                "iWork movie-caption projection nesting limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::FieldLimit { observed, maximum } => write!(
                formatter,
                "iWork movie-caption projection visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::WorkLimit { observed, maximum } => write!(
                formatter,
                "iWork movie-caption projection requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::OutputLimit { observed, maximum } => write!(
                formatter,
                "iWork movie-caption rewrite produced {observed} bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Allocation { amount } => write!(
                formatter,
                "cannot allocate iWork movie-caption output for {amount} bytes"
            ),
            DecodeErrorKind::Projection => formatter.write_str(
                "iWork movie-caption strict preflight disagrees with the Buffa projection",
            ),
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        match error {
            buffa::DecodeError::MessageTooLarge => Self {
                kind: DecodeErrorKind::Resource(WireResourceLimit::Bytes {
                    observed: 0,
                    maximum: 0,
                }),
            },
            buffa::DecodeError::RecursionLimitExceeded => Self {
                kind: DecodeErrorKind::Resource(WireResourceLimit::Nesting {
                    observed: 0,
                    maximum: MAX_RECURSION_LIMIT,
                }),
            },
            other => Self {
                kind: DecodeErrorKind::Wire(other),
            },
        }
    }
}

#[cfg(test)]
mod tests;
