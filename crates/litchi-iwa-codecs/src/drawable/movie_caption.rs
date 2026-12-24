//! Strict hidden Buffa projection for Pages movie caption metadata.
//!
//! The selected path is the bounded `TSA.CaptionInfoArchive` inheritance
//! chain used by Pages movie title/caption validation. A handwritten wire pass
//! owns framing, singularity, canonical scalar, and resource checks before a
//! hidden Buffa lazy view is forced. Unknown source fields remain opaque and
//! caller-owned, so this module never materializes or rewrites them.

use std::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "../input.rs"]
mod input;
use input::{take_exact, take_varint};

mod read;
pub use read::decode_caption_info;
use read::{Budget, decode_caption_info_with_budget, validate_decode_input};

mod rewrite;
#[cfg(test)]
use rewrite::{measure_caption_info, reserve_output, rewrite_caption_info_into};
pub use rewrite::{rewrite_caption_info, rewrite_caption_info_with_report};

mod wire;
use wire::{
    ParseItem, decode_int32, next_strict_field, parse_strict_field, require_canonical_bool,
    require_canonical_int32,
};

const CAPTION_INFO_SUPER_FIELD: u32 = 1;
const CAPTION_INFO_PLACEMENT_FIELD: u32 = 2;
const CAPTION_INFO_KIND_FIELD: u32 = 3;
const SHAPE_INFO_SUPER_FIELD: u32 = 1;
const SHAPE_INFO_DEPRECATED_STORAGE_FIELD: u32 = 2;
const SHAPE_INFO_OWNED_STORAGE_FIELD: u32 = 4;
const SHAPE_INFO_IS_TEXT_BOX_FIELD: u32 = 6;
const SHAPE_SUPER_FIELD: u32 = 1;
const SHAPE_STYLE_FIELD: u32 = 2;
const DRAWABLE_PARENT_FIELD: u32 = 2;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const MAX_RECURSION_LIMIT: u32 = 64;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Explicit finite resource policy for one Pages movie-caption payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    initial_recursion_limit: u32,
}

impl DecodeOptions {
    /// Build a finite bytes/fields/work/nesting policy.
    #[must_use]
    pub const fn new(
        max_message_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        recursion_limit: u32,
    ) -> Self {
        Self {
            max_message_bytes,
            max_output_bytes: max_message_bytes,
            max_fields,
            max_work_bytes,
            recursion_limit,
            initial_recursion_limit: recursion_limit,
        }
    }

    /// Replace the candidate-output ceiling used by caption-info rewrites.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace the source/candidate message-byte ceiling used by readback.
    #[must_use]
    pub const fn with_max_message_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Build a conservative policy from one known source length.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(4).max(1),
            // Caption rewrites charge source validation, sizing, emission,
            // and candidate readback against one aggregate budget. The
            // selected inheritance chain revisits nested envelopes in each
            // pass, so a 16x source cap can reject an otherwise valid
            // bounded rewrite by a few bytes.
            bytes.saturating_mul(32).max(1),
            8,
        )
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
        let recursion_limit = self
            .recursion_limit
            .checked_sub(1)
            .ok_or_else(|| budget.recursion_limit_exceeded())?;
        Ok(Self {
            recursion_limit,
            ..self
        })
    }
}

/// Generated-free semantic facts from one caption-info payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CaptionInfoSnapshot {
    parent_identifier: u64,
    deprecated_storage_identifier: Option<u64>,
    owned_storage_identifier: Option<u64>,
    is_text_box: Option<bool>,
    style_identifier: Option<u64>,
    placement_identifier: Option<u64>,
    child_info_kind: Option<i32>,
}

impl CaptionInfoSnapshot {
    /// Required parent drawable identifier.
    #[must_use]
    pub const fn parent_identifier(self) -> u64 {
        self.parent_identifier
    }

    /// Optional legacy storage identifier.
    #[must_use]
    pub const fn deprecated_storage_identifier(self) -> Option<u64> {
        self.deprecated_storage_identifier
    }

    /// Optional owned text-storage identifier.
    #[must_use]
    pub const fn owned_storage_identifier(self) -> Option<u64> {
        self.owned_storage_identifier
    }

    /// Optional native text-box marker, preserving field presence.
    #[must_use]
    pub const fn is_text_box(self) -> Option<bool> {
        self.is_text_box
    }

    /// Optional private shape-style identifier.
    #[must_use]
    pub const fn style_identifier(self) -> Option<u64> {
        self.style_identifier
    }

    /// Optional caption-placement identifier.
    #[must_use]
    pub const fn placement_identifier(self) -> Option<u64> {
        self.placement_identifier
    }

    /// Optional native caption/title kind, including unknown enum values.
    #[must_use]
    pub const fn child_info_kind(self) -> Option<i32> {
        self.child_info_kind
    }
}

/// Failure from strict Pages movie-caption preflight or the hidden Buffa
/// projection.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    MessageByteLimit { observed: usize, maximum: usize },
    RecursionLimit { observed: u32, maximum: u32 },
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
        let DecodeErrorKind::MissingRequired(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Return the duplicated singular schema field, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        let DecodeErrorKind::DuplicateSingular(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Return the stable canonical-wire failure reason, when applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        let DecodeErrorKind::NonCanonical(reason) = self.kind else {
            return None;
        };
        Some(reason)
    }

    /// Return the observed/configured message-byte ceiling, when applicable.
    #[must_use]
    pub const fn message_byte_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::MessageByteLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Return the observed/configured recursion ceiling, when applicable.
    #[must_use]
    pub const fn recursion_limit_values(&self) -> Option<(u32, u32)> {
        let DecodeErrorKind::RecursionLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Return the observed/configured field ceiling, when applicable.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::FieldLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Return the observed/configured work ceiling, when applicable.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::WorkLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Return the observed/configured candidate-output ceiling, when applicable.
    #[must_use]
    pub const fn output_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::OutputLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Return the requested output allocation when it could not be reserved.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        let DecodeErrorKind::Allocation { amount } = self.kind else {
            return None;
        };
        Some(amount)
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

    const fn message_byte_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::MessageByteLimit { observed, maximum },
        }
    }

    const fn recursion_limit(observed: u32, maximum: u32) -> Self {
        Self {
            kind: DecodeErrorKind::RecursionLimit { observed, maximum },
        }
    }

    const fn field_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::FieldLimit { observed, maximum },
        }
    }

    const fn work_limit(observed: usize, maximum: usize) -> Self {
        Self {
            kind: DecodeErrorKind::WorkLimit { observed, maximum },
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
            DecodeErrorKind::MissingRequired(field) => {
                write!(formatter, "missing required field {field}")
            },
            DecodeErrorKind::DuplicateSingular(field) => {
                write!(formatter, "duplicate singular field {field}")
            },
            DecodeErrorKind::NonCanonical(reason) => {
                write!(formatter, "non-canonical protobuf representation: {reason}")
            },
            DecodeErrorKind::MessageByteLimit { observed, maximum } => write!(
                formatter,
                "Pages movie-caption projection byte limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::RecursionLimit { observed, maximum } => write!(
                formatter,
                "Pages movie-caption projection recursion limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::FieldLimit { observed, maximum } => write!(
                formatter,
                "Pages movie-caption projection visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::WorkLimit { observed, maximum } => write!(
                formatter,
                "Pages movie-caption projection requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::OutputLimit { observed, maximum } => write!(
                formatter,
                "Pages movie-caption rewrite output limit exceeded: observed {observed}, maximum {maximum}"
            ),
            DecodeErrorKind::Allocation { amount } => write!(
                formatter,
                "cannot allocate Pages movie-caption rewrite output for {amount} bytes"
            ),
            DecodeErrorKind::Projection => formatter.write_str(
                "Pages movie-caption strict preflight disagrees with the Buffa projection",
            ),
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

/// Reference remapping accepted by the raw-preserving caption-info writer.
///
/// The pairs are interpreted as `old identifier -> new identifier`. Identifiers
/// absent from the slice remain unchanged. The caller owns the mapping storage;
/// no generated archive or map is materialized by the codec.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CaptionInfoWrite<'mapping> {
    remap: &'mapping [(u64, u64)],
}

impl<'mapping> CaptionInfoWrite<'mapping> {
    /// Build a reference remap from borrowed identifier pairs.
    #[must_use]
    pub const fn new(remap: &'mapping [(u64, u64)]) -> Self {
        Self { remap }
    }

    fn identifier(self, current: u64) -> u64 {
        self.remap
            .iter()
            .find_map(|(old, new)| (*old == current).then_some(*new))
            .unwrap_or(current)
    }
}

/// Exact accounting for one successful caption-info rewrite.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    input_bytes: usize,
    output_bytes: usize,
    references_rewritten: usize,
}

impl RewriteReport {
    /// Number of source payload bytes inspected.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Number of candidate payload bytes produced.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Number of selected reference identifiers changed.
    #[must_use]
    pub const fn references_rewritten(self) -> usize {
        self.references_rewritten
    }
}

#[cfg(test)]
mod tests;
