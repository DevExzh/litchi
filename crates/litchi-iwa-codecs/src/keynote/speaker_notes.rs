//! Strict hidden Buffa projection for Keynote speaker-note owners.
//!
//! A bounded raw-wire pass rejects ambiguous or non-canonical selected fields
//! before Buffa observes them. Buffa then supplies borrowed lazy-view
//! cross-checks for the slide's semantic note/title/body edges and the note's
//! storage edge. Unknown fields remain opaque in caller-owned source bytes and
//! are never retained or re-encoded by this module.

use std::{fmt, num::NonZeroU64};

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "../input.rs"]
mod input;
use input::{take_exact, take_varint};

#[path = "text_reference.rs"]
mod text_reference;
use text_reference::{
    force_reference_projection, next_strict_field, preflight_reference, skip_strict_group,
};

mod read;
use read::{Budget, projection};
pub use read::{
    decode_note_owner, decode_note_storage_reference, decode_slide_note_reference,
    decode_slide_notes_owner,
};

mod wire;
use wire::{
    ParseItem, StrictField, decode_int32, parse_strict_field, require_canonical_bool,
    require_canonical_int32,
};

const SLIDE_STYLE_FIELD: u32 = 1;
const SLIDE_TRANSITION_FIELD: u32 = 4;
const SLIDE_TITLE_PLACEHOLDER_FIELD: u32 = 5;
const SLIDE_BODY_PLACEHOLDER_FIELD: u32 = 6;
const SLIDE_NAME_FIELD: u32 = 10;
const SLIDE_IN_DOCUMENT_FIELD: u32 = 19;
const SLIDE_NUMBER_PLACEHOLDER_FIELD: u32 = 20;
const SLIDE_NOTE_FIELD: u32 = 27;
const TRANSITION_ATTRIBUTES_FIELD: u32 = 2;
const NOTE_STORAGE_FIELD: u32 = 1;
const REFERENCE_IDENTIFIER_FIELD: u32 = 1;
const REFERENCE_DEPRECATED_TYPE_FIELD: u32 = 2;
const REFERENCE_DEPRECATED_EXTERNAL_FIELD: u32 = 3;
const MAX_RECURSION_LIMIT: u32 = 64;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Explicit finite resource policy for one focused speaker-note projection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
}

impl DecodeOptions {
    /// Build a finite bytes/fields/work/nesting policy.
    ///
    /// Work charges both strict preflight and Buffa access for the root and
    /// every selected nested message that Buffa is forced to decode.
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
        }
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

    fn descend(self) -> Result<Self, DecodeError> {
        let recursion_limit = self
            .recursion_limit
            .checked_sub(1)
            .ok_or_else(DecodeError::recursion_limit)?;
        Ok(Self {
            recursion_limit,
            ..self
        })
    }
}

/// Exact generated-free projection of one `TSP.Reference`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ReferenceSnapshot {
    identifier: NonZeroU64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

impl ReferenceSnapshot {
    /// Native object identifier, proven non-zero by strict preflight.
    #[must_use]
    pub const fn identifier(self) -> NonZeroU64 {
        self.identifier
    }

    /// Deprecated native type hint, retained only for projection parity.
    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    /// Deprecated external-reference marker, retained for projection parity.
    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }
}

/// Borrowed generated-free owner facts from one `KN.SlideArchive`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SlideNotesOwnerSnapshot<'source> {
    style: ReferenceSnapshot,
    title_placeholder: Option<ReferenceSnapshot>,
    body_placeholder: Option<ReferenceSnapshot>,
    name: Option<&'source str>,
    in_document: bool,
    slide_number_placeholder: Option<ReferenceSnapshot>,
    note: Option<ReferenceSnapshot>,
}

impl<'source> SlideNotesOwnerSnapshot<'source> {
    /// Required slide-style edge, validated to preserve the slide envelope.
    #[must_use]
    pub const fn style(self) -> ReferenceSnapshot {
        self.style
    }

    /// Optional edge to the slide's semantic title placeholder.
    #[must_use]
    pub const fn title_placeholder(self) -> Option<ReferenceSnapshot> {
        self.title_placeholder
    }

    /// Optional edge to the slide's semantic body placeholder.
    #[must_use]
    pub const fn body_placeholder(self) -> Option<ReferenceSnapshot> {
        self.body_placeholder
    }

    /// Optional exact navigator name borrowed from source bytes.
    #[must_use]
    pub const fn name(self) -> Option<&'source str> {
        self.name
    }

    /// Required native in-document state.
    #[must_use]
    pub const fn in_document(self) -> bool {
        self.in_document
    }

    /// Optional edge to the slide-number placeholder owner.
    #[must_use]
    pub const fn slide_number_placeholder(self) -> Option<ReferenceSnapshot> {
        self.slide_number_placeholder
    }

    /// Optional edge to `KN.NoteArchive`.
    #[must_use]
    pub const fn note(self) -> Option<ReferenceSnapshot> {
        self.note
    }
}

/// Generated-free required storage edge from one `KN.NoteArchive`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct NoteOwnerSnapshot {
    contained_storage: ReferenceSnapshot,
}

impl NoteOwnerSnapshot {
    /// Required edge to the speaker-note `TSWP.StorageArchive`.
    #[must_use]
    pub const fn contained_storage(self) -> ReferenceSnapshot {
        self.contained_storage
    }
}

/// Failure from strict speaker-note owner preflight or Buffa cross-check.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

/// A content-free wire-resource classification for [`DecodeError`].
///
/// Values describe only configured limits and aggregate byte counts; they
/// never expose decoded protobuf field values or caller-owned source bytes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum WireResourceLimit {
    /// The input or configured message-byte ceiling could not be honored.
    ///
    /// `observed` is populated only when the complete input length was known
    /// at the point it exceeded `maximum`.
    Bytes {
        observed: Option<usize>,
        maximum: Option<usize>,
    },
    /// The configured or enforced protobuf nesting ceiling was exceeded.
    ///
    /// `observed` is populated only for an invalid configured ceiling; a
    /// decoder recursion failure does not reveal a trustworthy exact depth.
    Nesting {
        observed: Option<u32>,
        maximum: Option<u32>,
    },
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum DecodeErrorKind {
    Wire(buffa::DecodeError),
    WireResourceLimit(WireResourceLimit),
    MissingRequired(&'static str),
    DuplicateSingular(&'static str),
    NonCanonical(&'static str),
    ZeroIdentifier(&'static str),
    InvalidUtf8(&'static str),
    FieldLimit { observed: usize, maximum: usize },
    WorkLimit { observed: usize, maximum: usize },
    Projection,
}

impl DecodeError {
    fn recursion_limit() -> Self {
        Self::wire_resource_limit_error(WireResourceLimit::Nesting {
            observed: None,
            maximum: None,
        })
    }

    const fn wire_resource_limit_error(limit: WireResourceLimit) -> Self {
        Self {
            kind: DecodeErrorKind::WireResourceLimit(limit),
        }
    }

    fn with_recursion_limit_context(mut self, maximum: u32) -> Self {
        if let DecodeErrorKind::WireResourceLimit(WireResourceLimit::Nesting {
            observed,
            maximum: None,
        }) = self.kind
        {
            self.kind = DecodeErrorKind::WireResourceLimit(WireResourceLimit::Nesting {
                observed,
                maximum: Some(maximum),
            });
        }
        self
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

    const fn zero_identifier(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::ZeroIdentifier(field),
        }
    }

    const fn invalid_utf8(field: &'static str) -> Self {
        Self {
            kind: DecodeErrorKind::InvalidUtf8(field),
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

    /// Required schema field absent from source, when applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        let DecodeErrorKind::MissingRequired(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Repeated singular field, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        let DecodeErrorKind::DuplicateSingular(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Stable canonicality failure reason, when applicable.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        let DecodeErrorKind::NonCanonical(reason) = self.kind else {
            return None;
        };
        Some(reason)
    }

    /// Reference field carrying a forbidden zero identifier, when applicable.
    #[must_use]
    pub const fn zero_identifier_field(&self) -> Option<&'static str> {
        let DecodeErrorKind::ZeroIdentifier(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// UTF-8 string field rejected during raw preflight, when applicable.
    #[must_use]
    pub const fn invalid_utf8_field(&self) -> Option<&'static str> {
        let DecodeErrorKind::InvalidUtf8(field) = self.kind else {
            return None;
        };
        Some(field)
    }

    /// Observed and configured field counts for a field-limit failure.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::FieldLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Observed and configured work bytes for a work-limit failure.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        let DecodeErrorKind::WorkLimit { observed, maximum } = self.kind else {
            return None;
        };
        Some((observed, maximum))
    }

    /// Wire byte/nesting resource failure, independent of Buffa error text.
    ///
    /// This is intentionally content-free so format adapters can map trusted
    /// resource-policy failures without exposing raw decoder internals.
    #[must_use]
    pub const fn wire_resource_limit(&self) -> Option<WireResourceLimit> {
        let DecodeErrorKind::WireResourceLimit(limit) = self.kind else {
            return None;
        };
        Some(limit)
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            DecodeErrorKind::Wire(error) => error.fmt(formatter),
            DecodeErrorKind::WireResourceLimit(WireResourceLimit::Bytes { .. }) => {
                formatter.write_str("Keynote speaker-note wire byte limit exceeded")
            },
            DecodeErrorKind::WireResourceLimit(WireResourceLimit::Nesting { .. }) => {
                formatter.write_str("Keynote speaker-note wire nesting limit exceeded")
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
            DecodeErrorKind::ZeroIdentifier(field) => write!(formatter, "{field} is zero"),
            DecodeErrorKind::InvalidUtf8(field) => write!(formatter, "{field} is invalid UTF-8"),
            DecodeErrorKind::FieldLimit { observed, maximum } => write!(
                formatter,
                "Keynote speaker-note projection visited {observed} fields; maximum is {maximum}"
            ),
            DecodeErrorKind::WorkLimit { observed, maximum } => write!(
                formatter,
                "Keynote speaker-note projection requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Projection => formatter.write_str(
                "Keynote speaker-note strict preflight disagrees with the Buffa projection",
            ),
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        match error {
            buffa::DecodeError::MessageTooLarge => {
                Self::wire_resource_limit_error(WireResourceLimit::Bytes {
                    observed: None,
                    maximum: None,
                })
            },
            buffa::DecodeError::RecursionLimitExceeded => Self::recursion_limit(),
            error => Self {
                kind: DecodeErrorKind::Wire(error),
            },
        }
    }
}

#[cfg(test)]
mod tests;
