//! Private-type Buffa projection and opaque validator for Keynote transitions.
//!
//! Strict handwritten parsing establishes singularity, wire types, and
//! canonical encodings before Buffa observes a selected transition field.
//! Buffa then supplies a bounded borrowed lazy-view cross-check. Opaque native
//! color and path payloads use the same strict parser without publishing a
//! generated or semantic wire model. The source bytes remain the only
//! preservation and rewrite representation.

use std::{fmt, str};

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "input.rs"]
mod input;
use input::{take_exact, take_varint};

mod read;
#[cfg(test)]
use read::preflight_slide_transition;
use read::validate_decode_input;
pub use read::{decode_slide_node_has_transition, decode_slide_transition};

mod opaque;
pub use opaque::{validate_opaque_color, validate_opaque_path};

mod wire;
use wire::{
    StrictField, StrictFields, decode_int32, mark_singular, require_canonical_bool,
    require_canonical_int32, utf8,
};

const SLIDE_TRANSITION_FIELD: u32 = 4;
const TRANSITION_ATTRIBUTES_FIELD: u32 = 2;
const ATTRIBUTES_ANIMATION_FIELD: u32 = 8;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Finite resource profile for a single Keynote slide-transition payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
}

impl DecodeOptions {
    /// Build an explicit finite profile for one preflighted slide payload.
    #[must_use]
    pub const fn new(max_message_bytes: usize, recursion_limit: u32) -> Self {
        Self {
            max_message_bytes,
            max_fields: max_message_bytes,
            max_work_bytes: max_message_bytes.saturating_mul(8),
            recursion_limit,
        }
    }

    /// Override the exact field and strict-plus-projection work ceilings.
    #[must_use]
    pub const fn with_resource_limits(mut self, max_fields: usize, max_work_bytes: usize) -> Self {
        self.max_fields = max_fields;
        self.max_work_bytes = max_work_bytes;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            // Unknown fields stay in caller-owned source and this projection
            // does not retain them, but Buffa must still be permitted to skip
            // a finite number of future native fields. Every field consumes at
            // least one source byte, so the message-byte cap is a hard upper
            // bound on this count without allocating an unknown-field vector.
            .with_unknown_field_limit(self.max_message_bytes)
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

/// Borrowed, generated-type-free Keynote slide-transition projection.
///
/// The required native transition envelope is always represented. Every
/// optional scalar preserves source presence rather than applying Keynote's UI
/// defaults; `settings.animation == None` is the legacy/no-modern-animation
/// state.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct SlideTransitionSnapshot<'source> {
    /// Modern transition settings inside the required native envelope.
    pub settings: TransitionSettingsSnapshot<'source>,
}

/// Modern `KN.TransitionAttributesArchive` fields.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct TransitionSettingsSnapshot<'source> {
    /// Whether any deprecated database transition field (1--7) is present.
    ///
    /// Those fields remain opaque because modern editing must not normalize or
    /// silently erase a legacy-only transition representation.
    pub has_legacy_database_fields: bool,
    /// Optional detailed animation settings.
    pub animation: Option<AnimationSnapshot<'source>>,
    /// Native custom twist (`field 9`).
    pub custom_twist: Option<f32>,
    /// Native mosaic size (`field 10`).
    pub custom_mosaic_size: Option<u32>,
    /// Native mosaic type (`field 11`).
    pub custom_mosaic_type: Option<u32>,
    /// Native bounce setting (`field 12`).
    pub custom_bounce: Option<bool>,
    /// Native magic-move unmatched-object fade setting (`field 13`).
    pub custom_magic_move_fade_unmatched_objects: Option<bool>,
    /// Native timing-curve enum discriminant, including unknown values.
    pub custom_timing_curve: Option<i32>,
    /// Native text-delivery enum discriminant, including unknown values.
    pub custom_text_delivery_type: Option<i32>,
    /// Native motion-blur setting (`field 17`).
    pub custom_motion_blur: Option<bool>,
    /// Native travel distance (`field 18`).
    pub custom_travel_distance: Option<f32>,
}

/// All selected `KN.AnimationAttributesArchive` fields.
///
/// Color and path-source values are opaque, borrowed nested protobuf payloads.
/// They are intentionally not decoded or re-encoded by this projection.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct AnimationSnapshot<'source> {
    pub animation_type: Option<&'source str>,
    pub effect: Option<&'source str>,
    pub duration: Option<f64>,
    pub direction: Option<u32>,
    pub delay: Option<f64>,
    pub is_automatic: Option<bool>,
    pub color: Option<&'source [u8]>,
    pub custom_effect_timing_curve_1: Option<&'source [u8]>,
    pub custom_effect_timing_curve_2: Option<&'source [u8]>,
    pub custom_effect_timing_curve_3: Option<&'source [u8]>,
    pub random_number_seed: Option<u32>,
    pub custom_detail: Option<f64>,
    pub custom_effect_timing_curve_theme_name_1: Option<&'source str>,
    pub custom_effect_timing_curve_theme_name_2: Option<&'source str>,
    pub custom_effect_timing_curve_theme_name_3: Option<&'source str>,
    pub writing_direction_is_rtl: Option<bool>,
}

/// Failure from strict Keynote transition preflight or the hidden projection.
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
    Resource(WireResourceLimit),
    Field { observed: usize, maximum: usize },
    Work { observed: usize, maximum: usize },
    Projection,
}

/// Content-free byte or nesting resource failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    Bytes { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
}

impl DecodeError {
    fn recursion_limit() -> Self {
        buffa::DecodeError::RecursionLimitExceeded.into()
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

    const fn resource(limit: WireResourceLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Resource(limit),
        }
    }

    /// Exact byte/nesting limit observation, when applicable.
    #[must_use]
    pub const fn wire_resource_limit(&self) -> Option<WireResourceLimit> {
        if let DecodeErrorKind::Resource(x) = self.kind {
            Some(x)
        } else {
            None
        }
    }

    /// Exact observed and allowed field count, when applicable.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        if let DecodeErrorKind::Field { observed, maximum } = self.kind {
            Some((observed, maximum))
        } else {
            None
        }
    }

    /// Exact observed and allowed work bytes, when applicable.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        if let DecodeErrorKind::Work { observed, maximum } = self.kind {
            Some((observed, maximum))
        } else {
            None
        }
    }

    /// Singular known field repeated in the source, when applicable.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::Resource(_)
            | DecodeErrorKind::Field { .. }
            | DecodeErrorKind::Work { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Required known field absent in the source, when applicable.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::NonCanonical(_)
            | DecodeErrorKind::Resource(_)
            | DecodeErrorKind::Field { .. }
            | DecodeErrorKind::Work { .. }
            | DecodeErrorKind::Projection => None,
        }
    }

    /// Stable explanation for canonicality failures.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            DecodeErrorKind::Wire(_)
            | DecodeErrorKind::MissingRequired(_)
            | DecodeErrorKind::DuplicateSingular(_)
            | DecodeErrorKind::Resource(_)
            | DecodeErrorKind::Field { .. }
            | DecodeErrorKind::Work { .. }
            | DecodeErrorKind::Projection => None,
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
            DecodeErrorKind::Resource(WireResourceLimit::Bytes { .. }) => {
                formatter.write_str("Keynote slide-transition byte limit exceeded")
            },
            DecodeErrorKind::Resource(WireResourceLimit::Nesting { .. }) => {
                formatter.write_str("Keynote slide-transition nesting limit exceeded")
            },
            DecodeErrorKind::Field { observed, maximum } => {
                write!(formatter, "visited {observed} fields; maximum is {maximum}")
            },
            DecodeErrorKind::Work { observed, maximum } => write!(
                formatter,
                "requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Projection => formatter.write_str(
                "Keynote slide-transition strict preflight disagrees with Buffa projection",
            ),
        }
    }
}

impl std::error::Error for DecodeError {}

impl From<buffa::DecodeError> for DecodeError {
    fn from(error: buffa::DecodeError) -> Self {
        match error {
            buffa::DecodeError::MessageTooLarge | buffa::DecodeError::RecursionLimitExceeded => {
                Self::projection()
            },
            error => Self {
                kind: DecodeErrorKind::Wire(error),
            },
        }
    }
}

struct Budget {
    fields: usize,
    work: usize,
    scanned_bytes: usize,
    max_fields: usize,
    max_work: usize,
}
impl Budget {
    const fn new(options: DecodeOptions) -> Self {
        Self {
            fields: 0,
            work: 0,
            scanned_bytes: 0,
            max_fields: options.max_fields,
            max_work: options.max_work_bytes,
        }
    }
    fn charge(&mut self, source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
        let work = source
            .len()
            .checked_mul(2)
            .and_then(|cost| self.work.checked_add(cost))
            .ok_or_else(DecodeError::projection)?;
        if work > self.max_work {
            return Err(DecodeError {
                kind: DecodeErrorKind::Work {
                    observed: work,
                    maximum: self.max_work,
                },
            });
        }
        self.work = work;
        for field in StrictFields::new(source, options.recursion_limit) {
            let _ = field?;
            let observed = self
                .fields
                .checked_add(1)
                .ok_or_else(DecodeError::projection)?;
            if observed > self.max_fields {
                return Err(DecodeError {
                    kind: DecodeErrorKind::Field {
                        observed,
                        maximum: self.max_fields,
                    },
                });
            }
            self.fields = observed;
        }
        Ok(())
    }

    fn charge_opaque(&mut self, source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
        let observed = self.scanned_bytes.saturating_add(source.len());
        if observed > options.max_message_bytes {
            return Err(DecodeError::resource(WireResourceLimit::Bytes {
                observed,
                maximum: options.max_message_bytes,
            }));
        }
        self.scanned_bytes = observed;
        self.charge(source, options)
    }
}

#[cfg(test)]
mod tests;
