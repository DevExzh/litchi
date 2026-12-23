//! Strict borrowed Keynote slide-background fill codec.
//!
//! A slide style stores its background as a complete `TSD.FillArchive`.
//! This module owns the wire boundary for that payload: known proto2 fields
//! are checked for canonical framing, singularity, finite values, required
//! nested values, and bounded resource use before a hidden Buffa lazy view is
//! forced.  The source slice remains authoritative for every rewrite.  In
//! particular, gradient/image branches and unknown extension fields are never
//! converted into generated owned messages.

use core::fmt;

use buffa::DecodeOptions as BuffaDecodeOptions;

mod read;
pub use read::{decode_slide_background, decode_slide_background_with_report};
use read::{find_root_payload, parse_gradient_stop};

mod rewrite;
#[cfg(test)]
use rewrite::{
    append_fixed32_field, append_length_field, append_varint, append_varint_field,
    same_color_value, try_vec, try_vec_bounded,
};
pub use rewrite::{rewrite_slide_background, rewrite_slide_background_with_report};
use rewrite::{validate_color_write, validate_gradient_write};

mod wire;
use wire::{
    Budget, angle_float, bounded_float, next_field, unique_bit, unique_bit_u8, unique_float,
};

mod measure;
use measure::{count_rewrite_allocations, measure_write_output_len};

const FILL_COLOR_FIELD: u32 = 1;
const FILL_GRADIENT_FIELD: u32 = 2;
const FILL_IMAGE_FIELD: u32 = 3;
const COLOR_MODEL_FIELD: u32 = 1;
const COLOR_RED_FIELD: u32 = 3;
const COLOR_GREEN_FIELD: u32 = 4;
const COLOR_BLUE_FIELD: u32 = 5;
const COLOR_ALPHA_FIELD: u32 = 6;
const COLOR_CYAN_FIELD: u32 = 7;
const COLOR_MAGENTA_FIELD: u32 = 8;
const COLOR_YELLOW_FIELD: u32 = 9;
const COLOR_BLACK_FIELD: u32 = 10;
const COLOR_WHITE_FIELD: u32 = 11;
const COLOR_SPACE_FIELD: u32 = 12;
const GRADIENT_TYPE_FIELD: u32 = 1;
const GRADIENT_STOP_FIELD: u32 = 2;
const GRADIENT_OPACITY_FIELD: u32 = 3;
const GRADIENT_ADVANCED_FIELD: u32 = 4;
const GRADIENT_ANGLE_FIELD: u32 = 5;
const GRADIENT_TRANSFORM_FIELD: u32 = 6;
const STOP_COLOR_FIELD: u32 = 1;
const STOP_FRACTION_FIELD: u32 = 2;
const STOP_INFLECTION_FIELD: u32 = 3;
const ANGLE_RADIANS_FIELD: u32 = 2;
const TRANSFORM_START_FIELD: u32 = 1;
const TRANSFORM_END_FIELD: u32 = 2;
const TRANSFORM_SIZE_FIELD: u32 = 3;
const IMAGE_DATABASE_DATA_FIELD: u32 = 1;
const IMAGE_TECHNIQUE_FIELD: u32 = 2;
const IMAGE_TINT_FIELD: u32 = 3;
const IMAGE_SIZE_FIELD: u32 = 4;
const IMAGE_DATABASE_ORIGINAL_FIELD: u32 = 5;
const IMAGE_DATA_FIELD: u32 = 6;
const IMAGE_ORIGINAL_DATA_FIELD: u32 = 7;
const IMAGE_UNTAGGED_FIELD: u32 = 8;
const IMAGE_REFERENCE_COLOR_FIELD: u32 = 9;
const RESOURCE_IDENTIFIER_FIELD: u32 = 1;
const POINT_X_FIELD: u32 = 1;
const POINT_Y_FIELD: u32 = 2;
const SIZE_WIDTH_FIELD: u32 = 1;
const SIZE_HEIGHT_FIELD: u32 = 2;
const RGB_MODEL: i32 = 1;
const SRGB_SPACE: i32 = 1;
const P3_SPACE: i32 = 2;
const MAX_RECURSION_LIMIT: u32 = 64;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;

/// Finite resource profile for one complete native fill payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
}

impl DecodeOptions {
    /// Build an explicit finite profile.
    #[must_use]
    pub const fn new(max_message_bytes: usize, recursion_limit: u32) -> Self {
        Self {
            max_message_bytes,
            max_fields: max_message_bytes,
            max_work_bytes: max_message_bytes.saturating_mul(8),
            recursion_limit,
        }
    }

    /// Build a conservative profile for a borrowed source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        // A valid gradient is scanned once per nested preflight, once by the
        // stop iterator, and once again by the projection cross-check.  The
        // handwritten budget charges each pass at two bytes per source byte;
        // eight source lengths is therefore too tight for a real gradient.
        // Keep this convenience profile finite but leave enough headroom for
        // the complete strict/projection traversal.  Callers with a shared
        // aggregate budget should continue to use `new` plus
        // `with_resource_limits`.
        Self::new(bytes, 16).with_resource_limits(bytes, bytes.saturating_mul(16))
    }

    /// Override exact aggregate field and work ceilings.
    #[must_use]
    pub const fn with_resource_limits(mut self, max_fields: usize, max_work_bytes: usize) -> Self {
        self.max_fields = max_fields;
        self.max_work_bytes = max_work_bytes;
        self
    }

    fn buffa(self) -> BuffaDecodeOptions {
        BuffaDecodeOptions::new()
            .with_max_message_size(self.max_message_bytes)
            .with_unknown_field_limit(self.max_message_bytes)
            .with_element_memory_limit(crate::lazy_view_element_memory_limit(
                self.max_message_bytes,
            ))
            .with_recursion_limit(self.recursion_limit)
    }
}

/// RGB color space understood by the native Keynote fill writer.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RgbSpace {
    Srgb,
    DisplayP3,
}

/// Primitive validated color used by solid and gradient writes.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ColorWrite {
    pub red: f32,
    pub green: f32,
    pub blue: f32,
    pub alpha: f32,
    pub rgb_space: RgbSpace,
}

impl ColorWrite {
    #[must_use]
    pub const fn new(red: f32, green: f32, blue: f32, alpha: f32, rgb_space: RgbSpace) -> Self {
        Self {
            red,
            green,
            blue,
            alpha,
            rgb_space,
        }
    }
}

/// Gradient kind written by the native Keynote host.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum GradientKind {
    Linear,
    Radial,
}

/// One native gradient stop. Values use the exact fraction/inflection
/// scalars consumed by `TSD.GradientArchive`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct GradientStopWrite {
    pub color: ColorWrite,
    pub fraction: f32,
    pub inflection: f32,
}

/// Typed gradient write, encoded with the same fields as Keynote's native
/// gradient writer. The stop slice is borrowed for the duration of rewrite.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct GradientWrite<'source> {
    pub kind: GradientKind,
    pub stops: &'source [GradientStopWrite],
    pub opacity: f32,
    pub advanced: bool,
    pub angle_radians: f32,
}

/// Typed replacement accepted by the raw-preserving fill codec.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum BackgroundWrite<'source> {
    /// Emit an explicit empty `TSD.FillArchive` (native “No Fill”).
    Clear,
    /// Replace with a native RGB solid color.
    Solid(ColorWrite),
    /// Replace with a native linear/radial gradient.
    Gradient(GradientWrite<'source>),
    /// Validate and install an already encoded fill payload verbatim.
    Raw(&'source [u8]),
}

/// Borrowed RGB values selected from a native color message.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ColorSnapshot {
    pub model: i32,
    pub red: Option<f32>,
    pub green: Option<f32>,
    pub blue: Option<f32>,
    pub alpha: Option<f32>,
    pub cyan: Option<f32>,
    pub magenta: Option<f32>,
    pub yellow: Option<f32>,
    pub black: Option<f32>,
    pub white: Option<f32>,
    pub rgb_space: Option<i32>,
}

/// Borrowed gradient scalars. Stops are re-read from `raw` by
/// [`GradientSnapshot::stops`], so
/// decoding this snapshot never allocates a repeated generated view.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct GradientSnapshot<'source> {
    pub raw: &'source [u8],
    pub gradient_type: Option<i32>,
    pub opacity: Option<f32>,
    pub advanced: Option<bool>,
    pub angle_radians: Option<f32>,
    pub transform: Option<&'source [u8]>,
}

/// One borrowed gradient stop yielded by [`GradientSnapshot::stops`].
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct GradientStopSnapshot {
    pub color: Option<ColorSnapshot>,
    pub fraction: Option<f32>,
    pub inflection: Option<f32>,
}

/// Borrowed iterator over repeated gradient stop payloads.
pub struct GradientStops<'source> {
    input: &'source [u8],
    options: DecodeOptions,
}

impl<'source> Iterator for GradientStops<'source> {
    type Item = Result<GradientStopSnapshot, DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            let field = match next_field(&mut self.input) {
                Ok(Some(field)) => field,
                Ok(None) => return None,
                Err(error) => return Some(Err(error)),
            };
            if field.number != GRADIENT_STOP_FIELD {
                continue;
            }
            let payload = match field.bytes() {
                Ok(payload) => payload,
                Err(error) => return Some(Err(error)),
            };
            return Some(parse_gradient_stop(payload, self.options));
        }
    }
}

impl<'source> GradientSnapshot<'source> {
    /// Iterate validated native gradient stops without retaining a vector.
    #[must_use]
    pub fn stops(self, options: DecodeOptions) -> GradientStops<'source> {
        GradientStops {
            input: self.raw,
            options,
        }
    }
}

/// Borrowed image-fill scalars and validated resource identifiers.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ImageSnapshot<'source> {
    pub raw: &'source [u8],
    pub database_image_identifier: Option<u64>,
    pub technique: Option<i32>,
    pub tint: Option<ColorSnapshot>,
    pub fill_size: Option<SizeSnapshot>,
    pub database_original_identifier: Option<u64>,
    pub image_identifier: Option<u64>,
    pub original_image_identifier: Option<u64>,
    pub interprets_untagged_image_data_as_generic: Option<bool>,
    pub reference_color: Option<ColorSnapshot>,
}

/// Required finite native point/size values selected by a fill transform.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct SizeSnapshot {
    pub width: f32,
    pub height: f32,
}

/// Borrowed classification of one complete native `TSD.FillArchive`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum BackgroundSnapshot<'source> {
    None {
        raw: &'source [u8],
    },
    Solid {
        raw: &'source [u8],
        color: ColorSnapshot,
    },
    Gradient {
        raw: &'source [u8],
        gradient: GradientSnapshot<'source>,
    },
    Image {
        raw: &'source [u8],
        image: ImageSnapshot<'source>,
    },
    Opaque {
        raw: &'source [u8],
    },
}

impl<'source> BackgroundSnapshot<'source> {
    /// Return the exact caller-owned fill bytes accepted by the codec.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        match self {
            Self::None { raw }
            | Self::Solid { raw, .. }
            | Self::Gradient { raw, .. }
            | Self::Image { raw, .. }
            | Self::Opaque { raw } => raw,
        }
    }
}

/// Finite counters for one strict scan and its bounded projection checks.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeReport {
    pub input_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
}

/// Finite counters for one source-preserving rewrite and strict readback.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RewriteReport {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub fields: usize,
    pub work_bytes: usize,
    pub max_depth: u32,
    pub changed: bool,
    /// Handwritten output-buffer reservations; generated Buffa internals are
    /// intentionally outside this counter.
    pub allocations: usize,
}

struct OutputMeasure {
    bytes: usize,
    scan_bytes: usize,
}

/// Byte or nesting resource failure from strict preflight.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum WireResourceLimit {
    Bytes { observed: usize, maximum: usize },
    Nesting { observed: u32, maximum: u32 },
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
    Allocation { requested: usize },
    Projection,
}

/// Strict wire, semantic, projection, or resource failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    kind: DecodeErrorKind,
}

impl DecodeError {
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

    const fn resource(limit: WireResourceLimit) -> Self {
        Self {
            kind: DecodeErrorKind::Resource(limit),
        }
    }

    const fn projection() -> Self {
        Self {
            kind: DecodeErrorKind::Projection,
        }
    }

    /// Return byte/nesting resource detail when applicable.
    #[must_use]
    pub const fn wire_resource_limit(&self) -> Option<WireResourceLimit> {
        match self.kind {
            DecodeErrorKind::Resource(limit) => Some(limit),
            _ => None,
        }
    }

    /// Return exact observed and allowed field counts when applicable.
    #[must_use]
    pub const fn field_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Field { observed, maximum } => Some((observed, maximum)),
            _ => None,
        }
    }

    /// Return exact observed and allowed work bytes when applicable.
    #[must_use]
    pub const fn work_limit_values(&self) -> Option<(usize, usize)> {
        match self.kind {
            DecodeErrorKind::Work { observed, maximum } => Some((observed, maximum)),
            _ => None,
        }
    }

    /// Return the requested allocation when a fallible rewrite buffer could
    /// not be reserved.
    #[must_use]
    pub const fn allocation_requested(&self) -> Option<usize> {
        match self.kind {
            DecodeErrorKind::Allocation { requested } => Some(requested),
            _ => None,
        }
    }

    /// Return the selected duplicate field description.
    #[must_use]
    pub const fn duplicate_singular_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::DuplicateSingular(field) => Some(field),
            _ => None,
        }
    }

    /// Return the selected missing required field description.
    #[must_use]
    pub const fn missing_required_field(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::MissingRequired(field) => Some(field),
            _ => None,
        }
    }

    /// Return a stable canonicality explanation.
    #[must_use]
    pub const fn noncanonical_reason(&self) -> Option<&'static str> {
        match self.kind {
            DecodeErrorKind::NonCanonical(reason) => Some(reason),
            _ => None,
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
                formatter.write_str("Keynote slide-background byte limit exceeded")
            },
            DecodeErrorKind::Resource(WireResourceLimit::Nesting { .. }) => {
                formatter.write_str("Keynote slide-background nesting limit exceeded")
            },
            DecodeErrorKind::Field { observed, maximum } => {
                write!(formatter, "visited {observed} fields; maximum is {maximum}")
            },
            DecodeErrorKind::Work { observed, maximum } => write!(
                formatter,
                "requires {observed} work bytes; maximum is {maximum}"
            ),
            DecodeErrorKind::Allocation { requested } => {
                write!(formatter, "could not reserve {requested} bytes")
            },
            DecodeErrorKind::Projection => formatter.write_str(
                "Keynote slide-background strict preflight disagrees with Buffa projection",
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

#[cfg(test)]
mod tests;
