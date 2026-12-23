//! Strict, generated-free projection and source-preserving rewrite for the
//! Keynote `TSD.MovieArchive` geometry edge.
//!
//! The geometry transaction owns `MovieArchive.super.geometry.position` and
//! `.size`; the additive transform transaction owns the optional `flags` and
//! `angle` scalars.  Envelope framing and unknown fields remain raw source
//! bytes.  A hidden Buffa lazy view is used as an ingress cross-check;
//! generated types never cross this module's public boundary.

use std::{fmt, mem::size_of};

use buffa::DecodeOptions as BuffaDecodeOptions;

#[path = "media_varint.rs"]
mod media_varint;
use media_varint::{read_varint, varint_len};

mod rewrite;
use rewrite::validate_input;
pub use rewrite::{
    PreparedMovieGeometryRewrite, PreparedMoviePositionRewrite, PreparedMovieTransformRewrite,
    RewriteExecutionLimits, RewriteExecutionRequirements, RewriteOutput, RewriteReport,
    prepare_movie_geometry_rewrite, prepare_movie_position_rewrite,
    prepare_movie_transform_rewrite, rewrite_movie_geometry, rewrite_movie_position,
    rewrite_movie_transform,
};

mod read;
pub use read::{
    decode_movie_geometry, decode_movie_geometry_with_report, decode_movie_position,
    decode_movie_position_with_report, decode_movie_transform, decode_movie_transform_with_report,
};
use read::{
    force_buffa, optional_known, parse_transform, require_wire, scan_document,
    scan_document_position, scan_document_projection, unique_known,
};

mod wire;
use wire::{Budget, ParsedField, parse_message, parsed_fields_scratch_envelope};

mod limits;
use limits::{
    ScanAccounting, check_limits, combine_position_prepare_report, position_rewrite_requirements,
    residual_options, rewrite_requirements, scan_report,
};

mod measure;
use measure::{
    OutputMeasure, field_span, length_field_len, measure_output, measure_position_output,
    measure_transform_output, replace_length, replace_optional_fields_len,
};

mod emit;
use emit::{emit_position_rewrite, emit_rewrite, emit_transform_rewrite};

const MOVIE_SUPER_FIELD: u32 = 1;
const DRAWABLE_GEOMETRY_FIELD: u32 = 1;
const GEOMETRY_POSITION_FIELD: u32 = 1;
const GEOMETRY_SIZE_FIELD: u32 = 2;
const GEOMETRY_FLAGS_FIELD: u32 = 3;
const GEOMETRY_ANGLE_FIELD: u32 = 4;
const POINT_X_FIELD: u32 = 1;
const POINT_Y_FIELD: u32 = 2;
const SIZE_WIDTH_FIELD: u32 = 1;
const SIZE_HEIGHT_FIELD: u32 = 2;
const MAX_RECURSION: u32 = 64;

// These are logical operation-accounting units.  The strict scanner uses one
// fallibly-reserved `Vec<ParsedField>` for each message, while Buffa's lazy
// projection and the rewrite stages have additional bounded working buffers.
// Keep these envelopes deliberately conservative: allocator/RSS telemetry is
// not available at this neutral codec boundary.
const BUFFA_LOGICAL_ALLOCATIONS: usize = 2;
const TRANSFORM_EXECUTE_ALLOCATIONS: usize = 6;
const GEOMETRY_EXECUTE_ALLOCATIONS: usize = 10;
const POSITION_EXECUTE_ALLOCATIONS: usize = 8;
const CANDIDATE_SCAN_ALLOCATIONS: usize = 5 + BUFFA_LOGICAL_ALLOCATIONS;
const TRANSFORM_OUTPUT_BUFFERS: usize = 3;
const GEOMETRY_OUTPUT_BUFFERS: usize = 5;
const POSITION_OUTPUT_BUFFERS: usize = 5;

/// Finite limits for one geometry payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DecodeOptions {
    max_message_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    recursion_limit: u32,
    max_output_bytes: usize,
    max_allocations: usize,
    max_retained_bytes: usize,
    max_scratch_bytes: usize,
}

impl DecodeOptions {
    /// Construct a finite source/field/work/nesting policy.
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
            max_allocations: usize::MAX,
            max_retained_bytes: usize::MAX,
            max_scratch_bytes: usize::MAX,
        }
    }

    /// Construct a bounded convenience profile from one source payload.
    #[must_use]
    pub fn for_source(source: &[u8]) -> Self {
        let bytes = source.len().max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(8).max(1),
            bytes.saturating_mul(32).max(1),
            16,
        )
        .with_max_output_bytes(bytes.saturating_mul(2).max(1))
        // Prepared execution retains the source envelope plus the bounded
        // geometry/drawable/output staging buffers.  This is a logical peak
        // envelope, rather than an allocator or RSS measurement.
        .with_max_retained_bytes(bytes.saturating_mul(16).max(1))
        .with_max_scratch_bytes(
            bytes
                .saturating_mul(size_of::<ParsedField>())
                .saturating_mul(16)
                .max(1),
        )
    }

    /// Replace the source/input ceiling.
    #[must_use]
    pub const fn with_max_input_bytes(mut self, maximum: usize) -> Self {
        self.max_message_bytes = maximum;
        self
    }

    /// Replace the candidate-output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }

    /// Replace field/work ceilings.
    #[must_use]
    pub const fn with_resource_limits(mut self, fields: usize, work_bytes: usize) -> Self {
        self.max_fields = fields;
        self.max_work_bytes = work_bytes;
        self
    }

    /// Replace nesting ceiling.
    #[must_use]
    pub const fn with_recursion_limit(mut self, maximum: u32) -> Self {
        self.recursion_limit = maximum;
        self
    }

    /// Replace allocation ceiling used by prepared execution.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    /// Replace retained-byte ceiling used by prepared execution.
    #[must_use]
    pub const fn with_max_retained_bytes(mut self, maximum: usize) -> Self {
        self.max_retained_bytes = maximum;
        self
    }

    /// Replace scratch-byte ceiling used by prepared execution.
    #[must_use]
    pub const fn with_max_scratch_bytes(mut self, maximum: usize) -> Self {
        self.max_scratch_bytes = maximum;
        self
    }

    /// Return the source ceiling.
    #[must_use]
    pub const fn max_input_bytes(self) -> usize {
        self.max_message_bytes
    }

    /// Return the output ceiling.
    #[must_use]
    pub const fn max_output_bytes(self) -> usize {
        self.max_output_bytes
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
}

/// Resource axis rejected by a strict decode or prepared execution.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DecodeLimit {
    /// Input payload bytes.
    Bytes { observed: usize, maximum: usize },
    /// Strict field visits.
    Fields { observed: usize, maximum: usize },
    /// Strict scan work.
    Work { observed: usize, maximum: usize },
    /// Nested protobuf groups/messages.
    Nesting { observed: u32, maximum: u32 },
    /// Logical execution allocations.
    Allocations { observed: usize, maximum: usize },
    /// Retained candidate bytes.
    Retained { observed: usize, maximum: usize },
    /// Reserved scratch bytes.
    Scratch { observed: usize, maximum: usize },
    /// Candidate output bytes.
    Output { observed: usize, maximum: usize },
}

/// Strict geometry codec failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DecodeError {
    message: &'static str,
    limit: Option<DecodeLimit>,
}

impl DecodeError {
    const fn plain(message: &'static str) -> Self {
        Self {
            message,
            limit: None,
        }
    }

    const fn limited(limit: DecodeLimit) -> Self {
        Self {
            message: "movie geometry resource limit exceeded",
            limit: Some(limit),
        }
    }

    /// Return the typed resource limit, if this error is a limit refusal.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<DecodeLimit> {
        self.limit
    }

    /// Alias used by package adapters.
    #[must_use]
    pub const fn limit_kind(&self) -> Option<DecodeLimit> {
        self.limit
    }
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(self.message)
    }
}

impl std::error::Error for DecodeError {}

/// Validated finite point from `TSP.Point`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Point {
    x: f32,
    y: f32,
}

impl Point {
    /// Construct a finite point. Validation occurs when the value is written.
    #[must_use]
    pub const fn new(x: f32, y: f32) -> Self {
        Self { x, y }
    }

    #[must_use]
    pub const fn x(self) -> f32 {
        self.x
    }

    #[must_use]
    pub const fn y(self) -> f32 {
        self.y
    }
}

/// Validated positive finite size from `TSP.Size`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Size {
    width: f32,
    height: f32,
}

impl Size {
    /// Construct a positive finite size. Validation occurs when written.
    #[must_use]
    pub const fn new(width: f32, height: f32) -> Self {
        Self { width, height }
    }

    #[must_use]
    pub const fn width(self) -> f32 {
        self.width
    }

    #[must_use]
    pub const fn height(self) -> f32 {
        self.height
    }
}

/// Borrowed semantic geometry projection.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct MovieGeometrySnapshot {
    position: Point,
    size: Size,
}

impl MovieGeometrySnapshot {
    #[must_use]
    pub const fn position(self) -> Point {
        self.position
    }

    #[must_use]
    pub const fn size(self) -> Size {
        self.size
    }

    #[must_use]
    pub const fn x(self) -> f32 {
        self.position.x
    }

    #[must_use]
    pub const fn y(self) -> f32 {
        self.position.y
    }

    #[must_use]
    pub const fn width(self) -> f32 {
        self.size.width
    }

    #[must_use]
    pub const fn height(self) -> f32 {
        self.size.height
    }
}

/// Archive-free projection of the optional movie transform scalars.
///
/// `None` preserves the distinction between an absent protobuf field and an
/// explicit zero value.  The angle is the native wire value in degrees; no
/// range normalization is performed by this neutral codec.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct MovieTransformSnapshot {
    flags: Option<u32>,
    angle_degrees: Option<f32>,
}

impl MovieTransformSnapshot {
    /// Return the optional native reflection/transform bitfield.
    #[must_use]
    pub const fn flags(self) -> Option<u32> {
        self.flags
    }

    /// Return the optional native angle in degrees.
    #[must_use]
    pub const fn angle_degrees(self) -> Option<f32> {
        self.angle_degrees
    }

    /// Alias for callers that use the wire field's concise name.
    #[must_use]
    pub const fn angle(self) -> Option<f32> {
        self.angle_degrees
    }
}

/// One optional transform-field update.
///
/// `Preserve` copies the complete source field span, `Set` writes one
/// canonical known field, and `Clear` removes an existing known field.  A
/// clear of an absent field is an exact no-op.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum TransformField<T> {
    /// Leave the source field, including its presence and raw framing, alone.
    Preserve,
    /// Set an explicit canonical value.
    Set(T),
    /// Remove the field when it is present.
    Clear,
}

impl<T> TransformField<T> {
    /// Construct a preserve update.
    #[must_use]
    pub const fn preserve() -> Self {
        Self::Preserve
    }

    /// Construct a set update.
    #[must_use]
    pub const fn set(value: T) -> Self {
        Self::Set(value)
    }

    /// Construct a clear update.
    #[must_use]
    pub const fn clear() -> Self {
        Self::Clear
    }
}

/// Requested optional movie transform replacement.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct MovieTransformWrite {
    flags: TransformField<u32>,
    angle_degrees: TransformField<f32>,
}

impl MovieTransformWrite {
    /// Construct an exact replacement for both optional wire fields.
    ///
    /// `Some(value)` writes a present field and `None` clears that field.
    #[must_use]
    pub const fn new(flags: Option<u32>, angle_degrees: Option<f32>) -> Self {
        Self {
            flags: match flags {
                Some(value) => TransformField::Set(value),
                None => TransformField::Clear,
            },
            angle_degrees: match angle_degrees {
                Some(value) => TransformField::Set(value),
                None => TransformField::Clear,
            },
        }
    }

    /// Construct a write that preserves both optional fields.
    #[must_use]
    pub const fn preserve() -> Self {
        Self {
            flags: TransformField::Preserve,
            angle_degrees: TransformField::Preserve,
        }
    }

    /// Construct a write from explicit preserve/set/clear updates.
    #[must_use]
    pub const fn with_updates(
        flags: TransformField<u32>,
        angle_degrees: TransformField<f32>,
    ) -> Self {
        Self {
            flags,
            angle_degrees,
        }
    }

    /// Alias for [`Self::new`].
    #[must_use]
    pub const fn from_values(flags: Option<u32>, angle_degrees: Option<f32>) -> Self {
        Self::new(flags, angle_degrees)
    }

    /// Replace the flags field, or clear it when `None` is supplied.
    #[must_use]
    pub const fn with_flags(mut self, value: Option<u32>) -> Self {
        self.flags = match value {
            Some(value) => TransformField::Set(value),
            None => TransformField::Clear,
        };
        self
    }

    /// Replace the angle field, or clear it when `None` is supplied.
    #[must_use]
    pub const fn with_angle_degrees(mut self, value: Option<f32>) -> Self {
        self.angle_degrees = match value {
            Some(value) => TransformField::Set(value),
            None => TransformField::Clear,
        };
        self
    }

    /// Alias for [`Self::with_angle_degrees`].
    #[must_use]
    pub const fn with_angle(self, value: Option<f32>) -> Self {
        self.with_angle_degrees(value)
    }

    /// Set one explicit flags value.
    #[must_use]
    pub const fn set_flags(mut self, value: u32) -> Self {
        self.flags = TransformField::Set(value);
        self
    }

    /// Clear the flags field.
    #[must_use]
    pub const fn clear_flags(mut self) -> Self {
        self.flags = TransformField::Clear;
        self
    }

    /// Set one explicit angle value.
    #[must_use]
    pub const fn set_angle_degrees(mut self, value: f32) -> Self {
        self.angle_degrees = TransformField::Set(value);
        self
    }

    /// Alias for [`Self::set_angle_degrees`].
    #[must_use]
    pub const fn set_angle(mut self, value: f32) -> Self {
        self.angle_degrees = TransformField::Set(value);
        self
    }

    /// Clear the angle field.
    #[must_use]
    pub const fn clear_angle_degrees(mut self) -> Self {
        self.angle_degrees = TransformField::Clear;
        self
    }

    /// Alias for [`Self::clear_angle_degrees`].
    #[must_use]
    pub const fn clear_angle(mut self) -> Self {
        self.angle_degrees = TransformField::Clear;
        self
    }

    #[must_use]
    pub const fn flags_update(self) -> TransformField<u32> {
        self.flags
    }

    #[must_use]
    pub const fn angle_update(self) -> TransformField<f32> {
        self.angle_degrees
    }
}

/// Requested position/size replacement. Flags and angle are preserved raw.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct MovieGeometryWrite {
    position: Point,
    size: Size,
}

impl MovieGeometryWrite {
    /// Construct a replacement from semantic values.
    #[must_use]
    pub const fn new(position: Point, size: Size) -> Self {
        Self { position, size }
    }

    /// Construct a replacement from four native scalars.
    #[must_use]
    pub const fn from_values(x: f32, y: f32, width: f32, height: f32) -> Self {
        Self::new(Point::new(x, y), Size::new(width, height))
    }

    #[must_use]
    pub const fn position(self) -> Point {
        self.position
    }

    #[must_use]
    pub const fn size(self) -> Size {
        self.size
    }
}

/// Requested replacement for only `MovieArchive.super.geometry.position`.
///
/// The position transaction deliberately does not own the sibling `size`
/// field.  A source may omit that field, or retain an explicit zero size, and
/// the position rewrite preserves its complete source span either way.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct MoviePositionWrite {
    position: Point,
}

impl MoviePositionWrite {
    /// Construct a position replacement from a validated-on-write point.
    #[must_use]
    pub const fn new(position: Point) -> Self {
        Self { position }
    }

    /// Construct a position replacement from native coordinates.
    #[must_use]
    pub const fn from_values(x: f32, y: f32) -> Self {
        Self::new(Point::new(x, y))
    }

    /// Return the requested position.
    #[must_use]
    pub const fn position(self) -> Point {
        self.position
    }

    /// Return the requested x coordinate.
    #[must_use]
    pub const fn x(self) -> f32 {
        self.position.x
    }

    /// Return the requested y coordinate.
    #[must_use]
    pub const fn y(self) -> f32 {
        self.position.y
    }
}

/// Exact successful source accounting.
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
    pub const fn allocations(self) -> usize {
        self.allocations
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

#[cfg(test)]
mod tests;
