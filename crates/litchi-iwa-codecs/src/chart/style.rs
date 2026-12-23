//! Bounded wire codec for the generated property extensions of the TSCH
//! chart style archives, and the style-reference projection of a chart.
//!
//! Every chart owns eight style objects: the chart, legend, axis and series
//! style and non-style archives (`TSCH.Chart*StyleArchive`,
//! `TSCH.Chart*NonStyleArchive`). Their inspector properties are stored in a
//! generated extension (field 10000) whose message lives in
//! `TSCHArchives.GEN.proto`. This module reads and rewrites individual
//! properties of that extension directly on the wire:
//!
//! - [`decode`](crate::chart::style::decode) validates the outer framing and the extension once and
//!   returns borrowed [`Properties`](crate::chart::style::Properties);
//! - [`rewrite`](crate::chart::style::rewrite) applies a batch of [`Write`](crate::chart::style::Write) values and returns the candidate
//!   payload, borrowing the source when nothing changed.
//!
//! Byte semantics are those of the migration host's per-property patches: a
//! field present in the source is replaced in place (its key bytes, and its
//! length prefix when the length is unchanged, are kept); a cleared field is
//! removed; a missing field is appended to the end of the extension; a
//! missing extension is created, with its fields in field-number order, only
//! when the batch sets at least one value. Every unrelated byte, including
//! unknown fields, stays where it was.
//!
//! [`references`](crate::chart::style::references) projects the style and paragraph-style references of one
//! `TSCH.ChartDrawableArchive` payload without decoding its data grid, so the
//! shared chart engine can locate the objects it edits.
//!
//! The codec never resolves objects, allocates identifiers or touches an
//! archive; those belong to the format owners. Native field numbers are
//! exposed only through [`field`](crate::chart::style::field), for the owners' private adapters.

use std::borrow::Cow;
use std::cell::Cell;
use std::fmt;

mod wire;
use wire::locate_extension;
pub(crate) use wire::{
    Budget, Field, allocate, check_bytes, push_varint, read_varint, require_wire_type, singular,
    varint_len, visit_fields,
};

mod extension;
#[cfg(test)]
use extension::encode_field;
pub use extension::{Rewrite, rewrite};
pub(crate) use extension::{remove_field, replace_payload, replace_scalar};

mod links;
pub use links::{
    REFERENCE_LINES_FIELD, SparseReferences, StyleReferences, legend_frame, reference_lines,
    reference_requirements, references, references_with_report, rewrite_legend_frame,
    rewrite_reference_lines, rewrite_series_non_styles,
};

/// Field number of the generated property extension in every style archive.
pub const EXTENSION_FIELD: u32 = 10_000;

const WIRE_VARINT: u8 = 0;
const WIRE_FIXED64: u8 = 1;
const WIRE_LENGTH_DELIMITED: u8 = 2;
const WIRE_FIXED32: u8 = 5;
const MAX_FIELD_NUMBER: u64 = (1 << 29) - 1;
const HARD_MAX_BYTES: usize = 256 * 1024 * 1024;
const HARD_MAX_FIELDS: usize = 16 * 1024 * 1024;

/// Native field numbers of the generated extensions and of the chart
/// archive's style references.
pub mod field {
    /// `TSCH.Generated.ChartNonStyleArchive`.
    pub mod chart_non_style {
        /// `tschchartinfodefault3dintersetdepthgap` (float ratio).
        pub const SERIES_GAP_3D: u32 = 3;
        /// `tschchartinfodefault3drotation` (vector, degrees in X and Y).
        pub const ROTATION_3D: u32 = 4;
        /// `tschchartinfoarea3dscale` (vector).
        pub const AREA_SCALE_3D: u32 = 5;
        /// `tschchartinfobar3dscale` (vector).
        pub const BAR_SCALE_3D: u32 = 6;
        /// `tschchartinfocolumn3dscale` (vector).
        pub const COLUMN_SCALE_3D: u32 = 7;
        /// `tschchartinfoline3dscale` (vector).
        pub const LINE_SCALE_3D: u32 = 9;
        /// `tschchartinfopie3dscale` (vector).
        pub const PIE_SCALE_3D: u32 = 10;
        /// `tschchartinfodefaultpiestartangle` (float degrees).
        pub const PIE_START_ANGLE: u32 = 19;
        /// `tschchartinfodefaultinnerradius` (float fraction).
        pub const DONUT_INNER_RADIUS: u32 = 27;
        /// `tschchartinfodefaultradarstartangle` (float degrees).
        pub const RADAR_START_ANGLE: u32 = 29;
    }

    /// `TSCH.Generated.ChartStyleArchive`.
    pub mod chart_style {
        /// `tschchartinfodefaultroundedcornerradius` (float fraction).
        pub const ROUNDED_CORNER_RADIUS: u32 = 122;
        /// `tschchartinfodefaultroundedcornerouterendonly` (bool).
        pub const ROUNDED_CORNER_OUTER_END_ONLY: u32 = 123;
    }

    /// `TSCH.Generated.ChartSeriesNonStyleArchive`.
    pub mod series_non_style {
        /// `tschchartseriespie2_3labelexplosion` (legacy float).
        pub const PIE_LEGACY_LABEL_EXPLOSION: u32 = 16;
        /// `tschchartseriespiewedgeexplosion` (float fraction).
        pub const PIE_WEDGE_EXPLOSION: u32 = 63;
        /// `tschchartseriespielabelexplosion` (float percent).
        pub const PIE_LABEL_EXPLOSION: u32 = 147;
    }

    /// `TSCH.Chart3DVectorArchive` components (four required floats).
    pub mod vector {
        /// `x`.
        pub const X: u32 = 1;
        /// `y`.
        pub const Y: u32 = 2;
        /// `z`.
        pub const Z: u32 = 3;
        /// `w`.
        pub const W: u32 = 4;
    }
}

/// The eight TSCH style archives that carry a generated extension.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Archive {
    /// `TSCH.ChartStyleArchive` (5022).
    ChartStyle,
    /// `TSCH.ChartNonStyleArchive` (5023).
    ChartNonStyle,
    /// `TSCH.LegendStyleArchive` (5024).
    LegendStyle,
    /// `TSCH.LegendNonStyleArchive` (5025).
    LegendNonStyle,
    /// `TSCH.ChartAxisStyleArchive` (5026).
    AxisStyle,
    /// `TSCH.ChartAxisNonStyleArchive` (5027).
    AxisNonStyle,
    /// `TSCH.ChartSeriesStyleArchive` (5028).
    SeriesStyle,
    /// `TSCH.ChartSeriesNonStyleArchive` (5029).
    SeriesNonStyle,
}

impl Archive {
    /// Every archive, in message-type order.
    pub const ALL: [Self; 8] = [
        Self::ChartStyle,
        Self::ChartNonStyle,
        Self::LegendStyle,
        Self::LegendNonStyle,
        Self::AxisStyle,
        Self::AxisNonStyle,
        Self::SeriesStyle,
        Self::SeriesNonStyle,
    ];

    /// The IWA message type of this archive.
    #[must_use]
    pub const fn message_type(self) -> u32 {
        match self {
            Self::ChartStyle => 5_022,
            Self::ChartNonStyle => 5_023,
            Self::LegendStyle => 5_024,
            Self::LegendNonStyle => 5_025,
            Self::AxisStyle => 5_026,
            Self::AxisNonStyle => 5_027,
            Self::SeriesStyle => 5_028,
            Self::SeriesNonStyle => 5_029,
        }
    }

    /// The archive stored under an IWA message type.
    #[must_use]
    pub const fn from_message_type(message_type: u32) -> Option<Self> {
        match message_type {
            5_022 => Some(Self::ChartStyle),
            5_023 => Some(Self::ChartNonStyle),
            5_024 => Some(Self::LegendStyle),
            5_025 => Some(Self::LegendNonStyle),
            5_026 => Some(Self::AxisStyle),
            5_027 => Some(Self::AxisNonStyle),
            5_028 => Some(Self::SeriesStyle),
            5_029 => Some(Self::SeriesNonStyle),
            _ => None,
        }
    }
}

/// A `TSCH.Chart3DVectorArchive`: four floats, missing components read as 0.
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub struct Vector {
    /// `x` (field 1).
    pub x: f32,
    /// `y` (field 2).
    pub y: f32,
    /// `z` (field 3).
    pub z: f32,
    /// `w` (field 4).
    pub w: f32,
}

/// One property write of a [`rewrite`] batch.
///
/// The plain variants set (`Some`) or clear (`None`) one field. The
/// conditional variants carry the presence-dependent rules of the native
/// inspector properties, evaluated against the extension as the batch has
/// left it so far (an absent extension has every field absent).
#[derive(Debug, Clone, Copy, PartialEq)]
#[non_exhaustive]
pub enum Write<'a> {
    /// A `float` (fixed32) property.
    Float {
        /// Extension field number.
        field: u32,
        /// New value, or `None` to remove the field.
        value: Option<f32>,
    },
    /// A `bool` (varint) property.
    Bool {
        /// Extension field number.
        field: u32,
        /// New value, or `None` to remove the field.
        value: Option<bool>,
    },
    /// An `int32` (varint) property.
    Int32 {
        /// Extension field number.
        field: u32,
        /// New value, or `None` to remove the field.
        value: Option<i32>,
    },
    /// Set a `float` property, except when it is absent and `value ==
    /// default` (then nothing is written).
    FloatUnlessAbsentDefault {
        /// Extension field number.
        field: u32,
        /// New value.
        value: f32,
        /// The value an absent field reads as.
        default: f32,
    },
    /// Set a `bool` property, except when it is absent and `value ==
    /// default` (then nothing is written).
    BoolUnlessAbsentDefault {
        /// Extension field number.
        field: u32,
        /// New value.
        value: bool,
        /// The value an absent field reads as.
        default: bool,
    },
    /// A whole `TSCH.Chart3DVectorArchive` property, written with all four
    /// components.
    Vector {
        /// Extension field number.
        field: u32,
        /// New value, or `None` to remove the field.
        value: Option<Vector>,
    },
    /// When the vector is present, replace the given components and keep the
    /// others' bytes; when it is absent, write `absent` whole (or nothing).
    VectorComponents {
        /// Extension field number of the vector.
        field: u32,
        /// New `[x, y, z, w]` components; `None` keeps a component.
        components: [Option<f32>; 4],
        /// The whole vector to write when the field is absent.
        absent: Option<Vector>,
    },
    /// A message-typed property (a stroke or fill payload), replaced as a
    /// whole; `None` removes the field.
    Message {
        /// Extension field number.
        field: u32,
        /// The encoded message, or `None` to remove the field.
        value: Option<&'a [u8]>,
    },
    /// A message-typed property merged into a present field: the fields
    /// `schema` knows are replaced from `value` (singular messages
    /// recursively), unknown fields stay at every level; an absent field is
    /// set to `value`.
    MergeMessage {
        /// Extension field number.
        field: u32,
        /// The encoded replacement message.
        value: &'a [u8],
        /// The schema of the message's known fields.
        schema: &'static [merge::KnownField],
    },
    /// A depth stored as the `z` component of a scale vector: when the vector
    /// is present, `z = ratio * denominator` where the denominator is the
    /// stored `denominator` component ([`field::vector::X`] or
    /// [`field::vector::Y`]), which must be finite and positive; when it is
    /// absent, write `absent` whole (or nothing).
    VectorDepth {
        /// Extension field number of the scale vector.
        field: u32,
        /// The depth ratio.
        ratio: f32,
        /// The component the ratio is relative to.
        denominator: u32,
        /// The whole vector to write when the field is absent.
        absent: Option<Vector>,
    },
}

impl Write<'_> {
    const fn field(self) -> u32 {
        match self {
            Self::Float { field, .. }
            | Self::Bool { field, .. }
            | Self::Int32 { field, .. }
            | Self::FloatUnlessAbsentDefault { field, .. }
            | Self::BoolUnlessAbsentDefault { field, .. }
            | Self::Vector { field, .. }
            | Self::VectorComponents { field, .. }
            | Self::VectorDepth { field, .. }
            | Self::Message { field, .. }
            | Self::MergeMessage { field, .. } => field,
        }
    }

    const fn wire_type(self) -> u8 {
        match self {
            Self::Float { .. } | Self::FloatUnlessAbsentDefault { .. } => WIRE_FIXED32,
            Self::Bool { .. } | Self::Int32 { .. } | Self::BoolUnlessAbsentDefault { .. } => {
                WIRE_VARINT
            },
            Self::Vector { .. }
            | Self::VectorComponents { .. }
            | Self::VectorDepth { .. }
            | Self::Message { .. }
            | Self::MergeMessage { .. } => WIRE_LENGTH_DELIMITED,
        }
    }
}

/// What [`rewrite`] does with a generated extension its writes leave empty.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum EmptyExtension {
    /// Keep the empty extension field (the chart-level properties).
    #[default]
    Keep,
    /// Remove the extension field (the per-series label distances).
    Remove,
}

/// Finite resources a decode or rewrite may use.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Limits {
    max_bytes: usize,
    max_fields: usize,
}

impl Limits {
    /// The hard ceilings: 256 MiB payloads, 16 Mi field visits.
    pub const DEFAULT: Self = Self {
        max_bytes: HARD_MAX_BYTES,
        max_fields: HARD_MAX_FIELDS,
    };

    /// Replace the payload-byte ceiling (source and candidate).
    ///
    /// # Errors
    ///
    /// [`Error::InvalidLimit`] for 0 or a value above the hard ceiling.
    pub const fn with_max_bytes(mut self, maximum: usize) -> Result<Self, Error> {
        if maximum == 0 || maximum > HARD_MAX_BYTES {
            return Err(Error::InvalidLimit {
                kind: LimitKind::Bytes,
            });
        }
        self.max_bytes = maximum;
        Ok(self)
    }

    /// Replace the field-visit ceiling.
    ///
    /// # Errors
    ///
    /// [`Error::InvalidLimit`] for 0 or a value above the hard ceiling.
    pub const fn with_max_fields(mut self, maximum: usize) -> Result<Self, Error> {
        if maximum == 0 || maximum > HARD_MAX_FIELDS {
            return Err(Error::InvalidLimit {
                kind: LimitKind::Fields,
            });
        }
        self.max_fields = maximum;
        Ok(self)
    }

    /// The payload-byte ceiling.
    #[must_use]
    pub const fn max_bytes(self) -> usize {
        self.max_bytes
    }

    /// The field-visit ceiling.
    #[must_use]
    pub const fn max_fields(self) -> usize {
        self.max_fields
    }
}

impl Default for Limits {
    fn default() -> Self {
        Self::DEFAULT
    }
}

/// Actual bounded work observed by one codec operation.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct Report {
    input_bytes: usize,
    fields: usize,
    work_bytes: usize,
    allocations: usize,
}

impl Report {
    const fn plus(self, other: Self) -> Self {
        Self {
            input_bytes: self.input_bytes.saturating_add(other.input_bytes),
            fields: self.fields.saturating_add(other.fields),
            work_bytes: self.work_bytes.saturating_add(other.work_bytes),
            allocations: self.allocations.saturating_add(other.allocations),
        }
    }

    /// Source bytes scanned by the codec.
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    /// Wire fields visited by the codec.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate wire work charged by the codec.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Logical collection allocations performed by the codec.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
}

/// The resource a [`Error::Limit`] names.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// Source or candidate payload bytes.
    Bytes,
    /// Wire fields visited.
    Fields,
}

/// A codec failure.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Error {
    /// The payload is not valid protobuf wire data.
    Malformed {
        /// What is wrong.
        reason: &'static str,
    },
    /// A singular field occurs more than once.
    DuplicateField {
        /// Field number.
        field: u32,
    },
    /// A field has the wrong wire type for its schema.
    WireType {
        /// Field number.
        field: u32,
        /// Wire type the schema requires.
        expected: u8,
        /// Wire type found.
        found: u8,
    },
    /// A [`Write::VectorDepth`] found a stored scale vector whose
    /// denominator component is not finite and positive.
    InvalidScale {
        /// Extension field number of the vector.
        field: u32,
    },
    /// A write names field 0, the extension field itself, or a number above
    /// the protobuf maximum.
    InvalidField {
        /// Field number.
        field: u32,
    },
    /// A finite resource was exceeded.
    Limit {
        /// The resource.
        kind: LimitKind,
        /// Amount required.
        observed: usize,
        /// Configured maximum.
        maximum: usize,
    },
    /// A limit builder received 0 or a value above the hard ceiling.
    InvalidLimit {
        /// The resource.
        kind: LimitKind,
    },
    /// An output buffer could not be allocated.
    Allocation {
        /// Bytes requested.
        bytes: usize,
    },
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::Malformed { reason } => {
                write!(formatter, "malformed chart style payload: {reason}")
            },
            Self::DuplicateField { field } => {
                write!(formatter, "chart style field {field} occurs more than once")
            },
            Self::WireType {
                field,
                expected,
                found,
            } => write!(
                formatter,
                "chart style field {field} has wire type {found}; the schema requires {expected}"
            ),
            Self::InvalidScale { field } => write!(
                formatter,
                "chart style scale vector {field} has no finite positive depth denominator"
            ),
            Self::InvalidField { field } => {
                write!(
                    formatter,
                    "chart style field number {field} cannot be written"
                )
            },
            Self::Limit {
                kind,
                observed,
                maximum,
            } => write!(
                formatter,
                "chart style codec {kind:?} limit exceeded: {observed} > {maximum}"
            ),
            Self::InvalidLimit { kind } => {
                write!(
                    formatter,
                    "chart style codec {kind:?} limit is out of range"
                )
            },
            Self::Allocation { bytes } => {
                write!(
                    formatter,
                    "chart style codec could not allocate {bytes} bytes"
                )
            },
        }
    }
}

impl std::error::Error for Error {}

/// The generated properties of one style payload, borrowed from the source.
#[derive(Debug, Clone, Copy)]
pub struct Properties<'source> {
    archive: Archive,
    extension: Option<&'source [u8]>,
    limits: Limits,
}

/// Validate one style payload and borrow its generated extension.
///
/// The outer payload and the extension are scanned once each; every field's
/// framing is checked and charged to `limits`.
///
/// # Errors
///
/// [`Error::Malformed`], [`Error::DuplicateField`] or [`Error::WireType`] for
/// an invalid payload or extension; [`Error::Limit`] when `limits` is
/// exceeded.
pub fn decode(source: &[u8], archive: Archive, limits: Limits) -> Result<Properties<'_>, Error> {
    decode_with_report(source, archive, limits).map(|(properties, _)| properties)
}

/// Validate one style payload and return the borrowed properties plus exact
/// codec scan requirements.
pub fn decode_with_report(
    source: &[u8],
    archive: Archive,
    limits: Limits,
) -> Result<(Properties<'_>, Report), Error> {
    check_bytes(source.len(), limits)?;
    let mut budget = Budget::new(limits);
    let extension = locate_extension(source, &mut budget)?;
    let extension = extension.map(|field| field.payload(source));
    if let Some(extension) = extension {
        visit_fields(extension, &mut budget, |_| Ok(()))?;
    }
    let report = budget.report();
    Ok((
        Properties {
            archive,
            extension,
            limits,
        },
        report,
    ))
}

/// Preflight the exact wire scan required by [`decode`].
pub fn decode_requirements(
    source: &[u8],
    archive: Archive,
    limits: Limits,
) -> Result<Report, Error> {
    decode_with_report(source, archive, limits).map(|(_, report)| report)
}

impl<'source> Properties<'source> {
    /// The archive these properties were decoded as.
    #[must_use]
    pub const fn archive(&self) -> Archive {
        self.archive
    }

    /// Whether the payload carries a generated extension at all.
    #[must_use]
    pub const fn has_extension(&self) -> bool {
        self.extension.is_some()
    }

    /// The raw generated extension payload.
    #[must_use]
    pub const fn extension(&self) -> Option<&'source [u8]> {
        self.extension
    }

    fn scalar(&self, number: u32, wire_type: u8) -> Result<Option<Field>, Error> {
        let Some(extension) = self.extension else {
            return Ok(None);
        };
        let mut budget = Budget::new(self.limits);
        let Some(field) = singular(extension, number, &mut budget)? else {
            return Ok(None);
        };
        require_wire_type(&field, wire_type)?;
        Ok(Some(field))
    }

    /// Whether `number` is present in the extension.
    ///
    /// # Errors
    ///
    /// [`Error::DuplicateField`] when it occurs more than once.
    pub fn contains(&self, number: u32) -> Result<bool, Error> {
        let Some(extension) = self.extension else {
            return Ok(false);
        };
        let mut budget = Budget::new(self.limits);
        Ok(singular(extension, number, &mut budget)?.is_some())
    }

    /// A `float` property.
    ///
    /// # Errors
    ///
    /// [`Error::DuplicateField`] or [`Error::WireType`].
    pub fn float(&self, number: u32) -> Result<Option<f32>, Error> {
        let Some(extension) = self.extension else {
            return Ok(None);
        };
        Ok(self
            .scalar(number, WIRE_FIXED32)?
            .map(|field| read_f32(field.payload(extension))))
    }

    /// A `bool` property (any non-zero varint is `true`, as protobuf reads it).
    ///
    /// # Errors
    ///
    /// [`Error::DuplicateField`] or [`Error::WireType`].
    pub fn bool(&self, number: u32) -> Result<Option<bool>, Error> {
        Ok(self
            .scalar(number, WIRE_VARINT)?
            .map(|field| field.varint != 0))
    }

    /// An `int32` property (the low 32 bits of the varint, as protobuf reads
    /// it).
    ///
    /// # Errors
    ///
    /// [`Error::DuplicateField`] or [`Error::WireType`].
    pub fn int32(&self, number: u32) -> Result<Option<i32>, Error> {
        Ok(self
            .scalar(number, WIRE_VARINT)?
            .map(|field| field.varint as i32))
    }

    /// The raw varint of a varint-typed property (for strict boolean or
    /// enumeration reads).
    ///
    /// # Errors
    ///
    /// [`Error::DuplicateField`] or [`Error::WireType`].
    pub fn varint(&self, number: u32) -> Result<Option<u64>, Error> {
        Ok(self.scalar(number, WIRE_VARINT)?.map(|field| field.varint))
    }

    /// The raw payload of a bytes- or string-typed property.
    ///
    /// # Errors
    ///
    /// [`Error::DuplicateField`] or [`Error::WireType`].
    pub fn bytes(&self, number: u32) -> Result<Option<&'source [u8]>, Error> {
        self.message(number)
    }

    /// The raw payload of a message-typed property (a stroke, fill or
    /// shadow), for the `drawable::shape_style::native` decoders.
    ///
    /// # Errors
    ///
    /// [`Error::DuplicateField`] or [`Error::WireType`].
    pub fn message(&self, number: u32) -> Result<Option<&'source [u8]>, Error> {
        let Some(extension) = self.extension else {
            return Ok(None);
        };
        Ok(self
            .scalar(number, WIRE_LENGTH_DELIMITED)?
            .map(|field| field.payload(extension)))
    }

    /// A `TSCH.Chart3DVectorArchive` property.
    ///
    /// # Errors
    ///
    /// [`Error::DuplicateField`] or [`Error::WireType`] for the property or a
    /// component; [`Error::Malformed`] for an invalid vector payload.
    pub fn vector(&self, number: u32) -> Result<Option<Vector>, Error> {
        let Some(extension) = self.extension else {
            return Ok(None);
        };
        let Some(field) = self.scalar(number, WIRE_LENGTH_DELIMITED)? else {
            return Ok(None);
        };
        let mut budget = Budget::new(self.limits);
        decode_vector(field.payload(extension), &mut budget).map(Some)
    }
}

pub(crate) fn read_f32(payload: &[u8]) -> f32 {
    let mut bytes = [0_u8; 4];
    bytes.copy_from_slice(payload);
    f32::from_le_bytes(bytes)
}

fn decode_vector(payload: &[u8], budget: &mut Budget) -> Result<Vector, Error> {
    let mut vector = Vector::default();
    let mut seen = [false; 4];
    visit_fields(payload, budget, |component| {
        let slot = match component.number {
            field::vector::X => 0,
            field::vector::Y => 1,
            field::vector::Z => 2,
            field::vector::W => 3,
            _ => return Ok(()),
        };
        require_wire_type(&component, WIRE_FIXED32)?;
        if std::mem::replace(&mut seen[slot], true) {
            return Err(Error::DuplicateField {
                field: component.number,
            });
        }
        let value = read_f32(component.payload(payload));
        match slot {
            0 => vector.x = value,
            1 => vector.y = value,
            2 => vector.z = value,
            _ => vector.w = value,
        }
        Ok(())
    })?;
    Ok(vector)
}

/// The `TSS.StyleArchive.parent` of a style payload (field 1 of every TSCH
/// style archive; 0 reads as absent).
///
/// # Errors
///
/// Framing, duplicate-field, wire-type and limit errors.
pub fn parent(source: &[u8], limits: Limits) -> Result<Option<u64>, Error> {
    check_bytes(source.len(), limits)?;
    let mut budget = Budget::new(limits);
    let Some(style) = singular(source, 1, &mut budget)? else {
        return Ok(None);
    };
    require_wire_type(&style, WIRE_LENGTH_DELIMITED)?;
    let style = style.payload(source);
    let Some(reference) = singular(style, 3, &mut budget)? else {
        return Ok(None);
    };
    require_wire_type(&reference, WIRE_LENGTH_DELIMITED)?;
    let reference = reference.payload(style);
    let Some(identifier) = singular(reference, 1, &mut budget)? else {
        return Ok(None);
    };
    require_wire_type(&identifier, WIRE_VARINT)?;
    Ok((identifier.varint != 0).then_some(identifier.varint))
}

/// The native write rules of the inspector properties the shared chart
/// engine edits: one call maps a property's stored value to the archive it
/// lives in, the batch of [`Write`]s that stores it and the empty-extension
/// policy (the migration host's per-property rules). Format families
/// convert their `litchi_iwa_common` value to the stored natives
/// (`degrees()`, `native_fraction()`, `native_ratio()`, …) and pass the
/// result to [`rewrite`] unchanged.
pub mod property;

pub mod merge;

#[cfg(test)]
mod tests;
