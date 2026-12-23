//! Bounded construction of the five `TSS.ThemeArchive` preset extensions.
//!
//! The shared theme envelope is intentionally separate from its application
//! preset payloads.  This module owns the neutral wire construction needed by
//! fresh Pages, Numbers, and Keynote packages: typed family/list selectors,
//! source-borrowed reference slices, and the small TSD fill/shadow records
//! used by the native blank-document templates.  It does not expose generated
//! protobuf messages and it performs all size, field, work, and nesting checks
//! before reserving the single output buffer.

use core::fmt;

mod measure;
use measure::{
    Accounting, measure_fill, measure_length_field, measure_references, measure_shadow,
    measure_unknown_field, validate_options,
};

mod emit;
use emit::{
    append_fill, append_length_field, append_references, append_shadow, encoded_color_len,
    encoded_fill_len, encoded_shadow_len,
};

mod wire;
use wire::{
    add_bytes, add_checked, ensure_minimum_output, fixed32_field_len, length_field_len,
    list_from_slot, overflow, read_varint, resource, rgb_space_value, varint_field_len, varint_len,
};

use crate::theme::archive::ThemeReferenceSnapshot;
pub use litchi_iwa_protos::keynote_slide_background_codec::{
    ColorWrite, GradientKind, GradientStopWrite, GradientWrite, RgbSpace,
};

const DRAWING_FIELD: u32 = 100;
const TEXT_FIELD: u32 = 110;
const CHART_FIELD: u32 = 120;
const TABLE_FIELD: u32 = 200;
const APPLICATION_FIELD: u32 = 210;

const DRAWING_GRADIENT_FILL_FIELD: u32 = 1;
const DRAWING_IMAGE_FILL_FIELD: u32 = 2;
const DRAWING_SHADOW_FIELD: u32 = 3;

const FILL_COLOR_FIELD: u32 = 1;
const FILL_GRADIENT_FIELD: u32 = 2;
const FILL_IMAGE_FIELD: u32 = 3;

const COLOR_MODEL_FIELD: u32 = 1;
const COLOR_RED_FIELD: u32 = 3;
const COLOR_GREEN_FIELD: u32 = 4;
const COLOR_BLUE_FIELD: u32 = 5;
const COLOR_ALPHA_FIELD: u32 = 6;
const COLOR_SPACE_FIELD: u32 = 12;

const GRADIENT_TYPE_FIELD: u32 = 1;
const GRADIENT_STOP_FIELD: u32 = 2;
const GRADIENT_OPACITY_FIELD: u32 = 3;
const GRADIENT_ADVANCED_FIELD: u32 = 4;
const GRADIENT_ANGLE_FIELD: u32 = 5;
const ANGLE_RADIANS_FIELD: u32 = 2;
const STOP_COLOR_FIELD: u32 = 1;
const STOP_FRACTION_FIELD: u32 = 2;
const STOP_INFLECTION_FIELD: u32 = 3;

const IMAGE_TECHNIQUE_FIELD: u32 = 2;
const IMAGE_TINT_FIELD: u32 = 3;
const IMAGE_SIZE_FIELD: u32 = 4;
const IMAGE_UNTAGGED_FIELD: u32 = 8;
const IMAGE_REFERENCE_COLOR_FIELD: u32 = 9;
const SIZE_WIDTH_FIELD: u32 = 1;
const SIZE_HEIGHT_FIELD: u32 = 2;

const SHADOW_COLOR_FIELD: u32 = 1;
const SHADOW_ANGLE_FIELD: u32 = 2;
const SHADOW_OFFSET_FIELD: u32 = 3;
const SHADOW_RADIUS_FIELD: u32 = 4;
const SHADOW_OPACITY_FIELD: u32 = 5;
const SHADOW_ENABLED_FIELD: u32 = 6;
const SHADOW_TYPE_FIELD: u32 = 7;
const SHADOW_DROP_FIELD: u32 = 8;
const SHADOW_CONTACT_FIELD: u32 = 9;
const SHADOW_CURVED_FIELD: u32 = 10;
const CONTACT_HEIGHT_FIELD: u32 = 2;
const CONTACT_OFFSET_FIELD: u32 = 4;
const CURVED_CURVE_FIELD: u32 = 1;

const RGB_MODEL: u64 = 1;
const SRGB_SPACE: u64 = 1;
const P3_SPACE: u64 = 2;
const MAX_RECURSION_LIMIT: u32 = 64;
const MAX_AUTOMATIC_LIMIT: usize = 64 * 1024 * 1024;

/// Preset extension family stored in a shared theme.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ThemePresetFamily {
    /// `TSD.ThemePresetsArchive` at extension field 100.
    Drawing,
    /// `TSWP.ThemePresetsArchive` at extension field 110.
    Text,
    /// `TSCH.ChartPresetsArchive` at extension field 120.
    Chart,
    /// `TST.ThemePresetsArchive` at extension field 200.
    Table,
    /// `TSA.ThemePresetsArchive` at extension field 210.
    Application,
}

impl ThemePresetFamily {
    /// Native `TSS.ThemeArchive` extension field number.
    #[must_use]
    pub const fn field_number(self) -> u32 {
        match self {
            Self::Drawing => DRAWING_FIELD,
            Self::Text => TEXT_FIELD,
            Self::Chart => CHART_FIELD,
            Self::Table => TABLE_FIELD,
            Self::Application => APPLICATION_FIELD,
        }
    }
}

/// Typed repeated-reference list in one preset family.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ThemePresetList {
    DrawingLineStyle,
    DrawingShapeStyle,
    DrawingTextboxStyle,
    DrawingImageStyle,
    DrawingMovieStyle,
    DrawingLine,
    TextListStyle,
    TextTextStyle,
    TextImportedTextStyle,
    TextTocEntryStyle,
    TextTocSettings,
    TextCharacterStyle,
    TextParagraphStyle,
    TextDropcapStyle,
    ChartStyle,
    TableStyle,
    TableCellStroke,
    ApplicationCaptionStyle,
    ApplicationSvgImportStyle,
}

impl ThemePresetList {
    /// Family containing this repeated list.
    #[must_use]
    pub const fn family(self) -> ThemePresetFamily {
        match self {
            Self::DrawingLineStyle
            | Self::DrawingShapeStyle
            | Self::DrawingTextboxStyle
            | Self::DrawingImageStyle
            | Self::DrawingMovieStyle
            | Self::DrawingLine => ThemePresetFamily::Drawing,
            Self::TextListStyle
            | Self::TextTextStyle
            | Self::TextImportedTextStyle
            | Self::TextTocEntryStyle
            | Self::TextTocSettings
            | Self::TextCharacterStyle
            | Self::TextParagraphStyle
            | Self::TextDropcapStyle => ThemePresetFamily::Text,
            Self::ChartStyle => ThemePresetFamily::Chart,
            Self::TableStyle | Self::TableCellStroke => ThemePresetFamily::Table,
            Self::ApplicationCaptionStyle | Self::ApplicationSvgImportStyle => {
                ThemePresetFamily::Application
            },
        }
    }

    const fn field_number(self) -> u32 {
        match self {
            Self::DrawingLineStyle => 4,
            Self::DrawingShapeStyle => 5,
            Self::DrawingTextboxStyle => 6,
            Self::DrawingImageStyle => 7,
            Self::DrawingMovieStyle => 8,
            Self::DrawingLine => 9,
            Self::TextListStyle => 1,
            Self::TextTextStyle => 2,
            Self::TextImportedTextStyle => 3,
            Self::TextTocEntryStyle => 4,
            Self::TextTocSettings => 5,
            Self::TextCharacterStyle => 6,
            Self::TextParagraphStyle => 7,
            Self::TextDropcapStyle => 8,
            Self::ChartStyle => 1,
            Self::TableStyle => 1,
            Self::TableCellStroke => 2,
            Self::ApplicationCaptionStyle => 1,
            Self::ApplicationSvgImportStyle => 2,
        }
    }

    const fn slot(self) -> usize {
        match self {
            Self::DrawingLineStyle => 0,
            Self::DrawingShapeStyle => 1,
            Self::DrawingTextboxStyle => 2,
            Self::DrawingImageStyle => 3,
            Self::DrawingMovieStyle => 4,
            Self::DrawingLine => 5,
            Self::TextListStyle => 6,
            Self::TextTextStyle => 7,
            Self::TextImportedTextStyle => 8,
            Self::TextTocEntryStyle => 9,
            Self::TextTocSettings => 10,
            Self::TextCharacterStyle => 11,
            Self::TextParagraphStyle => 12,
            Self::TextDropcapStyle => 13,
            Self::ChartStyle => 14,
            Self::TableStyle => 15,
            Self::TableCellStroke => 16,
            Self::ApplicationCaptionStyle => 17,
            Self::ApplicationSvgImportStyle => 18,
        }
    }
}

/// Image fill technique used by the native blank-document templates.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ImageFillTechnique {
    NaturalSize,
    Stretch,
    Tile,
    ScaleToFill,
    ScaleToFit,
}

impl ImageFillTechnique {
    const fn value(self) -> u64 {
        match self {
            Self::NaturalSize => 0,
            Self::Stretch => 1,
            Self::Tile => 2,
            Self::ScaleToFill => 3,
            Self::ScaleToFit => 4,
        }
    }
}

/// Native size payload used by an image fill.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct SizeWrite {
    pub width: f32,
    pub height: f32,
}

/// Typed image fill construction. Optional fields retain proto2 presence.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ImageFillWrite {
    pub technique: ImageFillTechnique,
    pub tint: Option<ColorWrite>,
    pub fill_size: Option<SizeWrite>,
    pub interprets_untagged_image_data_as_generic: Option<bool>,
    pub reference_color: Option<ColorWrite>,
}

impl ImageFillWrite {
    /// Build a native image fill with no resource reference.
    #[must_use]
    pub const fn new(technique: ImageFillTechnique) -> Self {
        Self {
            technique,
            tint: None,
            fill_size: None,
            interprets_untagged_image_data_as_generic: None,
            reference_color: None,
        }
    }
}

/// Typed fill payload accepted by drawing preset construction.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum FillWrite<'source> {
    /// An explicit empty `TSD.FillArchive`.
    Empty,
    /// A native RGB color fill.
    Solid(ColorWrite),
    /// A native linear or radial gradient fill.
    Gradient(GradientWrite<'source>),
    /// A native image fill.
    Image(ImageFillWrite),
}

/// Shadow branch written by the Keynote blank-document template.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum ShadowKind {
    Drop,
    Contact { height: f32, offset: Option<f32> },
    Curved { curve: f32 },
}

/// Typed shadow construction with all scalar presence retained.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ShadowWrite {
    empty: bool,
    drop_shadow_record: bool,
    pub color: ColorWrite,
    pub angle: f32,
    pub offset: f32,
    pub radius: i32,
    pub opacity: f32,
    pub is_enabled: bool,
    pub kind: ShadowKind,
}

impl ShadowWrite {
    /// Build an explicit empty `TSD.ShadowArchive` record.
    #[must_use]
    pub const fn empty() -> Self {
        Self {
            empty: true,
            drop_shadow_record: false,
            color: ColorWrite::new(0.0, 0.0, 0.0, 1.0, RgbSpace::Srgb),
            angle: 0.0,
            offset: 0.0,
            radius: 0,
            opacity: 0.0,
            is_enabled: false,
            kind: ShadowKind::Drop,
        }
    }

    /// Build a native drop shadow.
    #[must_use]
    pub const fn drop(
        color: ColorWrite,
        angle: f32,
        offset: f32,
        radius: i32,
        opacity: f32,
    ) -> Self {
        Self {
            empty: false,
            drop_shadow_record: false,
            color,
            angle,
            offset,
            radius,
            opacity,
            is_enabled: true,
            kind: ShadowKind::Drop,
        }
    }

    /// Build a native curved shadow.
    #[must_use]
    pub const fn curved(
        color: ColorWrite,
        offset: f32,
        radius: i32,
        opacity: f32,
        curve: f32,
    ) -> Self {
        Self {
            empty: false,
            drop_shadow_record: false,
            color,
            angle: 90.0,
            offset,
            radius,
            opacity,
            is_enabled: true,
            kind: ShadowKind::Curved { curve },
        }
    }

    /// Build a native contact shadow.
    #[must_use]
    pub const fn contact(
        color: ColorWrite,
        offset: f32,
        radius: i32,
        opacity: f32,
        height: f32,
    ) -> Self {
        Self {
            empty: false,
            drop_shadow_record: false,
            color,
            angle: 0.0,
            offset,
            radius,
            opacity,
            is_enabled: true,
            kind: ShadowKind::Contact {
                height,
                offset: None,
            },
        }
    }

    /// Build a native drop shadow with an explicitly present empty nested
    /// `DropShadowArchive` message.
    #[must_use]
    pub const fn drop_with_nested_record(
        color: ColorWrite,
        angle: f32,
        offset: f32,
        radius: i32,
        opacity: f32,
    ) -> Self {
        Self {
            empty: false,
            drop_shadow_record: true,
            color,
            angle,
            offset,
            radius,
            opacity,
            is_enabled: true,
            kind: ShadowKind::Drop,
        }
    }

    /// Build a native contact shadow while retaining its optional nested
    /// contact offset separately from the outer shadow offset.
    #[must_use]
    pub const fn contact_with_nested_offset(
        color: ColorWrite,
        offset: f32,
        radius: i32,
        opacity: f32,
        height: f32,
        nested_offset: f32,
    ) -> Self {
        Self {
            empty: false,
            drop_shadow_record: false,
            color,
            angle: 0.0,
            offset,
            radius,
            opacity,
            is_enabled: true,
            kind: ShadowKind::Contact {
                height,
                offset: Some(nested_offset),
            },
        }
    }
}

/// Finite ceilings for one freshly constructed preset extension.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ThemePresetEncodeOptions {
    pub max_output_bytes: usize,
    pub max_fields: usize,
    pub max_work_bytes: usize,
    pub max_allocations: usize,
    pub max_depth: u32,
}

impl ThemePresetEncodeOptions {
    /// Build explicit finite ceilings.
    #[must_use]
    pub const fn new(
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_depth: u32,
    ) -> Self {
        Self {
            max_output_bytes,
            max_fields,
            max_work_bytes,
            max_allocations: 1,
            max_depth,
        }
    }

    /// Build a finite profile from an expected output size.
    #[must_use]
    pub fn for_output(output_bytes: usize) -> Self {
        let bytes = output_bytes.max(1);
        Self::new(
            bytes,
            bytes.saturating_mul(8).clamp(1, MAX_AUTOMATIC_LIMIT),
            bytes.saturating_mul(32).clamp(1, MAX_AUTOMATIC_LIMIT),
            16,
        )
    }

    /// Replace the logical allocation ceiling.
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }

    /// Replace the encoded output ceiling.
    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }
}

/// Exact bounded costs measured before a preset extension is encoded.
#[derive(Debug)]
pub struct ThemePresetEncodeRequirements<'source> {
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    allocations: usize,
    max_depth: u32,
    source: ThemePresetArchiveBuilder<'source>,
}

impl ThemePresetEncodeRequirements<'_> {
    /// Exact encoded extension length.
    #[must_use]
    pub const fn output_bytes(&self) -> usize {
        self.output_bytes
    }

    /// Exact measured field visits.
    #[must_use]
    pub const fn fields(&self) -> usize {
        self.fields
    }

    /// Exact measured work, including the output bytes.
    #[must_use]
    pub const fn work_bytes(&self) -> usize {
        self.work_bytes
    }

    /// Logical output allocations performed by [`ThemePresetArchiveBuilder::encode`].
    #[must_use]
    pub const fn allocations(&self) -> usize {
        self.allocations
    }

    /// Maximum nested field depth observed by the preflight.
    #[must_use]
    pub const fn max_depth(&self) -> u32 {
        self.max_depth
    }

    /// Convert this measurement into exact ceilings for [`Self::encode`].
    #[must_use]
    pub const fn exact_options(&self) -> ThemePresetEncodeOptions {
        ThemePresetEncodeOptions {
            max_output_bytes: self.output_bytes,
            max_fields: self.fields,
            max_work_bytes: self.work_bytes,
            max_allocations: if self.allocations == 0 {
                1
            } else {
                self.allocations
            },
            max_depth: if self.max_depth == 0 {
                1
            } else {
                self.max_depth
            },
        }
    }
}

/// Resource category rejected before output allocation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ThemePresetLimit {
    OutputBytes,
    Fields,
    WorkBytes,
    Allocations,
    Nesting,
}

/// Error returned by bounded preset construction.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ThemePresetError {
    InvalidFormat(&'static str),
    Allocation {
        amount: usize,
    },
    Resource {
        limit: ThemePresetLimit,
        observed: usize,
        maximum: usize,
    },
    FamilyMismatch {
        family: ThemePresetFamily,
        list: ThemePresetList,
    },
}

impl ThemePresetError {
    /// Return the rejected finite resource, if any.
    #[must_use]
    pub const fn resource_limit(&self) -> Option<ThemePresetLimit> {
        match self {
            Self::Resource { limit, .. } => Some(*limit),
            _ => None,
        }
    }

    /// Return the requested destination allocation when reservation failed.
    #[must_use]
    pub const fn allocation_amount(&self) -> Option<usize> {
        match self {
            Self::Allocation { amount } => Some(*amount),
            _ => None,
        }
    }
}

impl fmt::Display for ThemePresetError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidFormat(message) => formatter.write_str(message),
            Self::Allocation { amount } => {
                write!(
                    formatter,
                    "theme preset allocation failed for {amount} bytes"
                )
            },
            Self::Resource {
                limit,
                observed,
                maximum,
            } => write!(
                formatter,
                "theme preset {limit:?} limit exceeded: {observed} > {maximum}"
            ),
            Self::FamilyMismatch { family, list } => {
                write!(
                    formatter,
                    "theme preset list {list:?} does not belong to {family:?}"
                )
            },
        }
    }
}

impl std::error::Error for ThemePresetError {}

/// Borrowed construction state for one complete preset extension payload.
#[derive(Debug, Clone, Copy)]
pub struct ThemePresetArchiveBuilder<'source> {
    family: ThemePresetFamily,
    references: [Option<&'source [ThemeReferenceSnapshot]>; 19],
    gradient_fills: Option<&'source [FillWrite<'source>]>,
    image_fills: Option<&'source [FillWrite<'source>]>,
    shadows: Option<&'source [ShadowWrite]>,
    unknown_fields: Option<&'source [&'source [u8]]>,
}

impl<'source> ThemePresetArchiveBuilder<'source> {
    /// Start a fresh extension for one native family.
    #[must_use]
    pub const fn new(family: ThemePresetFamily) -> Self {
        Self {
            family,
            references: [None; 19],
            gradient_fills: None,
            image_fills: None,
            shadows: None,
            unknown_fields: None,
        }
    }

    /// Set one typed repeated reference list.
    pub fn with_reference_list(
        mut self,
        list: ThemePresetList,
        references: &'source [ThemeReferenceSnapshot],
    ) -> Result<Self, ThemePresetError> {
        if list.family() != self.family {
            return Err(ThemePresetError::FamilyMismatch {
                family: self.family,
                list,
            });
        }
        self.references[list.slot()] = Some(references);
        Ok(self)
    }

    /// Set TSD gradient-fill slots. Solid fills are accepted because Pages
    /// and Numbers use this native field for repeated solid defaults.
    pub fn with_gradient_fill_presets(
        mut self,
        fills: &'source [FillWrite<'source>],
    ) -> Result<Self, ThemePresetError> {
        if self.family != ThemePresetFamily::Drawing {
            return Err(ThemePresetError::InvalidFormat(
                "gradient fills belong to the drawing preset family",
            ));
        }
        self.gradient_fills = Some(fills);
        Ok(self)
    }

    /// Set TSD image-fill slots.
    pub fn with_image_fill_presets(
        mut self,
        fills: &'source [FillWrite<'source>],
    ) -> Result<Self, ThemePresetError> {
        if self.family != ThemePresetFamily::Drawing {
            return Err(ThemePresetError::InvalidFormat(
                "image fills belong to the drawing preset family",
            ));
        }
        self.image_fills = Some(fills);
        Ok(self)
    }

    /// Set TSD shadow slots.
    pub fn with_shadow_presets(
        mut self,
        shadows: &'source [ShadowWrite],
    ) -> Result<Self, ThemePresetError> {
        if self.family != ThemePresetFamily::Drawing {
            return Err(ThemePresetError::InvalidFormat(
                "shadows belong to the drawing preset family",
            ));
        }
        self.shadows = Some(shadows);
        Ok(self)
    }

    /// Set complete, canonically framed unknown extension fields for exact byte preservation.
    #[must_use]
    pub const fn with_unknown_fields(mut self, fields: &'source [&'source [u8]]) -> Self {
        self.unknown_fields = Some(fields);
        self
    }

    /// Measure this extension before allocating its output buffer.
    pub fn encode_requirements(
        self,
        options: ThemePresetEncodeOptions,
    ) -> Result<ThemePresetEncodeRequirements<'source>, ThemePresetError> {
        validate_options(options)?;
        if options.max_allocations < 1 {
            return Err(resource(
                ThemePresetLimit::Allocations,
                1,
                options.max_allocations,
            ));
        }
        let mut accounting = Accounting::new(options);
        let mut output_bytes = 0usize;

        if let Some(fills) = self.gradient_fills {
            for fill in fills {
                let payload_bytes = measure_fill(*fill, &mut accounting, 2)?;
                let field_bytes = measure_length_field(
                    DRAWING_GRADIENT_FILL_FIELD,
                    payload_bytes,
                    &mut accounting,
                    1,
                )?;
                add_bytes(&mut output_bytes, field_bytes, options)?;
                accounting.output_prefix = output_bytes;
            }
        }
        if let Some(fills) = self.image_fills {
            for fill in fills {
                let payload_bytes = measure_fill(*fill, &mut accounting, 2)?;
                let field_bytes = measure_length_field(
                    DRAWING_IMAGE_FILL_FIELD,
                    payload_bytes,
                    &mut accounting,
                    1,
                )?;
                add_bytes(&mut output_bytes, field_bytes, options)?;
                accounting.output_prefix = output_bytes;
            }
        }
        if let Some(shadows) = self.shadows {
            for shadow in shadows {
                let payload_bytes = measure_shadow(*shadow, &mut accounting, 2)?;
                let field_bytes =
                    measure_length_field(DRAWING_SHADOW_FIELD, payload_bytes, &mut accounting, 1)?;
                add_bytes(&mut output_bytes, field_bytes, options)?;
                accounting.output_prefix = output_bytes;
            }
        }
        for (slot, references) in self.references.iter().enumerate() {
            let Some(references) = references else {
                continue;
            };
            let list = list_from_slot(slot).expect("reference slot");
            let payload_bytes =
                measure_references(references, list.field_number(), &mut accounting, 2)?;
            add_bytes(&mut output_bytes, payload_bytes, options)?;
            accounting.output_prefix = output_bytes;
        }
        if let Some(fields) = self.unknown_fields {
            for field in fields {
                measure_unknown_field(field, self.family, &mut accounting, options)?;
                add_bytes(&mut output_bytes, field.len(), options)?;
                accounting.output_prefix = output_bytes;
            }
        }
        if output_bytes > options.max_output_bytes {
            return Err(resource(
                ThemePresetLimit::OutputBytes,
                output_bytes,
                options.max_output_bytes,
            ));
        }
        accounting.charge_work(output_bytes)?;

        Ok(ThemePresetEncodeRequirements {
            output_bytes,
            fields: accounting.fields,
            work_bytes: accounting.work_bytes,
            allocations: usize::from(output_bytes != 0),
            max_depth: accounting.max_depth,
            source: self,
        })
    }

    /// Validate and encode this extension with one output allocation.
    pub fn encode(self, options: ThemePresetEncodeOptions) -> Result<Vec<u8>, ThemePresetError> {
        let requirements = self.encode_requirements(options)?;
        requirements.encode()
    }
}

impl<'source> ThemePresetEncodeRequirements<'source> {
    /// Consume an admitted source token and encode its exact borrowed builder.
    ///
    /// The token is neither cloneable nor copyable, so execution cannot be
    /// redirected to a separately constructed builder after measurement.
    pub fn encode(self) -> Result<Vec<u8>, ThemePresetError> {
        let ThemePresetEncodeRequirements {
            output_bytes,
            source,
            ..
        } = self;

        let mut output = Vec::new();
        output
            .try_reserve_exact(output_bytes)
            .map_err(|_| ThemePresetError::Allocation {
                amount: output_bytes,
            })?;
        if let Some(fills) = source.gradient_fills {
            for fill in fills {
                append_length_field(
                    &mut output,
                    DRAWING_GRADIENT_FILL_FIELD,
                    encoded_fill_len(*fill),
                    |nested| append_fill(nested, *fill),
                );
            }
        }
        if let Some(fills) = source.image_fills {
            for fill in fills {
                append_length_field(
                    &mut output,
                    DRAWING_IMAGE_FILL_FIELD,
                    encoded_fill_len(*fill),
                    |nested| append_fill(nested, *fill),
                );
            }
        }
        if let Some(shadows) = source.shadows {
            for shadow in shadows {
                append_length_field(
                    &mut output,
                    DRAWING_SHADOW_FIELD,
                    encoded_shadow_len(*shadow),
                    |nested| append_shadow(nested, *shadow),
                );
            }
        }
        for (slot, references) in source.references.iter().enumerate() {
            let Some(references) = references else {
                continue;
            };
            append_references(
                &mut output,
                list_from_slot(slot).expect("reference slot").field_number(),
                references,
            );
        }
        if let Some(fields) = source.unknown_fields {
            for field in fields {
                output.extend_from_slice(field);
            }
        }
        debug_assert_eq!(output.len(), output_bytes);
        Ok(output)
    }
}

impl Default for ThemePresetEncodeOptions {
    fn default() -> Self {
        Self::for_output(MAX_AUTOMATIC_LIMIT)
    }
}

#[cfg(test)]
mod tests;
