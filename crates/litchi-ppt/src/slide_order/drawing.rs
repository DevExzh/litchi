//! Edits of one OfficeArtSpContainer in the selected live slide.
//! Preserve the descriptor flags and complex bytes of unrelated properties,
//! including arrays whose wire length excludes the array header.

use std::borrow::Cow;
use std::collections::BTreeMap;

use super::{Error, PackageError, Position, Refusal, Result, Transaction, records::Replacement};
use crate::odraw::{
    Limits, Record, RecordKind,
    prop::{Id, Props, Value},
};
use crate::record_wire as wire;
use crate::shapes::ShapeEnum;
use crate::text_edit::Target;

/// A side of a table or cell, or a set of interior table dividers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TableEdge {
    /// Left boundary.
    Left,
    /// Top boundary.
    Top,
    /// Right boundary.
    Right,
    /// Bottom boundary.
    Bottom,
    /// Lines between rows.
    Horizontal,
    /// Lines between columns.
    Vertical,
    /// All sides, including interior dividers when applied to a table.
    All,
}

/// A direct OfficeArt property change. Fixed-point values use signed 16.16
/// units. Insets and stroke widths are in EMUs.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum DrawingChange {
    /// A shape's local name. Replacements require 1 to 32767 UTF-16 units
    /// without NUL. Placeholder, table and media names also exclude other
    /// control characters.
    Name(String),
    /// A nonempty Unicode description.
    Description(String),
    /// A solid RGB fill or no fill.
    Fill(Option<[u8; 3]>),
    /// A two-color linear shade.
    Gradient(LinearGradient),
    /// Linear RGB stops in increasing order along the clockwise gradient.
    GradientStops {
        /// Checked 16.16 positions from zero through one.
        stops: std::sync::Arc<[crate::odraw::prop::gradient::Stop]>,
        /// Clockwise degrees from the horizontal.
        angle: u16,
    },
    /// Monochrome tile (top row first, high bit at left), foreground and background RGB.
    Pattern([u8; 8], [[u8; 3]; 2]),
    /// An embedded picture or repeating texture.
    Image {
        /// Native bitmap format.
        kind: crate::writer::PictureKind,
        /// Native bitmap payload, without a BMP file header.
        data: std::sync::Arc<[u8]>,
        /// Repeat the image instead of stretching it.
        tiled: bool,
    },
    /// Clear only a patterned fill.
    ClearPattern,
    /// Clear only a picture or texture fill.
    ClearImage,
    /// Clear a gradient, preserving other fill types.
    ClearGradient,
    /// A solid RGB stroke or no stroke.
    Line(Option<[u8; 3]>),
    /// Restyle existing lines on this table or cell edge. A stroke gives
    /// RGB, width in EMUs and the OfficeArt dash code. None hides the line.
    TableBorder(TableEdge, Option<([u8; 3], i32, u8)>),
    /// Set each column's width in master units, keeping the left edge fixed.
    ColumnWidths(Vec<i32>),
    /// Give every row this height in master units, keeping the top edge fixed.
    RowHeight(i32),
    /// A native preset shape type. Only simple presets with no custom path
    /// or adjustment handles can be switched.
    Preset(u16),
    /// A direct scalar. Only the appearance, picture and text layout
    /// properties admitted by the native editor can be changed.
    Scalar(Id, i32),
    /// Hide or show the shape without removing it.
    Hidden(bool),
    /// Lock or release the shape's aspect ratio.
    LockAspect(bool),
    /// Resize the shape to fit its text.
    FitShapeToText(bool),
    /// Enable a simple offset shadow with this RGB color, or disable it.
    Shadow(Option<[u8; 3]>),
    /// Enable an offset shadow bound to one of the eight slide scheme colors.
    ShadowScheme(crate::ColorIndexKind),
}

fn invalid(reason: &'static str) -> Error {
    Error::Refused(Refusal::InvalidElementValue {
        element: "shape",
        reason,
    })
}
fn unsupported(reason: &'static str) -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "shape",
        reason,
    })
}

mod background;
mod bitmap;
mod frames;
mod gradient;
mod pictures;
mod stops;

pub use gradient::LinearGradient;

impl Transaction {
    pub(crate) fn set_drawing(
        &mut self,
        target: Target,
        cell: Option<(Position, Position)>,
        changes: &[DrawingChange],
    ) -> Result<()> {
        let position = target.slide();
        self.require_position(position)?;
        let persist_id = self.document.slides()?[position.get()].persist_id();
        let presentation = self.working_presentation()?;
        let source_position = self
            .working
            .document
            .slides()
            .iter()
            .position(|slide| slide.persist_id() == persist_id)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let slide = presentation
            .slide_at(source_position)?
            .ok_or(Error::Refused(Refusal::SlideNotFound { position }))?;
        let shape = slide
            .shapes()?
            .get(target.shape().get())
            .ok_or(Error::Refused(Refusal::ElementNotFound {
                element: "shape",
            }))?;
        let id = if let Some((row, col)) = cell {
            self.table_cell_shape_id(target, row, col)?
        } else {
            crate::text_edit::native_shape_id(shape)
        };
        let mut grid = false;
        let mut current_name = shape.name();
        for change in changes {
            use DrawingChange::*;
            let allowed = match change {
                ColumnWidths(_) | RowHeight(_) if cell.is_some() => false,
                TableBorder(..) | ColumnWidths(_) | RowHeight(_) => {
                    grid = true;
                    shape.as_table().is_some()
                },
                Name(text) if cell.is_none() => {
                    if current_name != Some(text.as_str())
                        && (matches!(shape, ShapeEnum::Placeholder(_) | ShapeEnum::Table(_))
                            || shape.as_media_frame().is_some())
                        && text.chars().any(char::is_control)
                    {
                        return Err(invalid(
                            "a placeholder, table or media name cannot contain control characters",
                        ));
                    }
                    current_name = Some(text);
                    true
                },
                Name(_) => false,
                Description(_) => cell.is_none(),
                Preset(_) => cell.is_none() && matches!(shape, ShapeEnum::AutoShape(_)),
                LockAspect(_) => matches!(shape, ShapeEnum::Group(_)),
                Hidden(_) => cell.is_none(),
                Shadow(_)
                | ShadowScheme(_)
                | Scalar(Id::ShadowOffsetX | Id::ShadowOffsetY | Id::ShadowOpacity, _) => {
                    cell.is_none()
                        && (matches!(
                            shape,
                            ShapeEnum::AutoShape(_) | ShapeEnum::TextBox(_) | ShapeEnum::Line(_)
                        ) || shape.as_picture().is_some_and(|p| {
                            p.frame_kind() == crate::shapes::PictureFrameKind::Picture
                        }))
                },
                FitShapeToText(_) => {
                    cell.is_none()
                        && matches!(shape, ShapeEnum::AutoShape(_) | ShapeEnum::TextBox(_))
                },
                Scalar(
                    Id::BlipCropFromLeft
                    | Id::BlipCropFromTop
                    | Id::BlipCropFromRight
                    | Id::BlipCropFromBottom
                    | Id::PictureBrightness
                    | Id::PictureContrast,
                    _,
                ) => shape
                    .as_picture()
                    .is_some_and(|p| p.frame_kind() == crate::shapes::PictureFrameKind::Picture),
                Scalar(Id::TextFlow, _) if cell.is_some() => {
                    return Err(unsupported("table cell text direction is lost on import"));
                },
                Scalar(Id::Rotation, _) => {
                    cell.is_none()
                        && !matches!(shape, ShapeEnum::Table(_))
                        && shape.as_picture().is_none_or(|p| {
                            p.frame_kind() == crate::shapes::PictureFrameKind::Picture
                        })
                },
                Line(_)
                | Scalar(
                    Id::LineWidth
                    | Id::LineStartArrowhead
                    | Id::LineEndArrowhead
                    | Id::LineDashing
                    | Id::LineOpacity
                    | Id::LineStyle
                    | Id::LineEndCapStyle
                    | Id::LineJoinStyle
                    | Id::LineMiterLimit,
                    _,
                ) => matches!(
                    shape,
                    ShapeEnum::Line(_)
                        | ShapeEnum::AutoShape(_)
                        | ShapeEnum::TextBox(_)
                        | ShapeEnum::Placeholder(_)
                ),
                _ => {
                    cell.is_some()
                        || matches!(
                            shape,
                            ShapeEnum::AutoShape(_)
                                | ShapeEnum::TextBox(_)
                                | ShapeEnum::Placeholder(_)
                        )
                },
            };
            if !allowed {
                if matches!(change, Gradient(_) | GradientStops { .. } | ClearGradient) {
                    return Err(gradient::missing());
                }
                return Err(unsupported(
                    "this property does not apply to the selected frame",
                ));
            }
        }
        let attached = changes
            .iter()
            .any(|change| matches!(change, DrawingChange::Scalar(Id::Rotation, _)))
            && slide.is_attached_connector(id)?;
        let limits = crate::odraw::limits_for_source(self.source.limits());
        let defaults = super::effective::Defaults::for_slide(&presentation, &slide);
        let bitmap = changes.iter().any(DrawingChange::replaces_paint)
            && pictures::has_store_fill(&presentation, persist_id);
        self.stage_records(Some(position), bitmap, |view| {
            let original = view
                .slide
                .ok_or_else(|| unsupported("the slide has no drawing"))?
                .bytes;
            let mut apply = |bytes: &[u8], edits: &[DrawingChange]| {
                rewrite(bytes, edits, limits, &defaults, attached)
            };
            let updated = if grid {
                super::table::format_grid(
                    original,
                    shape
                        .as_table()
                        .ok_or_else(|| unsupported("expected a table"))?,
                    cell,
                    changes,
                    &mut apply,
                )?
            } else {
                crate::hyperlink::edit::rewrite_slide_shape(original, id, &mut |bytes| {
                    apply(bytes, changes)
                })?
            };
            Ok(Replacement {
                document: pictures::release_slots(
                    &presentation,
                    view.document,
                    original,
                    &updated,
                )?,
                slide: (updated != original).then_some(updated),
            })
        })
        .map(drop)
    }
}

#[derive(Clone, PartialEq)]
struct Field<'a> {
    flags: u16,
    value: i32,
    data: Cow<'a, [u8]>,
}
#[derive(Default)]
struct Fields<'a>(BTreeMap<u16, Field<'a>>);
/// Inherited scalar properties and the active scheme for a slide shape.
#[derive(Debug, Default)]
pub struct DrawingDefaults {
    scheme: Option<crate::ColorScheme>,
    values: BTreeMap<u16, i32>,
    shade_stops: bool,
}

impl crate::Presentation {
    /// Look up the scalar defaults and scheme for one shape's property table.
    /// Explicit shape values take precedence over these defaults.
    ///
    /// # Errors
    ///
    /// A master reference must identify an available shape.
    pub fn drawing_defaults(
        &self,
        slide: &crate::Slide<'_>,
        props: &Props<'_>,
    ) -> Result<DrawingDefaults> {
        let defaults = super::effective::Defaults::for_slide(self, slide);
        DrawingDefaults::read(
            props.get_int(Id::ShapeMaster),
            &defaults,
            crate::odraw::limits_for_source(self.source_limits()),
        )
    }
}

impl DrawingDefaults {
    fn read(
        master_id: Option<i32>,
        defaults: &super::effective::Defaults<'_>,
        limits: Limits,
    ) -> Result<Self> {
        let mut result = Self {
            scheme: defaults.scheme,
            ..Self::default()
        };
        if let Some(group) = defaults.group {
            result.gradient_defaults(group);
        }
        // A zero hspMaster is the null shape reference.
        let Some(id) = master_id.filter(|id| *id != 0) else {
            return Ok(result);
        };
        for master in &defaults.masters {
            let Some(record) = master.find_child(crate::RecordType::PPDrawing) else {
                continue;
            };
            let drawing = crate::odraw::parse_drawing(&record.data, &limits)?;
            let mut stack = drawing.shapes().iter().collect::<Vec<_>>();
            while let Some(shape) = stack.pop() {
                if shape.id() == id as u32 {
                    result.shade_stops |= shape.props().get(Id::FillShadeColors).is_some();
                    for prop in shape.props().iter() {
                        if let Value::Simple(value) = prop.value() {
                            result.values.insert(prop.raw_id(), *value);
                        }
                    }
                    return Ok(result);
                }
                stack.extend(shape.children());
            }
        }
        Err(unsupported("the referenced master shape is unavailable"))
    }

    /// Resolve a direct or scheme-bound OfficeArt color.
    #[must_use]
    pub fn rgb(&self, raw: i32) -> Option<[u8; 3]> {
        let color = crate::odraw::prop::ColorRef::from_raw(raw as u32);
        if let Some((r, g, b)) = color.rgb() {
            Some([r, g, b])
        } else if color.flags() == 8 {
            self.scheme?.rgb(color.raw() as u8)
        } else {
            None
        }
    }

    /// An inherited scalar in native units, if known.
    #[must_use]
    pub fn scalar(&self, id: Id) -> Option<i32> {
        self.values.get(&id.raw()).copied().or(match id {
            Id::LineWidth => Some(9525),
            Id::LineOpacity | Id::FillOpacity | Id::FillBackOpacity | Id::PictureContrast => {
                Some(65536)
            },
            Id::LineMiterLimit => Some(8 << 16),
            Id::TextLeft | Id::TextRight => Some(91440),
            Id::TextTop | Id::TextBottom => Some(45720),
            Id::LineJoinStyle | Id::LineEndCapStyle => Some(2),
            Id::Rotation
            | Id::WrapText
            | Id::AnchorText
            | Id::TextFlow
            | Id::LineDashing
            | Id::LineStyle
            | Id::LineStartArrowhead
            | Id::LineEndArrowhead
            | Id::BlipCropFromLeft
            | Id::BlipCropFromRight
            | Id::BlipCropFromTop
            | Id::BlipCropFromBottom
            | Id::PictureBrightness => Some(0),
            _ => None,
        })
    }
}

impl Fields<'_> {
    fn get(&self, id: Id) -> Result<Option<i32>> {
        match self.0.get(&id.raw()) {
            Some(field) if field.flags != 0 => Err(unsupported(
                "a scalar has complex data or a picture reference",
            )),
            value => Ok(value.map(|f| f.value)),
        }
    }
    fn set(&mut self, id: Id, value: i32) -> Result<()> {
        self.get(id)?;
        self.0.insert(
            id.raw(),
            Field {
                flags: 0,
                value,
                data: Cow::Borrowed(&[]),
            },
        );
        Ok(())
    }
    fn flag(&self, inherited: &DrawingDefaults, terminal: u16, mask: i32) -> Result<Option<bool>> {
        Ok([
            self.get(Id::from(terminal))?,
            inherited.values.get(&terminal).copied(),
        ]
        .into_iter()
        .flatten()
        .find(|bits| bits & (mask << 16) != 0)
        .map(|bits| bits & mask != 0))
    }
    fn bit(&mut self, terminal: u16, mask: i32, on: bool) -> Result<()> {
        let id = Id::from(terminal);
        let old = self.get(id)?.unwrap_or_default();
        self.set(id, (old & !mask) | (mask << 16) | if on { mask } else { 0 })
    }
    fn set_flag(
        &mut self,
        inherited: &DrawingDefaults,
        terminal: u16,
        mask: i32,
        on: bool,
    ) -> Result<()> {
        if self.flag(inherited, terminal, mask)?.unwrap_or(false) == on {
            return Ok(());
        }
        self.bit(terminal, mask, on)
    }
    fn enable_shadow(&mut self, inherited: &DrawingDefaults, color: i32) -> Result<()> {
        if self
            .get(Id::ShadowType)?
            .or(inherited.scalar(Id::ShadowType))
            .unwrap_or(0)
            != 0
        {
            return Err(unsupported("only offset shadows can be recolored"));
        }
        // Renderers disagree on the displacement of an unspecified offset.
        // Materialize the defaults from [MS-ODRAW] 2.3.13.6 and 2.3.13.7.
        for id in [Id::ShadowOffsetX, Id::ShadowOffsetY] {
            if self.get(id)?.or(inherited.scalar(id)).is_none() {
                self.set(id, 25_400)?;
            }
        }
        self.set(Id::ShadowColor, color)?;
        self.set_flag(inherited, 0x023f, 2, true)
    }
    fn label(&mut self, id: Id, text: &str) -> Result<()> {
        let old = self.0.get(&id.raw());
        if id == Id::GroupName
            && let Some(field) = old
            && crate::odraw::utf16z_string(&field.data).as_deref() == Some(text)
        {
            // Preserve the original encoding, including bytes after the terminator.
            return Ok(());
        }
        if text.is_empty() || text.contains('\0') || text.encode_utf16().count() > 32767 {
            return Err(invalid("a label needs 1 to 32767 UTF-16 units without NUL"));
        }
        // [MS-ODRAW] 2.3.4.1–2.3.4.4 leave fBid undefined. Keep the
        // producer's bit on replacement and leave it clear on insertion.
        let flags = match old {
            None => 0x8000,
            Some(f) if f.flags & 0x8000 != 0 => f.flags,
            // A non-complex wzName of zero denotes an absent name.
            Some(f) if id == Id::GroupName && f.value == 0 => f.flags | 0x8000,
            Some(_) => return Err(unsupported("the shape label has an unexpected encoding")),
        };
        let mut data = wire::utf16(text);
        data.extend_from_slice(&[0, 0]);
        self.0.insert(
            id.raw(),
            Field {
                flags,
                value: data.len() as i32,
                data: Cow::Owned(data),
            },
        );
        Ok(())
    }
    fn apply(&mut self, change: &DrawingChange, inherited: &DrawingDefaults) -> Result<()> {
        use DrawingChange::*;
        match change {
            Name(text) => self.label(Id::GroupName, text),
            Description(text) => self.label(Id::GroupDescription, text),
            // [MS-ODRAW] 2.3.21.15 and 2.3.13.23 place both flags in
            // bit 1 of their respective groups, with use bits at 17.
            FitShapeToText(on) => self.set_flag(inherited, 0x00bf, 2, *on),
            Shadow(None) => self.set_flag(inherited, 0x023f, 2, false),
            Shadow(Some([r, g, b])) => {
                self.enable_shadow(inherited, i32::from_le_bytes([*r, *g, *b, 0]))
            },
            ShadowScheme(slot) => {
                // [MS-ODRAW] 2.2.2 and 2.3.13.2 use the low byte for
                // the slide scheme index when fSchemeIndex is set.
                let color = 0x0800_0000 | i32::from(*slot as u8);
                if inherited.rgb(color).is_none() {
                    return Err(unsupported(
                        "the shadow needs an available slide scheme color",
                    ));
                }
                self.enable_shadow(inherited, color)
            },
            Hidden(on) => self.set_flag(inherited, 0x03bf, 2, *on),
            LockAspect(on) => self.set_flag(inherited, 0x007f, 1 << 7, *on),
            Gradient(shade) => self.gradient(*shade),
            GradientStops { angle, stops } => self.shade_stops(stops, *angle),
            Pattern(..) | Image { .. } => self.bitmap(change),
            Fill(rgb) | Line(rgb) => {
                let (paint, color, terminal, mask) = if matches!(change, Fill(_)) {
                    (Id::FillType, Id::FillColor, 0x1bf, 16)
                } else {
                    (Id::LineType, Id::LineColor, 0x1ff, 8)
                };
                let enabled = self.flag(inherited, terminal, mask)?;
                if let Some([r, g, b]) = rgb {
                    match self.get(paint)? {
                        Some(0) => {},
                        Some(_) => return Err(unsupported("only solid paint can be recolored")),
                        // A solid color on a shape with a patterned master
                        // needs its own paint type. Keep the master intact.
                        None if inherited.scalar(paint).is_some_and(|v| v != 0) => {
                            self.set(paint, 0)?
                        },
                        None => {},
                    }
                    let raw = self.get(color)?.or(inherited.scalar(color));
                    let current = raw.and_then(|c| inherited.rgb(c));
                    if current != *rgb {
                        let slot = raw
                            .filter(|v| (*v as u32) >> 24 == 8)
                            .and_then(|_| inherited.scheme?.unique_slot([*r, *g, *b]));
                        let value = slot.map_or_else(
                            || i32::from_le_bytes([*r, *g, *b, 0]),
                            |s| 0x0800_0000 | i32::from(s),
                        );
                        self.set(color, value)?;
                    } else if enabled != Some(false) {
                        return Ok(());
                    }
                }
                if enabled == Some(rgb.is_some()) {
                    return Ok(());
                }
                self.bit(terminal, mask, rgb.is_some())
            },
            TableBorder(..) | ColumnWidths(_) | RowHeight(_) => {
                Err(unsupported("a table border needs a grid"))
            },
            Preset(_) | ClearGradient | ClearImage | ClearPattern => Ok(()),
            Scalar(id, n) => {
                let range = match id {
                    Id::LineWidth => 0..=20_116_800,
                    Id::LineOpacity | Id::FillOpacity | Id::ShadowOpacity => 0..=65536,
                    Id::ShadowOffsetX | Id::ShadowOffsetY => i32::MIN..=i32::MAX,
                    Id::LineStyle => 0..=4,
                    Id::LineJoinStyle | Id::LineEndCapStyle | Id::AnchorText => 0..=2,
                    Id::LineStartArrowhead | Id::LineEndArrowhead | Id::TextFlow => 0..=5,
                    Id::LineDashing if !self.0.contains_key(&Id::LineDashStyle.raw()) => 0..=10,
                    Id::LineMiterLimit => 65536..=i32::MAX,
                    Id::TextLeft | Id::TextRight | Id::TextTop | Id::TextBottom => 0..=51_206_400,
                    Id::WrapText => 0..=2,
                    Id::BlipCropFromLeft
                    | Id::BlipCropFromRight
                    | Id::BlipCropFromTop
                    | Id::BlipCropFromBottom => -65536..=65535,
                    Id::Rotation => -23_592_960..=23_592_960,
                    Id::PictureBrightness => -32768..=32768,
                    Id::PictureContrast => 0..=i32::MAX,
                    _ => {
                        return Err(unsupported(
                            "this property has no editable scalar representation",
                        ));
                    },
                };
                if !range.contains(n) {
                    return Err(invalid("the drawing property is outside its native range"));
                }
                let current = self.get(*id)?.or(inherited.scalar(*id));
                if current == Some(*n)
                    || (*id == Id::WrapText && current.is_some_and(|old| (old == 2) == (*n == 2)))
                {
                    return Ok(());
                }
                self.set(*id, *n)
            },
        }
    }
    fn encode(&self, clear_shade: bool) -> Result<Vec<u8>> {
        let kept = self
            .0
            .iter()
            .filter(|&(&id, _)| !clear_shade || !gradient::shade_field(id));
        let mut data = Vec::new();
        for (&id, f) in kept.clone() {
            data.extend_from_slice(&(id | f.flags).to_le_bytes());
            data.extend_from_slice(&f.value.to_le_bytes());
        }
        let count = data.len() / 6;
        if count > 4095 {
            return Err(invalid("the OfficeArt property count exceeds 4095"));
        }
        for (_, f) in kept {
            data.extend_from_slice(&f.data);
        }
        Ok(wire::encode(RecordKind::Opt.raw(), 3, count as u16, &data)?)
    }
}

fn rewrite(
    shape: &[u8],
    changes: &[DrawingChange],
    limits: Limits,
    defaults: &super::effective::Defaults<'_>,
    attached: bool,
) -> Result<Vec<u8>> {
    let mut fields = Fields::default();
    let mut secondary = Vec::new();
    let mut opt = None;
    let mut sp = None;
    for child in wire::children(shape)? {
        let child = child?;
        let ty = wire::record_type(child)?;
        if ty == RecordKind::Sp.raw() {
            if sp.replace(child).is_some() || child.len() != 16 || wire::record_version(child)? != 2
            {
                return Err(unsupported("the shape needs one valid OfficeArtFSP"));
            }
        } else if [
            RecordKind::Opt,
            RecordKind::SecondaryOpt,
            RecordKind::TertiaryOpt,
        ]
        .iter()
        .any(|kind| ty == kind.raw())
        {
            let (record, _) = Record::parse(child, 0, limits).map_err(PackageError::from)?;
            let props = Props::parse(&record, limits).map_err(PackageError::from)?;
            if ty != RecordKind::Opt.raw() {
                secondary.extend(
                    props
                        .iter()
                        .map(|p| (p.raw_id(), p.raw_value(), p.is_complex())),
                );
                continue;
            }
            if opt.replace(child).is_some() || !props.duplicate_ids().is_empty() {
                return Err(unsupported("the shape has duplicate property owners"));
            }
            for p in props.iter() {
                let data = match p.value() {
                    Value::Complex(v) => *v,
                    Value::Array(a) => a.raw_data(),
                    Value::Simple(_) => &[],
                };
                fields.0.insert(
                    p.raw_id(),
                    Field {
                        flags: p.raw_opid() & 0xc000,
                        value: p.raw_value(),
                        data: Cow::Borrowed(data),
                    },
                );
            }
            if fields.encode(false)? != child {
                return Err(unsupported(
                    "the property table cannot be reproduced exactly",
                ));
            }
        }
    }
    let sp = sp.ok_or_else(|| unsupported("missing OfficeArtFSP"))?;
    let original = fields.0.clone();
    let mut preset = wire::record_instance(sp)?;
    let inherited = if changes.iter().any(|c| {
        !matches!(
            c,
            DrawingChange::Name(_) | DrawingChange::Description(_) | DrawingChange::Preset(_)
        )
    }) {
        DrawingDefaults::read(fields.get(Id::ShapeMaster)?, defaults, limits)?
    } else {
        DrawingDefaults::default()
    };
    let repaint = fields.prepare_shade(&inherited, changes)?;
    for change in changes {
        if let DrawingChange::Preset(kind) = change {
            if *kind == preset {
                continue;
            }
            if !matches!(preset,1..=13|15|16|21..=23)
                || !matches!(kind,1..=13|15|16|21..=23)
                || fields.0.range(320..=382).next().is_some()
            {
                return Err(unsupported(
                    "geometry changes require a simple preset without custom geometry",
                ));
            }
            preset = *kind;
        }
        fields.apply(change, &inherited)?;
    }
    if secondary.into_iter().any(|(id, other, complex)| {
        let Some(field) = fields.0.get(&id) else {
            return original.contains_key(&id);
        };
        let old = original.get(&id);
        if old == Some(field) {
            return false;
        }
        // Composite properties use the high word as a per-bit ownership
        // mask. Changing one flag leaves unrelated secondary flags intact.
        if !complex && matches!(id, 0x007f | 0x00bf | 0x01bf | 0x01ff | 0x023f | 0x03bf) {
            let delta = (old.map_or(0, |f| f.value) ^ field.value) as u32;
            return (delta | (delta >> 16)) & ((other as u32) >> 16) != 0;
        }
        true
    }) {
        return Err(unsupported(
            "a secondary OfficeArt property table also owns this property",
        ));
    }
    for (a, b) in [
        (Id::BlipCropFromLeft, Id::BlipCropFromRight),
        (Id::BlipCropFromTop, Id::BlipCropFromBottom),
    ] {
        if changes
            .iter()
            .any(|c| matches!(c,DrawingChange::Scalar(k,_) if *k==a || *k==b))
            && i64::from(fields.get(a)?.unwrap_or(0)) + i64::from(fields.get(b)?.unwrap_or(0))
                >= 65536
        {
            return Err(invalid("opposite crop edges must leave visible image area"));
        }
    }
    let old_angle = original
        .get(&Id::Rotation.raw())
        .map(|f| f.value)
        .or(inherited.scalar(Id::Rotation))
        .unwrap_or_default();
    let new_angle = fields
        .0
        .get(&Id::Rotation.raw())
        .map_or(old_angle, |f| f.value);
    let mut rotated = None;
    if old_angle != new_angle {
        if attached {
            return Err(unsupported(
                "a solver rule controls the connector endpoints",
            ));
        }
        for child in wire::children(shape)? {
            let child = child?;
            let ty = wire::record_type(child)?;
            if ty == RecordKind::ChildAnchor.raw() {
                return Err(unsupported(
                    "rotation in a parent group's coordinate space is ambiguous",
                ));
            }
            if ty == RecordKind::ClientAnchor.raw() {
                if rotated.is_some() {
                    return Err(unsupported("rotation requires a unique client anchor"));
                }
                let anchor = crate::Anchor::parse(child, &crate::client_anchor::Limits::default())?;
                let adjusted = anchor.for_rotation(old_angle, new_angle).map_err(|_| {
                    unsupported("rotation cannot keep the centre at whole native coordinates")
                })?;
                rotated = Some(adjusted.to_bytes());
            }
        }
        if rotated.is_none() {
            return Err(unsupported("rotation requires an explicit client anchor"));
        }
    }
    let table = fields.encode(repaint && fields.get(Id::FillType)? == Some(0))?;
    let mut data = Vec::with_capacity(shape.len());
    for child in wire::children(shape)? {
        let child = child?;
        if child == sp {
            data.extend_from_slice(&((preset << 4) | 2).to_le_bytes());
            data.extend_from_slice(&child[2..]);
            if opt.is_none() && !fields.0.is_empty() {
                data.extend_from_slice(&table);
            }
        } else if wire::record_type(child)? == RecordKind::ClientAnchor.raw()
            && let Some(anchor) = &rotated
        {
            data.extend_from_slice(anchor);
        } else if Some(child) == opt {
            data.extend_from_slice(&table);
        } else {
            data.extend_from_slice(child);
        }
    }
    let mut result = wire::rebuild(shape, &data)?;
    if repaint {
        wire::finish_drawing_edit(shape, &mut result, 0)?;
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn master_and_notes_placeholders_use_the_same_name_field() {
        use crate::odraw::ShapeExt;
        use crate::slide_order::{Snapshot, records};
        use crate::{PlaceholderContext as Context, RecordType};

        let bytes = include_bytes!("../../../../test-data/ole/ppt/SampleShow.ppt");
        let source = Snapshot::from_bytes(bytes.to_vec()).unwrap();
        let package = crate::Package::from_bytes(bytes).unwrap();
        let reader = package.presentation().unwrap();
        let masters = reader.masters().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let notes = slide.speaker_notes().unwrap().unwrap();
        let limits = Limits::default();
        for (persist, context) in [
            (masters.main()[0].persist().id(), Context::MainMaster),
            (
                masters.notes().unwrap().persist().id(),
                Context::NotesMaster,
            ),
            (notes.persist_id(), Context::NotesSlide),
        ] {
            let owner = records::Owner::Persist(persist);
            let before = records::owner_record(&source, owner).unwrap();
            let inspect = |bytes: &[u8]| {
                let (record, _) = crate::Record::parse(bytes, 0, &reader.source_limits()).unwrap();
                let drawing = record.find_child(RecordType::PPDrawing).unwrap();
                let shapes = crate::odraw::parse(&drawing.data, &limits).unwrap();
                let shape = &shapes[0];
                (
                    shape.id(),
                    shape.placeholder_atom(context).unwrap().unwrap(),
                    crate::odraw::shape_labels(shape).0,
                )
            };
            let (id, atom, name) = inspect(&before);
            assert!(name.is_some());
            let change = DrawingChange::Name("見出し".into());
            let after = crate::hyperlink::edit::rewrite_slide_shape(&before, id, &mut |bytes| {
                rewrite(
                    bytes,
                    std::slice::from_ref(&change),
                    limits,
                    &Default::default(),
                    false,
                )
            })
            .unwrap();
            let update = records::Rewrite {
                owner,
                before: before.into(),
                after: after.into(),
            };
            let published = records::publish(&source, &[update]).unwrap();
            let reopened = records::owner_record(&published, owner).unwrap();
            assert_eq!(inspect(&reopened), (id, atom, Some("見出し".into())));
        }
    }

    #[test]
    fn empty_name_descriptor_becomes_complex_and_keeps_its_bid_bit() {
        for flags in [0, 0x4000] {
            let mut fields = Fields::default();
            fields.set(Id::GroupName, 0).unwrap();
            fields.0.get_mut(&Id::GroupName.raw()).unwrap().flags = flags;
            fields.label(Id::GroupName, "A").unwrap();
            let name = &fields.0[&Id::GroupName.raw()];
            assert_eq!(name.flags, flags | 0x8000);
            assert_eq!(name.data.as_ref(), b"A\0\0\0");
        }
    }

    fn shape_with_fill_flags(other: u32) -> Vec<u8> {
        let flags = |ty: RecordKind, value: u32| {
            let mut payload = 0x01bfu16.to_le_bytes().to_vec();
            payload.extend_from_slice(&value.to_le_bytes());
            wire::encode(ty.raw(), 3, 1, &payload).unwrap()
        };
        wire::container(
            RecordKind::SpContainer.raw(),
            0,
            &[
                wire::encode(RecordKind::Sp.raw(), 2, 1, &[0; 8]).unwrap(),
                flags(RecordKind::Opt, 0x0010_0000),
                flags(RecordKind::TertiaryOpt, other),
            ],
        )
        .unwrap()
    }

    #[test]
    fn solid_paint_overrides_only_an_inherited_pattern() {
        let mut fields = Fields::default();
        let mut defaults =
            DrawingDefaults::read(Some(0), &Default::default(), Limits::default()).unwrap();
        defaults.values.insert(Id::FillType.raw(), 7);
        let change = DrawingChange::Fill(Some([255, 170, 0]));
        fields.apply(&change, &defaults).unwrap();
        assert_eq!(fields.get(Id::FillType).unwrap(), Some(0));
        assert_eq!(defaults.scalar(Id::FillType), Some(7));
        fields.set(Id::FillType, 7).unwrap();
        assert!(fields.apply(&change, &defaults).is_err());
    }

    #[test]
    fn only_competing_boolean_bits_block_the_change() {
        let paint = DrawingChange::Fill(Some([2, 4, 6]));
        let change = std::slice::from_ref(&paint);
        let different = shape_with_fill_flags(0x0060_0000);
        let result = rewrite(
            &different,
            change,
            Limits::default(),
            &Default::default(),
            false,
        )
        .unwrap();
        assert_eq!(
            wire::child_list(&different).unwrap().last(),
            wire::child_list(&result).unwrap().last()
        );
        let competing = shape_with_fill_flags(0x0010_0000);
        assert!(matches!(
            rewrite(
                &competing,
                change,
                Limits::default(),
                &Default::default(),
                false
            ),
            Err(Error::Refused(Refusal::UnsupportedElement { .. }))
        ));
        assert!(
            rewrite(
                &competing,
                &[DrawingChange::Name("Fresh".into())],
                Limits::default(),
                &Default::default(),
                false
            )
            .is_ok()
        );
    }
}
