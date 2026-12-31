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
    /// Retain an existing picture or texture fill without reading its bytes.
    KeepImage,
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
    /// Set all row heights in master units.
    RowHeight(i32),
    /// Set one row height in master units.
    ResizeRow(Position, i32),
    /// Set one column width in master units.
    ResizeColumn(Position, i32),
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
mod pattern;
pub(super) mod pictures;
pub(super) mod references;
mod stops;

pub use background::{BackgroundEdit, BackgroundTarget};
pub use gradient::LinearGradient;

impl Transaction {
    pub(crate) fn set_drawing(
        &mut self,
        target: Target,
        members: &[usize],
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
        let (siblings, index) =
            super::stacking::member(slide.shapes()?, target.shape().get(), members, None)?;
        let shape = siblings
            .get(index)
            .ok_or(Error::Refused(Refusal::ElementNotFound {
                element: "shape",
            }))?;
        let id = match cell {
            Some((r, c)) => self.table_cell_ids(target, r, c, true)?.0,
            None => crate::text_edit::native_shape_id(shape),
        };
        let mut grid = false;
        let mut current_name = shape.name();
        for change in changes {
            use DrawingChange::*;
            let allowed = match change {
                TableBorder(..) | ColumnWidths(_) | RowHeight(_) | ResizeRow(..)
                | ResizeColumn(..) => {
                    grid = true;
                    shape.as_table().is_some()
                        && (cell.is_none() || matches!(change, TableBorder(..)))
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
                Preset(kind) => {
                    cell.is_none()
                        && (matches!(shape, ShapeEnum::AutoShape(_))
                            || matches!(kind, 32..=40)
                                && shape.shape_type() == crate::shapes::ShapeType::Connector)
                },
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
                if matches!(
                    change,
                    Pattern(..) | Image { .. } | ClearImage | ClearPattern | KeepImage
                ) {
                    return Err(Error::Refused(Refusal::UnsupportedElement {
                        element: match change {
                            Pattern(..) | ClearPattern => "pattern",
                            KeepImage => "fill",
                            _ => "image",
                        },
                        reason: "this frame cannot take a bitmap fill",
                    }));
                }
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
        let model = self.model.clone();
        let defaults = super::effective::Defaults::for_shape(&model, &presentation, &slide);
        if let Some(paint) = changes.iter().find(|change| change.is_bitmap()) {
            use super::records::{Owner, Rewrite};
            let store = pictures::FillStore::register(&presentation, &[paint])?;
            let before = presentation.record_bytes_in_snapshot(persist_id)?;
            let after = crate::hyperlink::edit::rewrite_slide_shape(before, id, &mut |shape| {
                rewrite_fill(
                    shape,
                    changes,
                    limits,
                    &defaults,
                    attached,
                    store.slot(0),
                    None,
                )
            })?;
            if after == before {
                return Ok(());
            }
            return store.publish(
                self,
                &presentation,
                Rewrite {
                    owner: Owner::Slide(Position::new(source_position)),
                    before: before.into(),
                    after: after.into(),
                },
            );
        }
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
            None if id == Id::FillBlipName => 0xc000,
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
    fn apply(
        &mut self,
        change: &DrawingChange,
        inherited: &DrawingDefaults,
        slot: u32,
    ) -> Result<()> {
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
            KeepImage => {
                if matches!(
                    self.get(Id::FillType)?.or(inherited.scalar(Id::FillType)),
                    Some(2 | 3)
                ) && self.flag(inherited, 0x1bf, 16)? != Some(false)
                {
                    Ok(())
                } else {
                    Err(Error::Refused(Refusal::UnsupportedElement {
                        element: "fill",
                        reason: "use image to supply a picture fill",
                    }))
                }
            },
            Gradient(shade) => self.gradient(*shade),
            GradientStops { angle, stops } => self.shade_stops(stops, *angle),
            Pattern(..) | Image { .. } => self.bitmap(change, slot),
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
            TableBorder(..) | ColumnWidths(_) | RowHeight(_) | ResizeRow(..) | ResizeColumn(..) => {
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
                    id if (327..=336).contains(&id.raw()) => i32::MIN..=i32::MAX,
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

pub(super) fn rewrite(
    shape: &[u8],
    changes: &[DrawingChange],
    limits: Limits,
    defaults: &super::effective::Defaults<'_>,
    attached: bool,
) -> Result<Vec<u8>> {
    rewrite_fill(shape, changes, limits, defaults, attached, (0, false), None)
}

fn rewrite_fill(
    shape: &[u8],
    changes: &[DrawingChange],
    limits: Limits,
    defaults: &super::effective::Defaults<'_>,
    attached: bool,
    (slot, appended): (u32, bool),
    placement: Option<bitmap::Placement>,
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
    let mut set_connector = false;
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
    // A dangling fBid can coincide with the next slot. It proves
    // neither an equal image nor a new reference to that slot.
    if appended
        && fields
            .0
            .get(&Id::FillBlip.raw())
            .is_some_and(|f| f.flags == 0x4000 && f.value == slot as i32)
    {
        return Err(Error::Refused(Refusal::UnsupportedElement {
            element: if changes
                .iter()
                .any(|c| matches!(c, DrawingChange::Pattern(..)))
            {
                "pattern"
            } else {
                "image"
            },
            reason: "the previous fill refers to a missing picture store entry",
        }));
    }
    // A stored name, origin or scaling belongs to the original bitmap.
    // Leave them alone when reapplying the same image with another edit.
    let keep_image = slot != 0
        && changes
            .iter()
            .any(|c| fields.same_image(c, &inherited, slot));
    let repaint = if keep_image {
        changes
            .iter()
            .any(|c| matches!(c, DrawingChange::Scalar(Id::FillOpacity, _)))
    } else {
        fields.prepare_shade(&inherited, changes)?
    };
    for change in changes {
        if keep_image && change.is_bitmap() {
            continue;
        }
        if let DrawingChange::Preset(kind) = change {
            if matches!(kind, 32..=40) && matches!(preset, 20 | 32..=40) {
                let style = match kind {
                    32 => 0,
                    33..=36 => 1,
                    _ => 2,
                };
                // A straight Office line can have sptLine and fConnector.
                // Some producers use the preset alone, without cxstyle.
                if (*kind == preset || (*kind == 32 && preset == 20))
                    && fields
                        .get(Id::ShapeConnectorStyle)?
                        .is_none_or(|s| s == style)
                {
                    continue;
                }
                fields.set(Id::ShapeConnectorStyle, style)?;
                set_connector = true;
                preset = *kind;
                continue;
            }
            if *kind == preset {
                continue;
            }
            if !matches!(preset,1..=13|15|16|21..=23)
                || !(matches!(kind,1..=13|15|16|21..=23)
                    || preset == 1 && DrawingChange::restorable_preset(*kind))
                || fields.0.range(320..=382).next().is_some()
            {
                return Err(unsupported(
                    "geometry changes require a simple preset without custom geometry",
                ));
            }
            preset = *kind;
        }
        fields.apply(change, &inherited, slot)?;
    }
    if let Some(placement) = placement {
        fields.place(placement)?;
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
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "rotation",
                reason: "a solver rule controls the connector endpoints",
            }));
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
            if set_connector {
                let flags =
                    super::read_payload_u32(sp, 12)? | crate::odraw::Flags::CONNECTOR.bits();
                let end = data.len();
                data[end - 4..end].copy_from_slice(&flags.to_le_bytes());
            }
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
    if repaint || matches!(preset, 32..=40) {
        wire::finish_drawing_edit(shape, &mut result, 0)?;
    }
    Ok(result)
}

#[cfg(test)]
mod tests;
