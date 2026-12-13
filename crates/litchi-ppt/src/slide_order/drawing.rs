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

/// A direct OfficeArt property change. Fixed-point values use signed 16.16
/// units. Insets and stroke widths are in EMUs.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum DrawingChange {
    /// A nonempty Unicode name for a shape other than a placeholder.
    Name(String),
    /// A nonempty Unicode description.
    Description(String),
    /// A solid RGB fill or no fill.
    Fill(Option<[u8; 3]>),
    /// A solid RGB stroke or no stroke.
    Line(Option<[u8; 3]>),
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

impl Transaction {
    pub(crate) fn set_slide_background(&mut self, position: Position, rgb: [u8; 3]) -> Result<()> {
        use super::blank::{find_nested, replace_nested};
        use crate::RecordType;
        // The background SpContainer is a direct child of the DgContainer.
        // Ordinary shapes are children of its SpgrContainer.
        const PATH: &[u16] = &[RecordType::PPDrawing as u16, 0xf002, 0xf004];
        const ATOM: &[u16] = &[RecordType::SlideAtom as u16];
        let missing = || unsupported("the slide needs a unique background shape and slide atom");
        let limits = crate::odraw::limits_for_source(self.source.limits());
        self.stage_records(Some(position), false, |view| {
            let source = view.slide.ok_or_else(missing)?.bytes;
            let atom = find_nested(source, ATOM)?.ok_or_else(missing)?;
            if atom.len() != 32 || atom[..2] != [2, 0] {
                return Err(missing());
            }
            let shape = find_nested(source, PATH)?.ok_or_else(missing)?;
            let sp = find_nested(shape, &[RecordKind::Sp.raw()])?.ok_or_else(missing)?;
            if super::read_payload_u32(sp, 12)? & 0x400 == 0 {
                return Err(missing());
            }
            for child in wire::children(shape)? {
                let child = child?;
                let kind = wire::record_type(child)?;
                if kind == RecordKind::Opt.raw() {
                    let (record, _) =
                        Record::parse(child, 0, limits).map_err(PackageError::from)?;
                    let props = Props::parse(&record, limits).map_err(PackageError::from)?;
                    if props.get_int(Id::FillOpacity).is_some_and(|v| v != 65536) {
                        return Err(unsupported("the background must be opaque"));
                    }
                } else if kind == RecordKind::SecondaryOpt.raw()
                    || kind == RecordKind::TertiaryOpt.raw()
                {
                    let (record, _) =
                        Record::parse(child, 0, limits).map_err(PackageError::from)?;
                    let props = Props::parse(&record, limits).map_err(PackageError::from)?;
                    if props.iter().any(|p| (384..=447).contains(&p.raw_id())) {
                        return Err(unsupported("the slide has additional fill properties"));
                    }
                }
            }
            // A local RGB override must stay independent of the color scheme.
            let result = rewrite(
                shape,
                &[DrawingChange::Fill(Some(rgb))],
                limits,
                &super::effective::Defaults::default(),
                false,
            )?;
            let slide = if result == shape {
                None
            } else {
                let updated = replace_nested(source, PATH, wire::payload(&result)?)?;
                let mut layout = wire::payload(atom)?.to_vec();
                layout[20] &= !4; // fMasterBackground in SlideAtom
                Some(replace_nested(&updated, ATOM, &layout)?)
            };
            Ok(Replacement {
                slide,
                document: None,
            })
        })
        .map(drop)
    }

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
        for change in changes {
            use DrawingChange::*;
            let allowed = match change {
                // Importers can replace the named OfficeArt shape with a
                // presentation placeholder, discarding its wzName.
                Name(_) if matches!(shape, ShapeEnum::Placeholder(_)) => {
                    return Err(unsupported("placeholder names are lost on import"));
                },
                Name(_) if shape.as_media_frame().is_some() => {
                    return Err(unsupported("media names are replaced on import"));
                },
                Name(_) | Description(_) if matches!(shape, ShapeEnum::Table(_)) => {
                    return Err(unsupported("table labels are lost on import"));
                },
                Name(_) | Description(_) => cell.is_none(),
                Preset(_) => cell.is_none() && matches!(shape, ShapeEnum::AutoShape(_)),
                LockAspect(_) => matches!(shape, ShapeEnum::Group(_)),
                Hidden(_) => cell.is_none(),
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
        self.stage_records(Some(position), false, |view| {
            let original = view
                .slide
                .ok_or_else(|| unsupported("the slide has no drawing"))?
                .bytes;
            let updated =
                crate::hyperlink::edit::rewrite_slide_shape(original, id, &mut |bytes| {
                    rewrite(bytes, changes, limits, &defaults, attached)
                })?;
            Ok(Replacement {
                slide: (updated != original).then_some(updated),
                document: None,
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
            Id::LineOpacity | Id::FillOpacity | Id::PictureContrast => Some(65536),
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
    fn label(&mut self, id: Id, text: &str) -> Result<()> {
        if text.is_empty() || text.contains('\0') || text.encode_utf16().count() > 32767 {
            return Err(invalid("a label needs 1 to 32767 UTF-16 units without NUL"));
        }
        // [MS-ODRAW] 2.3.4.1–2.3.4.4 leave fBid undefined for these
        // complex strings. Preserve the producer's bit on replacement.
        let flags = self.0.get(&id.raw()).map_or(0x8000, |f| f.flags);
        if flags & 0x8000 == 0 {
            return Err(unsupported("the shape label has an unexpected encoding"));
        }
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
            Hidden(on) | LockAspect(on) => {
                let (terminal, mask) = if matches!(change, Hidden(_)) {
                    (0x03bf, 2)
                } else {
                    (0x007f, 1 << 7)
                };
                if self.flag(inherited, terminal, mask)?.unwrap_or(false) == *on {
                    return Ok(());
                }
                self.bit(terminal, mask, *on)
            },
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
            Preset(_) => Ok(()),
            Scalar(id, n) => {
                let range = match id {
                    Id::LineWidth => 0..=20_116_800,
                    Id::LineOpacity | Id::FillOpacity => 0..=65536,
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
    fn encode(&self) -> Result<Vec<u8>> {
        if self.0.len() > 4095 {
            return Err(invalid("the OfficeArt property count exceeds 4095"));
        }
        let mut data = Vec::new();
        for (&id, f) in &self.0 {
            data.extend_from_slice(&(id | f.flags).to_le_bytes());
            data.extend_from_slice(&f.value.to_le_bytes());
        }
        for f in self.0.values() {
            data.extend_from_slice(&f.data);
        }
        Ok(wire::encode(
            RecordKind::Opt.raw(),
            3,
            self.0.len() as u16,
            &data,
        )?)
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
            if fields.encode()? != child {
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
            return false;
        };
        let old = original.get(&id);
        if old == Some(field) {
            return false;
        }
        // Composite properties use the high word as a per-bit ownership
        // mask. Changing one flag leaves unrelated secondary flags intact.
        if !complex && matches!(id, 0x007f | 0x01bf | 0x01ff | 0x03bf) {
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
    let table = fields.encode()?;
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
    Ok(wire::rebuild(shape, &data)?)
}

#[cfg(test)]
mod tests {
    use super::*;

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
