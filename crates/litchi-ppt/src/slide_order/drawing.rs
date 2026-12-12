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
        let limits = crate::odraw::limits_for_source(self.source.limits());
        self.stage_records(Some(position), false, |view| {
            let original = view
                .slide
                .ok_or_else(|| unsupported("the slide has no drawing"))?
                .bytes;
            let updated =
                crate::hyperlink::edit::rewrite_slide_shape(original, id, &mut |bytes| {
                    rewrite(bytes, changes, limits)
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
    fn apply(&mut self, change: &DrawingChange) -> Result<()> {
        use DrawingChange::*;
        match change {
            Name(text) => self.label(Id::GroupName, text),
            Description(text) => self.label(Id::GroupDescription, text),
            Hidden(on) => self.bit(0x03bf, 2, *on),
            LockAspect(on) => self.bit(0x007f, 1 << 7, *on),
            Fill(rgb) | Line(rgb) => {
                let (paint, color, terminal, mask) = if matches!(change, Fill(_)) {
                    (Id::FillType, Id::FillColor, 0x1bf, 16)
                } else {
                    (Id::LineType, Id::LineColor, 0x1ff, 8)
                };
                if let Some([r, g, b]) = rgb {
                    if self.get(paint)?.unwrap_or(0) != 0 {
                        return Err(unsupported("only solid paint can be recolored"));
                    }
                    self.set(color, i32::from_le_bytes([*r, *g, *b, 0]))?;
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
                    Id::PictureBrightness => -32768..=32767,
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

fn rewrite(shape: &[u8], changes: &[DrawingChange], limits: Limits) -> Result<Vec<u8>> {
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
    for change in changes {
        if let DrawingChange::Preset(kind) = change {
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
        fields.apply(change)?;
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
    let old_angle = original.get(&Id::Rotation.raw()).map_or(0, |f| f.value);
    let new_angle = fields.get(Id::Rotation)?.unwrap_or(0);
    let mut rotated = None;
    if old_angle != new_angle {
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
    fn only_competing_boolean_bits_block_the_change() {
        let paint = DrawingChange::Fill(Some([2, 4, 6]));
        let change = std::slice::from_ref(&paint);
        let different = shape_with_fill_flags(0x0060_0000);
        let result = rewrite(&different, change, Limits::default()).unwrap();
        assert_eq!(
            wire::child_list(&different).unwrap().last(),
            wire::child_list(&result).unwrap().last()
        );
        let competing = shape_with_fill_flags(0x0010_0000);
        assert!(matches!(
            rewrite(&competing, change, Limits::default()),
            Err(Error::Refused(Refusal::UnsupportedElement { .. }))
        ));
        assert!(
            rewrite(
                &competing,
                &[DrawingChange::Name("Fresh".into())],
                Limits::default()
            )
            .is_ok()
        );
    }
}
