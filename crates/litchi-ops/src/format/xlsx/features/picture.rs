//! Worksheet picture properties and readback.

use super::{Element, Placement, Value, flip, geometry, int, owned, rotation, text};
use crate::format::workbook::drawing::{PICTURE_KEYS, PictureKey, ShapeKey};

pub(super) fn picture_value(element: &Element, index: usize) -> Option<Value<'_>> {
    let key = *PICTURE_KEYS.get(index)?;
    let percent = |v| (f64::from(v) / 1000.0).to_string();
    match key {
        PictureKey::Crop => Some(owned(element.crop?.map(percent).join(","))),
        PictureKey::CropLeft
        | PictureKey::CropTop
        | PictureKey::CropRight
        | PictureKey::CropBottom => Value::number(f64::from(element.crop?[key.side()?]) / 1000.0),
        PictureKey::Opacity => Value::number(f64::from(element.opacity?) / 100_000.0),
        PictureKey::Name => element.name.as_deref().map(text),
        PictureKey::Alt => element.description.as_deref().map(text),
        PictureKey::Title => element.title.as_deref().map(text),
        PictureKey::Decorative => element.decorative.then_some(Value::Bool(true)),
        PictureKey::Hyperlink => element.hyperlink.as_deref().map(text),
        PictureKey::X => geometry(element, 0),
        PictureKey::Y => geometry(element, 1),
        PictureKey::Width => geometry(element, 2),
        PictureKey::Height => geometry(element, 3),
        PictureKey::AnchorMode => match element.placement? {
            Placement::OneCell { .. } => Some(Value::Token("oneCell")),
            Placement::Absolute { .. } => Some(Value::Token("absolute")),
            _ => None,
        },
        PictureKey::Rotation => rotation(element),
        PictureKey::Flip => flip(element.flip_h, element.flip_v),
        PictureKey::ContentType => element
            .image
            .as_ref()
            .map(|image| text(&image.content_type)),
        PictureKey::FileSize => element
            .image
            .as_ref()
            .map(|image| int(i64::try_from(image.size).unwrap_or(i64::MAX))),
        PictureKey::Src
        | PictureKey::Anchor
        | PictureKey::FlipH
        | PictureKey::FlipV
        | PictureKey::FlipBoth => None,
        PictureKey::SoftEdge => super::super::effects::value(
            element.effects(crate::format::paint::project)?,
            ShapeKey::SoftEdge,
        ),
        PictureKey::Reflection => super::super::effects::value(
            element.effects(crate::format::paint::project)?,
            ShapeKey::Reflection,
        ),
        PictureKey::Glow => super::super::effects::value(
            element.effects(crate::format::paint::project)?,
            ShapeKey::Glow,
        ),
        PictureKey::Shadow => super::super::effects::value(
            element.effects(crate::format::paint::project)?,
            ShapeKey::Shadow,
        ),
    }
}

impl super::Node<'_> {
    pub(crate) fn dump_drawing_links(&self) -> litchi_xlsx::drawing::DrawingLinks {
        use super::{Item, SheetHandle};
        match self.item() {
            Item::Sheet(sheet) if sheet.handle.is_grid() => match &sheet.handle {
                SheetHandle::Source { sheet } => sheet.drawing_links(),
                SheetHandle::Eager { sheet, .. } => sheet.drawing_links(),
            }
            .unwrap_or_default(),
            _ => Default::default(),
        }
    }
}
