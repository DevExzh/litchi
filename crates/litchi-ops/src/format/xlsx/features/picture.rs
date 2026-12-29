//! Worksheet picture properties and readback.

use super::{Element, Placement, Value, flip, geometry, int, rotation, text};
use crate::format::workbook::drawing::{PICTURE_KEYS, PictureKey};

pub(super) fn picture_value(element: &Element, index: usize) -> Option<Value<'_>> {
    let key = *PICTURE_KEYS.get(index)?;
    match key {
        PictureKey::Crop
        | PictureKey::CropLeft
        | PictureKey::CropTop
        | PictureKey::CropRight
        | PictureKey::CropBottom
        | PictureKey::Opacity => key.percentage(element.crop, element.opacity),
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
        PictureKey::SoftEdge | PictureKey::Reflection | PictureKey::Glow | PictureKey::Shadow => {
            super::super::effects::value(
                element.effects(crate::format::paint::project)?,
                key.effect()?,
            )
        },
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

impl super::Node<'_> {
    pub(crate) fn content(
        &self,
        eager: &std::cell::OnceCell<litchi_opc::OpcPackage>,
    ) -> crate::Result<Option<crate::extract::Content>> {
        use super::{Data, Item, XlsxOwner};
        use crate::extract::Content;
        let Item::Feature(feature) = self.item() else {
            return Ok(None);
        };
        let uri = match &feature.data {
            Data::Drawing(drawing) => drawing
                .image
                .as_ref()
                .map(|image| litchi_opc::PackURI::new(&image.part))
                .transpose()
                .map_err(litchi_opc::OpcError::from)?,
            Data::Ole(item) => item.content.as_ref().map(|part| part.name.clone()),
            _ => None,
        };
        let Some(uri) = uri else { return Ok(None) };
        let owner = &self.file().0.owner;
        owner.finish(|| {
            match owner {
                XlsxOwner::Eager(p) => {
                    Content::eager(eager.get_or_init(|| p.clone().into_plain_opc()), &uri)
                },
                XlsxOwner::Source(p) => Content::source(p.source_backed_package()?, &uri),
            }
            .map(Some)
        })
    }
}
