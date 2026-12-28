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

use crate::format::workbook::drawing::PICTURE_PROPS as FIELDS;
use crate::node::spec::PropSpec;
use litchi_xlsx::{Address, Rect};

pub(crate) static PICTURE_PROPS: &[PropSpec] = &{
    let mut props = [FIELDS[0]; FIELDS.len() + 2];
    let (base, extra) = props.split_at_mut(FIELDS.len());
    base.copy_from_slice(FIELDS);
    extra[0] = PropSpec::new("anchoredTo", super::TEXT);
    extra[1] = PropSpec::new("mergeAnchor", super::BOOL);
    props
};

fn area(element: &Element) -> Option<Rect> {
    let placement = element.placement?;
    placement.validate().ok()?;
    let (from, bottom, right) = match placement {
        Placement::OneCell { from, .. } => (from, from.row + 1, from.col + 1),
        Placement::TwoCell { from, to } => (
            from,
            to.row + u32::from(to.row_offset > 0),
            to.col + u32::from(to.col_offset > 0),
        ),
        _ => return None,
    };
    Rect::at(from.row, from.col, bottom, right).ok()
}

pub(super) fn value<'a>(
    element: &'a Element,
    index: usize,
    sheet: &str,
    merged: Option<bool>,
) -> Option<Value<'a>> {
    if index < FIELDS.len() {
        return picture_value(element, index);
    }
    if index == FIELDS.len() {
        let rect = area(element)?;
        let address = if rect.rows() == 1 && rect.columns() == 1 {
            rect.start().a1()
        } else {
            rect.a1()
        };
        return Some(super::owned(format!("/{sheet}/{address}")));
    }
    merged.map(Value::Bool)
}

type Anchors = std::collections::HashMap<Address, Rect>;

pub(super) fn merged(
    element: &Element,
    handle: &super::SheetHandle,
    cache: &mut std::cell::OnceCell<Option<Anchors>>,
) -> Option<bool> {
    let rect = area(element)?;
    let anchors = cache
        .get_or_init(|| {
            let ranges: Vec<_> = match handle {
                super::SheetHandle::Eager { sheet, .. } => sheet.merges().ok()?.collect(),
                super::SheetHandle::Source { sheet } => sheet.merge_ranges().ok()?,
            };
            Some(
                ranges
                    .into_iter()
                    .map(|range| (range.start(), range))
                    .collect(),
            )
        })
        .as_ref()?;
    Some(anchors.get(&rect.start()).is_some_and(|r| {
        *r == rect || matches!(element.placement, Some(Placement::OneCell { .. }))
    }))
}
