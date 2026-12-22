//! Worksheet picture properties and readback.

use super::{
    Access, BOOL, Element, GapSpec, INT, NUMBER, Placement, PropSpec, SCALAR, TEXT, Table, Value,
    alias, clearable, effect_gap, entry, flip, geometry, int, owned, read, rotation, text,
    write_only,
};

const fn picture_effect(key: &'static str) -> GapSpec {
    GapSpec {
        follow_up: "worksheet picture effects",
        reason: "worksheet pictures do not support writing this effect",
        ..effect_gap("picture", key)
    }
}

static PICTURE_SHADOW_GAP: GapSpec = picture_effect("shadow");
static PICTURE_GLOW_GAP: GapSpec = picture_effect("glow");
static PICTURE_REFLECTION_GAP: GapSpec = picture_effect("reflection");
static PICTURE_SOFT_EDGE_GAP: GapSpec = picture_effect("softEdge");

/// Picture keys.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PictureKey {
    Name,
    Alt,
    Title,
    Decorative,
    Crop,
    CropLeft,
    CropTop,
    CropRight,
    CropBottom,
    Opacity,
    Hyperlink,
    X,
    Y,
    Width,
    Height,
    AnchorMode,
    Rotation,
    Flip,
    ContentType,
    FileSize,
    Src,
    Anchor,
    FlipH,
    FlipV,
    FlipBoth,
    Pending,
}

keyed!(static PictureKey, PictureKey, PICTURE_TABLE, PICTURE_INPUT, PICTURE_KEYS, [
    entry(read("name", TEXT), Access::SetAndAdd(PictureKey::Name)) => Name,
    clearable(read("alt", TEXT), Access::SetAndAdd(PictureKey::Alt)) => Alt,
    entry(read("title", TEXT), Access::SetAndAdd(PictureKey::Title)) => Title,
    entry(read("decorative", BOOL), Access::SetAndAdd(PictureKey::Decorative)) => Decorative,
    clearable(read("hyperlink", TEXT), Access::SetAndAdd(PictureKey::Hyperlink)) => Hyperlink,
    entry(read("x", SCALAR), Access::SetAndAdd(PictureKey::X)) => X,
    entry(read("y", SCALAR), Access::SetAndAdd(PictureKey::Y)) => Y,
    entry(read("width", SCALAR), Access::SetAndAdd(PictureKey::Width)) => Width,
    entry(read("height", SCALAR), Access::SetAndAdd(PictureKey::Height)) => Height,
    entry(read("anchorMode", TEXT), Access::Add(PictureKey::AnchorMode)) => AnchorMode,
    entry(read("rotation", NUMBER), Access::SetAndAdd(PictureKey::Rotation)) => Rotation,
    entry(read("flip", TEXT), Access::SetAndAdd(PictureKey::Flip)) => Flip,
    entry(read("contentType", TEXT), Access::ReadOnly) => ContentType,
    entry(read("fileSize", INT), Access::ReadOnly) => FileSize,
    // `set src` replaces the image.
    entry(write_only("src", TEXT), Access::SetAndAdd(PictureKey::Src)) => Src,
    entry(write_only("anchor", TEXT), Access::Add(PictureKey::Anchor)) => Anchor,
    entry(write_only("flipH", BOOL), Access::SetAndAdd(PictureKey::FlipH)) => FlipH,
    entry(write_only("flipV", BOOL), Access::SetAndAdd(PictureKey::FlipV)) => FlipV,
    entry(write_only("flipBoth", BOOL), Access::SetAndAdd(PictureKey::FlipBoth)) => FlipBoth,
    entry(read("crop", TEXT), Access::SetAndAdd(PictureKey::Crop)) => Crop,
    entry(read("opacity", TEXT), Access::SetAndAdd(PictureKey::Opacity)) => Opacity,
    entry(read("cropLeft", TEXT), Access::SetAndAdd(PictureKey::CropLeft)) => CropLeft,
    entry(read("cropTop", TEXT), Access::SetAndAdd(PictureKey::CropTop)) => CropTop,
    entry(read("cropRight", TEXT), Access::SetAndAdd(PictureKey::CropRight)) => CropRight,
    entry(read("cropBottom", TEXT), Access::SetAndAdd(PictureKey::CropBottom)) => CropBottom,
    entry(write_only("shadow", TEXT), Access::Gap(&PICTURE_SHADOW_GAP)) => Pending,
    entry(write_only("glow", TEXT), Access::Gap(&PICTURE_GLOW_GAP)) => Pending,
    entry(write_only("reflection", TEXT), Access::Gap(&PICTURE_REFLECTION_GAP)) => Pending,
    entry(write_only("softEdge", TEXT), Access::Gap(&PICTURE_SOFT_EDGE_GAP)) => Pending,
], [
    alias("alttext", 1),
    alias("description", 1),
    alias("image", 14),
    alias("path", 14),
    alias("srcRect", 19),
    alias("crop.l", 21),
    alias("crop.t", 22),
    alias("crop.r", 23),
    alias("crop.b", 24),
]);

// Accept percentage strings on write while exposing the same numeric
// crop edges and opacity as a presentation picture.
pub(crate) static PICTURE_PROPS: &[PropSpec] = &{
    let mut props = [PICTURE_INPUT[0]; PICTURE_INPUT.len()];
    let mut i = 0;
    while i < props.len() {
        props[i] = PICTURE_INPUT[i];
        if PICTURE_KEYS[i].side().is_some() || matches!(PICTURE_KEYS[i], PictureKey::Opacity) {
            props[i].ty = NUMBER;
        }
        i += 1;
    }
    props
};

impl PictureKey {
    pub(in crate::format::xlsx) const fn side(self) -> Option<usize> {
        match self {
            Self::CropLeft => Some(0),
            Self::CropTop => Some(1),
            Self::CropRight => Some(2),
            Self::CropBottom => Some(3),
            _ => None,
        }
    }
}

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
        | PictureKey::FlipBoth
        | PictureKey::Pending => None,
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
