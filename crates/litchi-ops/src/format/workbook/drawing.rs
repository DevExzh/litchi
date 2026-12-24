//! Shape and picture properties of worksheet drawings.
use super::feature::{
    BOOL, DRAWING_COLOR, FONT_SIZE, INT, NUMBER, SCALAR, TEXT, alias, clearable, entry, keyed,
    read, write_only,
};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Table};

pub(crate) mod effects;

/// Shape keys.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum ShapeKey {
    Name,
    Text,
    Geometry,
    X,
    Y,
    Width,
    Height,
    Fill,
    Line,
    Font,
    Size,
    Bold,
    Italic,
    Underline,
    Color,
    Align,
    Valign,
    Rotation,
    Flip,
    Hyperlink,
    Alt,
    Anchor,
    FlipH,
    FlipV,
    FlipBoth,
    Margin,
    GradientFill,
    Shadow,
    Glow,
    Reflection,
    SoftEdge,
}

keyed!(static ShapeKey, ShapeKey, SHAPE_TABLE, SHAPE_PROPS, SHAPE_KEYS, [
    entry(read("name", TEXT), Access::SetAndAdd(ShapeKey::Name)) => Name,
    entry(read("text", TEXT), Access::SetAndAdd(ShapeKey::Text)) => Text,
    entry(read("geometry", TEXT), Access::SetAndAdd(ShapeKey::Geometry)) => Geometry,
    entry(read("x", SCALAR), Access::SetAndAdd(ShapeKey::X)) => X,
    entry(read("y", SCALAR), Access::SetAndAdd(ShapeKey::Y)) => Y,
    entry(read("width", SCALAR), Access::SetAndAdd(ShapeKey::Width)) => Width,
    entry(read("height", SCALAR), Access::SetAndAdd(ShapeKey::Height)) => Height,
    entry(read("fill", TEXT), Access::SetAndAdd(ShapeKey::Fill)) => Fill,
    entry(read("line", TEXT), Access::SetAndAdd(ShapeKey::Line)) => Line,
    entry(read("font", TEXT), Access::SetAndAdd(ShapeKey::Font)) => Font,
    entry(read("size", FONT_SIZE), Access::SetAndAdd(ShapeKey::Size)) => Size,
    entry(read("bold", BOOL), Access::SetAndAdd(ShapeKey::Bold)) => Bold,
    entry(read("italic", BOOL), Access::SetAndAdd(ShapeKey::Italic)) => Italic,
    entry(read("underline", TEXT), Access::SetAndAdd(ShapeKey::Underline)) => Underline,
    entry(read("color", DRAWING_COLOR), Access::SetAndAdd(ShapeKey::Color)) => Color,
    entry(read("align", TEXT), Access::SetAndAdd(ShapeKey::Align)) => Align,
    entry(read("valign", TEXT), Access::SetAndAdd(ShapeKey::Valign)) => Valign,
    entry(read("rotation", NUMBER), Access::SetAndAdd(ShapeKey::Rotation)) => Rotation,
    entry(read("flip", TEXT), Access::SetAndAdd(ShapeKey::Flip)) => Flip,
    clearable(read("hyperlink", TEXT), Access::SetAndAdd(ShapeKey::Hyperlink)) => Hyperlink,
    clearable(read("alt", TEXT), Access::SetAndAdd(ShapeKey::Alt)) => Alt,
    entry(write_only("anchor", TEXT), Access::Add(ShapeKey::Anchor)) => Anchor,
    entry(write_only("flipH", BOOL), Access::SetAndAdd(ShapeKey::FlipH)) => FlipH,
    entry(write_only("flipV", BOOL), Access::SetAndAdd(ShapeKey::FlipV)) => FlipV,
    entry(write_only("flipBoth", BOOL), Access::SetAndAdd(ShapeKey::FlipBoth)) => FlipBoth,
    entry(read("margin", TEXT), Access::SetAndAdd(ShapeKey::Margin)) => Margin,
    clearable(read("gradientFill", TEXT), Access::SetAndAdd(ShapeKey::GradientFill)) => GradientFill,
    clearable(read("shadow", TEXT), Access::SetAndAdd(ShapeKey::Shadow)) => Shadow,
    clearable(read("glow", TEXT), Access::SetAndAdd(ShapeKey::Glow)) => Glow,
    clearable(read("reflection", TEXT), Access::SetAndAdd(ShapeKey::Reflection)) => Reflection,
    clearable(read("softEdge", TEXT), Access::SetAndAdd(ShapeKey::SoftEdge)) => SoftEdge,
], [
    alias("border", 8),
    alias("font.bold", 11),
    alias("font.color", 14),
    alias("font.italic", 12),
    alias("font.name", 9),
    alias("font.size", 10),
    alias("font.underline", 13),
    alias("linecolor", 8),
    alias("preset", 2),
    alias("ref", 21),
    alias("rot", 17),
    alias("rotate", 17),
]);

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
    Shadow,
    Glow,
    Reflection,
    SoftEdge,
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
    clearable(read("shadow", TEXT), Access::SetAndAdd(PictureKey::Shadow)) => Shadow,
    clearable(read("glow", TEXT), Access::SetAndAdd(PictureKey::Glow)) => Glow,
    clearable(read("reflection", TEXT), Access::SetAndAdd(PictureKey::Reflection)) => Reflection,
    clearable(read("softEdge", TEXT), Access::SetAndAdd(PictureKey::SoftEdge)) => SoftEdge,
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
    pub(crate) fn percentage(
        self,
        crop: Option<[i32; 4]>,
        opacity: Option<i32>,
    ) -> Option<Value<'static>> {
        let percent = |v| f64::from(v) / 1000.0;
        match self {
            Self::Crop => Some(Value::Text(
                crop?.map(|v| percent(v).to_string()).join(",").into(),
            )),
            Self::Opacity => Value::number(f64::from(opacity?) / 100_000.0),
            _ => Value::number(percent(crop?[self.side()?])),
        }
    }

    pub(crate) fn effect(self) -> Option<ShapeKey> {
        match self {
            Self::Shadow => Some(ShapeKey::Shadow),
            Self::Glow => Some(ShapeKey::Glow),
            Self::Reflection => Some(ShapeKey::Reflection),
            Self::SoftEdge => Some(ShapeKey::SoftEdge),
            _ => None,
        }
    }

    pub(crate) const fn side(self) -> Option<usize> {
        match self {
            Self::CropLeft => Some(0),
            Self::CropTop => Some(1),
            Self::CropRight => Some(2),
            Self::CropBottom => Some(3),
            _ => None,
        }
    }
}
