//! BIFF worksheet picture properties and readback.

use super::{
    Access, BOOL, GapSpec, INT, NUMBER, PropSpec, SCALAR, TEXT, Table, Value, alias, anchor_mode,
    clearable, effect_gap, entry, flip, geometry, int, read, rotation, sf, text, write_only, xls_gap,
};

static PICTURE_TITLE_GAP: GapSpec = xls_gap(
    "picture",
    "title",
    "wontfix (format)",
    "a legacy OfficeArt picture has a name and alternative text but no title",
);
static PICTURE_CROP_GAP: GapSpec = effect_gap("picture", "crop");
static PICTURE_OPACITY_GAP: GapSpec = effect_gap("picture", "opacity");
static PICTURE_SHADOW_GAP: GapSpec = effect_gap("picture", "shadow");
static PICTURE_GLOW_GAP: GapSpec = effect_gap("picture", "glow");
static PICTURE_REFLECTION_GAP: GapSpec = effect_gap("picture", "reflection");
static PICTURE_SOFT_EDGE_GAP: GapSpec = effect_gap("picture", "softEdge");
/// Picture keys.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PictureKey {
    Name,
    Alt,
    Title,
    Decorative,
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

keyed!(PictureKey, PictureKey, PICTURE_TABLE, PICTURE_PROPS, PICTURE_KEYS, [
    entry(read("name", TEXT), Access::SetAndAdd(PictureKey::Name)) => Name,
    clearable(read("alt", TEXT), Access::SetAndAdd(PictureKey::Alt)) => Alt,
    entry(write_only("title", TEXT), Access::Gap(&PICTURE_TITLE_GAP)) => Title,
    entry(read("decorative", BOOL), Access::ReadOnly) => Decorative,
    entry(read("hyperlink", TEXT), Access::ReadOnly) => Hyperlink,
    entry(read("x", SCALAR), Access::SetAndAdd(PictureKey::X)) => X,
    entry(read("y", SCALAR), Access::SetAndAdd(PictureKey::Y)) => Y,
    entry(read("width", SCALAR), Access::SetAndAdd(PictureKey::Width)) => Width,
    entry(read("height", SCALAR), Access::SetAndAdd(PictureKey::Height)) => Height,
    entry(read("anchorMode", TEXT), Access::SetAndAdd(PictureKey::AnchorMode)) => AnchorMode,
    entry(read("rotation", NUMBER), Access::SetAndAdd(PictureKey::Rotation)) => Rotation,
    entry(read("flip", TEXT), Access::SetAndAdd(PictureKey::Flip)) => Flip,
    entry(read("contentType", TEXT), Access::ReadOnly) => ContentType,
    entry(read("fileSize", INT), Access::ReadOnly) => FileSize,
    entry(write_only("src", TEXT), Access::SetAndAdd(PictureKey::Src)) => Src,
    entry(write_only("anchor", TEXT), Access::Add(PictureKey::Anchor)) => Anchor,
    entry(write_only("flipH", BOOL), Access::SetAndAdd(PictureKey::FlipH)) => FlipH,
    entry(write_only("flipV", BOOL), Access::SetAndAdd(PictureKey::FlipV)) => FlipV,
    entry(write_only("flipBoth", BOOL), Access::SetAndAdd(PictureKey::FlipBoth)) => FlipBoth,
    entry(write_only("crop", TEXT), Access::Gap(&PICTURE_CROP_GAP)) => Pending,
    entry(write_only("opacity", TEXT), Access::Gap(&PICTURE_OPACITY_GAP)) => Pending,
    entry(write_only("shadow", TEXT), Access::Gap(&PICTURE_SHADOW_GAP)) => Pending,
    entry(write_only("glow", TEXT), Access::Gap(&PICTURE_GLOW_GAP)) => Pending,
    entry(write_only("reflection", TEXT), Access::Gap(&PICTURE_REFLECTION_GAP)) => Pending,
    entry(write_only("softEdge", TEXT), Access::Gap(&PICTURE_SOFT_EDGE_GAP)) => Pending,
], [
    alias("alttext", 1),
    alias("description", 1),
    alias("image", 14),
    alias("path", 14),
]);

pub(super) fn picture_value(drawing: &sf::Drawing, key: PictureKey) -> Option<Value<'_>> {
    match key {
        PictureKey::Name => drawing.name.as_deref().map(text),
        PictureKey::Alt => drawing.description.as_deref().map(text),
        PictureKey::X => geometry(drawing, 0),
        PictureKey::Y => geometry(drawing, 1),
        PictureKey::Width => geometry(drawing, 2),
        PictureKey::Height => geometry(drawing, 3),
        PictureKey::AnchorMode => anchor_mode(drawing),
        PictureKey::Rotation => rotation(drawing),
        PictureKey::Flip => flip(drawing.flip_h, drawing.flip_v),
        PictureKey::ContentType => drawing.image.map(|(content, _)| Value::Token(content)),
        PictureKey::FileSize => drawing.image.map(|(_, size)| int(size)),
        PictureKey::Title
        | PictureKey::Decorative
        | PictureKey::Hyperlink
        | PictureKey::Src
        | PictureKey::Anchor
        | PictureKey::FlipH
        | PictureKey::FlipV
        | PictureKey::FlipBoth
        | PictureKey::Pending => None,
    }
}
