//! BIFF worksheet picture properties and readback.

use super::{
    Access, BOOL, GapSpec, INT, NUMBER, PropSpec, SCALAR, TEXT, Table, Value, alias, anchor_mode,
    clearable, effect_gap, entry, flip, geometry, int, owned, read, rotation, sf, text,
    unsupported_effect, write_only, xls_gap,
};

static PICTURE_TITLE_GAP: GapSpec = xls_gap(
    "picture",
    "title",
    "wontfix (format)",
    "a legacy OfficeArt picture has a name and alternative text but no title",
);
static PICTURE_OPACITY_GAP: GapSpec = xls_gap(
    "picture",
    "opacity",
    "picture alpha",
    "OfficeArt fillOpacity applies to the background fill. Picture transparency requires image alpha.",
);
const fn picture_effect(key: &'static str) -> GapSpec {
    GapSpec {
        follow_up: "XLS picture effects",
        reason: "the XLS picture editor cannot write this effect",
        ..effect_gap("picture", key)
    }
}

static PICTURE_SHADOW_GAP: GapSpec = picture_effect("shadow");
static PICTURE_GLOW_GAP: GapSpec = unsupported_effect("picture", "glow");
static PICTURE_REFLECTION_GAP: GapSpec = unsupported_effect("picture", "reflection");
static PICTURE_SOFT_EDGE_GAP: GapSpec = unsupported_effect("picture", "softEdge");

/// Picture keys.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PictureKey {
    Name,
    Alt,
    Title,
    Decorative,
    Hyperlink,
    Crop,
    CropLeft,
    CropTop,
    CropRight,
    CropBottom,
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

keyed!(static PictureKey, PictureKey, PICTURE_TABLE, _PICTURE_INPUT, PICTURE_KEYS, [
    entry(read("name", TEXT), Access::SetAndAdd(PictureKey::Name)) => Name,
    clearable(read("alt", TEXT), Access::SetAndAdd(PictureKey::Alt)) => Alt,
    entry(write_only("title", TEXT), Access::Gap(&PICTURE_TITLE_GAP)) => Title,
    entry(read("decorative", BOOL), Access::ReadOnly) => Decorative,
    clearable(read("hyperlink", TEXT), Access::SetAndAdd(PictureKey::Hyperlink)) => Hyperlink,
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
    entry(read("crop", TEXT), Access::SetAndAdd(PictureKey::Crop)) => Crop,
    entry(write_only("opacity", TEXT), Access::Gap(&PICTURE_OPACITY_GAP)) => Pending,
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

// Set accepts percentages. Get and query use numeric edge percentages.
pub(crate) static PICTURE_PROPS: &[PropSpec] = &{
    let mut props = PICTURE_TABLE.readable();
    let mut i = 0;
    while i < props.len() {
        if PICTURE_KEYS[i].side().is_some() {
            props[i].ty = NUMBER;
        }
        i += 1;
    }
    props
};

impl PictureKey {
    pub(in crate::format::xls) const fn side(self) -> Option<usize> {
        match self {
            Self::CropLeft => Some(0),
            Self::CropTop => Some(1),
            Self::CropRight => Some(2),
            Self::CropBottom => Some(3),
            _ => None,
        }
    }

    pub(in crate::format::xls) fn formatting(self) -> bool {
        self.side().is_some() || matches!(self, Self::Crop | Self::Hyperlink)
    }
}

pub(super) fn picture_value(frame: &sf::PictureFrame, key: PictureKey) -> Option<Value<'_>> {
    let drawing = &frame.drawing;
    let format = &frame.format;
    // Prefer whole percentages and hundredths when they round back to
    // exactly the stored value. Thousandths resolve every 16.16 step.
    let percent = |n: Option<i32>| {
        let n = f64::from(n.unwrap_or(0));
        let value = n * 100.0 / 65536.0;
        let short = (value * 100.0).round() / 100.0;
        if (short * 65536.0 / 100.0).round() == n {
            short
        } else {
            (value * 1000.0).round() / 1000.0
        }
    };
    let crop = || {
        format
            .crop
            .iter()
            .any(Option::is_some)
            .then(|| format.crop.map(percent))
    };
    match key {
        PictureKey::Crop => Some(owned(crop()?.map(|v| v.to_string()).join(","))),
        PictureKey::CropLeft
        | PictureKey::CropTop
        | PictureKey::CropRight
        | PictureKey::CropBottom => Value::number(crop()?[key.side()?]),
        PictureKey::Hyperlink => format.hyperlink.as_deref().map(text),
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
        | PictureKey::Src
        | PictureKey::Anchor
        | PictureKey::FlipH
        | PictureKey::FlipV
        | PictureKey::FlipBoth
        | PictureKey::Pending => None,
    }
}

pub(crate) fn picture_props(
    frame: &sf::PictureFrame,
    omitted: &mut bool,
) -> Option<(crate::Props<'static>, usize)> {
    let drawing = &frame.drawing;
    let anchor = drawing.anchor?;
    if anchor.top_left().column() >= anchor.bottom_right().column()
        || anchor.top_left().row() >= anchor.bottom_right().row()
        || drawing.rotation.abs() > 3600.0
    {
        return None;
    }
    *omitted |= frame.extra_properties
        || [anchor.top_left(), anchor.bottom_right()]
            .iter()
            .any(|point| point.x() != 0 || point.y() != 0);
    frame
        .format
        .validate_crop(&sf::PictureFormat::default())
        .ok()?;
    let mut props = crate::Props::new();
    let mut size = 0;
    for (&key, spec) in PICTURE_KEYS.iter().zip(PICTURE_PROPS) {
        if spec.access.add
            && key.side().is_none()
            && let Some(value) = picture_value(frame, key)
        {
            let value = value.to_string();
            if key == PictureKey::Hyperlink
                && (value.is_empty()
                    || value.eq_ignore_ascii_case("none")
                    || sf::PictureFormat::validate_hyperlink(&value).is_err())
            {
                *omitted = true;
                continue;
            }
            size += value.encode_utf16().count();
            props.push(crate::Key::wire(spec.name), value);
        }
    }
    // Leave room for the anchor, OfficeArt descriptors and the IHlink
    // wrapper in the first 8224-byte worksheet drawing record.
    if size > 3800 {
        return None;
    }
    super::super::feature_write::picture::replayable(&props).then_some((props, size * 2))
}

impl super::Node<'_> {
    pub(crate) fn content(&self) -> crate::Result<Option<crate::extract::Content>> {
        use super::{Data, Item};
        use crate::extract::damaged;
        let Item::Feature(feature) = self.item() else {
            return Ok(None);
        };
        let Data::Picture(frame) = &feature.data else {
            return Ok(None);
        };
        let Some(id) = frame.source_picture_id else {
            return Ok(None);
        };
        let reader = self.file().owner().sheet_feature_reader()?;
        let Some(store) = reader.pictures()? else {
            return Ok(None);
        };
        let Some(file) = store.get(id).map_err(damaged)? else {
            return Ok(None);
        };
        Ok(Some(crate::extract::Content::legacy_picture(
            file.file_data().map_err(damaged)?.into_owned(),
            file.name(),
            file.extension(),
        )?))
    }
}
