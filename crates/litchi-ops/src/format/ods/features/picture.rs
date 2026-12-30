//! ODS picture properties and their projection from drawing frames.
use super::{
    Access, BOOL, GapSpec, INT, NUMBER, Ods, PropSpec, SCALAR, TEXT, Table, Value, alias,
    clearable, drawing_gap, entry, geometry, int, ods_gap, owned, read, sf, text, write_only,
};
use crate::format::ods::drawing;

static PICTURE_LINK_GAP: GapSpec = ods_gap(
    "picture",
    "hyperlink",
    "follow-up: ODS picture hyperlinks",
    "Excel omits pictures inside an OpenDocument hyperlink.",
);
static PICTURE_FLIP_GAP: GapSpec = drawing_gap("picture", "flip");
static PICTURE_FLIP_H_GAP: GapSpec = drawing_gap("picture", "flipH");
static PICTURE_FLIP_V_GAP: GapSpec = drawing_gap("picture", "flipV");
static PICTURE_FLIP_BOTH_GAP: GapSpec = drawing_gap("picture", "flipBoth");
static PICTURE_GLOW_GAP: GapSpec = drawing_gap("picture", "glow");
static PICTURE_REFLECTION_GAP: GapSpec = drawing_gap("picture", "reflection");
static PICTURE_SOFT_EDGE_GAP: GapSpec = drawing_gap("picture", "softEdge");
/// Picture keys.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PictureKey {
    Opacity,
    Shadow,
    Name,
    Alt,
    Title,
    Decorative,
    Hyperlink,
    X,
    Y,
    Width,
    Height,
    Anchor,
    Rotation,
    Brightness,
    Contrast,
    Crop,
    CropLeft,
    CropTop,
    CropRight,
    CropBottom,
    AnchorMode,
    ContentType,
    FileSize,
    Src,
    Pending,
}

keyed!(static PictureKey, PictureKey, PICTURE_TABLE, PICTURE_INPUT, PICTURE_KEYS, [
    entry(read("name", TEXT), Access::SetAndAdd(PictureKey::Name)) => Name,
    clearable(read("alt", TEXT), Access::SetAndAdd(PictureKey::Alt)) => Alt,
    clearable(read("title", TEXT), Access::SetAndAdd(PictureKey::Title)) => Title,
    entry(read("decorative", BOOL), Access::ReadOnly) => Decorative,
    entry(read("hyperlink", TEXT), Access::Gap(&PICTURE_LINK_GAP)) => Hyperlink,
    entry(read("x", SCALAR), Access::SetAndAdd(PictureKey::X)) => X,
    entry(read("y", SCALAR), Access::SetAndAdd(PictureKey::Y)) => Y,
    entry(read("width", SCALAR), Access::SetAndAdd(PictureKey::Width)) => Width,
    entry(read("height", SCALAR), Access::SetAndAdd(PictureKey::Height)) => Height,
    entry(read("anchorMode", TEXT), Access::Add(PictureKey::AnchorMode)) => AnchorMode,
    entry(read("rotation", NUMBER), Access::SetAndAdd(PictureKey::Rotation)) => Rotation,
    entry(write_only("flip", TEXT), Access::Gap(&PICTURE_FLIP_GAP)) => Pending,
    entry(read("contentType", TEXT), Access::ReadOnly) => ContentType,
    entry(read("fileSize", INT), Access::ReadOnly) => FileSize,
    entry(read("src", TEXT), Access::SetAndAdd(PictureKey::Src)) => Src,
    entry(write_only("anchor", TEXT), Access::Add(PictureKey::Anchor)) => Anchor,
    entry(write_only("flipH", BOOL), Access::Gap(&PICTURE_FLIP_H_GAP)) => Pending,
    entry(write_only("flipV", BOOL), Access::Gap(&PICTURE_FLIP_V_GAP)) => Pending,
    entry(write_only("flipBoth", BOOL), Access::Gap(&PICTURE_FLIP_BOTH_GAP)) => Pending,
    entry(read("crop", TEXT), Access::SetAndAdd(PictureKey::Crop)) => Crop,
    entry(read("opacity", TEXT), Access::SetAndAdd(PictureKey::Opacity)) => Opacity,
    entry(read("shadow", TEXT), Access::SetAndAdd(PictureKey::Shadow)) => Shadow,
    entry(write_only("glow", TEXT), Access::Gap(&PICTURE_GLOW_GAP)) => Pending,
    entry(write_only("reflection", TEXT), Access::Gap(&PICTURE_REFLECTION_GAP)) => Pending,
    entry(write_only("softEdge", TEXT), Access::Gap(&PICTURE_SOFT_EDGE_GAP)) => Pending,
    entry(read("contrast", TEXT), Access::SetAndAdd(PictureKey::Contrast)) => Contrast,
    entry(read("brightness", TEXT), Access::SetAndAdd(PictureKey::Brightness)) => Brightness,
    entry(read("cropBottom", TEXT), Access::SetAndAdd(PictureKey::CropBottom)) => CropBottom,
    entry(read("cropRight", TEXT), Access::SetAndAdd(PictureKey::CropRight)) => CropRight,
    entry(read("cropTop", TEXT), Access::SetAndAdd(PictureKey::CropTop)) => CropTop,
    entry(read("cropLeft", TEXT), Access::SetAndAdd(PictureKey::CropLeft)) => CropLeft,
], [
    alias("alttext", 1),
    alias("description", 1),
    alias("image", 14),
    alias("path", 14),
    alias("link", 4),
    alias("srcRect", 19),
    alias("crop.l", 30),
    alias("crop.t", 29),
    alias("crop.r", 28),
    alias("crop.b", 27),
]);

// As in XLSX, accept percentage strings and expose opacity as a fraction.
pub(crate) static PICTURE_PROPS: &[PropSpec] = &{
    let mut props = [PICTURE_INPUT[0]; PICTURE_INPUT.len()];
    let mut i = 0;
    while i < props.len() {
        props[i] = PICTURE_INPUT[i];
        if matches!(
            PICTURE_KEYS[i],
            PictureKey::Opacity | PictureKey::Brightness | PictureKey::Contrast
        ) || PICTURE_KEYS[i].side().is_some()
        {
            props[i].ty = NUMBER;
        }
        i += 1;
    }
    props
};

fn anchor_mode(drawing: &sf::Drawing) -> Value<'static> {
    Value::Token(match (drawing.cell, drawing.end_cell) {
        (None, _) => "absolute",
        (Some(_), Some(_)) => "twoCell",
        (Some(_), None) => "oneCell",
    })
}

/// The media type of a picture by its file name.
pub(super) fn media_type(path: &str) -> Option<&'static str> {
    let extension = path.rsplit('.').next()?.to_ascii_lowercase();
    Some(match extension.as_str() {
        "png" => "image/png",
        "jpg" | "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "svg" => "image/svg+xml",
        "bmp" => "image/bmp",
        "tif" | "tiff" => "image/tiff",
        "emf" => "image/x-emf",
        "wmf" => "image/x-wmf",
        _ => return None,
    })
}

pub(super) fn picture_value<'a>(
    frame: &'a drawing::Frame,
    file: &Ods,
    index: usize,
) -> Option<Value<'a>> {
    let drawing = &frame.drawing;
    let image = &frame.image;
    let format = &frame.format;
    let key = *PICTURE_KEYS.get(index)?;
    if matches!(
        key,
        PictureKey::Src | PictureKey::Brightness | PictureKey::Contrast | PictureKey::Hyperlink
    ) && (frame.role == sf::drawing::Role::Preview || !file.standard_drawings())
    {
        return None;
    }
    match key {
        PictureKey::Name => drawing.name.as_deref().map(text),
        PictureKey::Alt => drawing.description.as_deref().map(text),
        PictureKey::Title => drawing.title.as_deref().map(text),
        PictureKey::X => geometry(drawing, 0),
        PictureKey::Y => geometry(drawing, 1),
        PictureKey::Width => geometry(drawing, 2),
        PictureKey::Height => geometry(drawing, 3),
        PictureKey::AnchorMode => Some(anchor_mode(drawing)),
        PictureKey::ContentType => drawing
            .image
            .as_deref()
            .and_then(media_type)
            .map(Value::Token),
        PictureKey::Rotation => Value::number(image.rotation?),
        PictureKey::Crop => Some(owned(
            image
                .crop(file, drawing, format)?
                .map(|v| v.to_string())
                .join(","),
        )),
        _ if key.side().is_some() => Value::number(image.crop(file, drawing, format)?[key.side()?]),
        PictureKey::FileSize => image.size.map(int),
        PictureKey::Src => drawing
            .image
            .as_deref()
            .filter(|path| {
                !path
                    .trim_start()
                    .get(..5)
                    .is_some_and(|p| p.eq_ignore_ascii_case("data:"))
            })
            .map(text),
        PictureKey::Hyperlink => format
            .iter()
            .find(|p| p.0 == sf::drawing::Attr::Link)
            .map(|p| text(&p.1)),
        PictureKey::Decorative | PictureKey::Anchor | PictureKey::Pending => None,
        _ => drawing::value(format, key.attr()?),
    }
}

impl super::Node<'_> {
    pub(crate) fn content(&self) -> crate::Result<Option<crate::extract::Content>> {
        use super::{Data, Item};
        use crate::format::ods::OdsOwner;
        let Item::Feature(feature) = self.item() else {
            return Ok(None);
        };
        let Data::Drawing(frame) = &feature.data else {
            return Ok(None);
        };
        if let Some(range) = &frame.inline {
            let encoded = self
                .file()
                .format_xml()?
                .as_bytes()
                .get(range.clone())
                .ok_or_else(|| {
                    crate::Error::new(crate::Code::CorruptFile, "invalid inline picture range")
                })?;
            let bytes = crate::format::odf_picture::decode_inline(encoded)?;
            return Ok(Some(crate::extract::Content::new(bytes, None)));
        }
        let Some(href) = frame.drawing.image.as_deref() else {
            return Ok(None);
        };
        let Ok(path) = litchi_odf_common::package::resolve_package_path(href) else {
            return Ok(None);
        };
        let resource = match self.file().owner() {
            OdsOwner::Eager { package, .. } => package.resource(&path),
            #[cfg(any(unix, windows))]
            OdsOwner::Source { spreadsheet, .. } => spreadsheet.embedded_picture(&path),
            OdsOwner::Flat(_) => return Ok(None),
        }?;
        Ok(resource.map(|r| crate::extract::Content::new(r.as_bytes().to_vec(), Some(&path))))
    }
}

// Use the pre-edit drawing list. Several frames can share one image, so
// checking the image parts that disappear would miss some deleted frames.
impl Ods {
    pub(in crate::format::ods) fn lost_drawings(
        &self,
        sheet: u32,
        row: bool,
        at: u32,
    ) -> Vec<String> {
        use super::{Data, Kind, drawings};
        let mut lost = Vec::new();
        if self.format_xml().is_ok_and(|xml| {
            ![":image", ":custom-shape", ":rect", ":ellipse"]
                .iter()
                .any(|tag| xml.contains(tag))
        }) {
            return lost;
        }
        for (kind, label) in [(Kind::Picture, "picture"), (Kind::Shape, "shape")] {
            let Ok(frames) = drawings(self, sheet, kind) else {
                lost.push("Could not identify drawings removed with the ODS line".to_owned());
                break;
            };
            for (index, data) in frames.iter().enumerate() {
                let Data::Drawing(frame) = data else { continue };
                let Some((r, c)) = frame.drawing.cell else {
                    continue;
                };
                if (if row { r } else { c }) == at {
                    let name = frame.drawing.name.as_deref().unwrap_or_default();
                    lost.push(format!("Removing the anchor cell also removed {label} '{name}' (/sheet[{}]/{label}[{}])", sheet+1,index+1));
                }
            }
        }
        lost
    }
}
