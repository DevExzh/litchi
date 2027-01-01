//! Positional Word picture compatibility wrappers.

pub const MAX_PICTURE_COMPATIBILITY_RECORDS: usize = 65_536;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PictureCompatibilityKind {
    /// Preferred Word 97-2002 shape picture (`shppict`).
    ShapePicture,
    /// Compatibility fallback picture (`nonshppict`).
    NonShapePicture,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PictureCompatibilityRecord {
    /// UTF-8 byte position in visible document text.
    pub position: usize,
    /// Wrapper kind.
    pub kind: PictureCompatibilityKind,
    /// Index into `Tree::pictures()`.
    pub picture_index: usize,
}

impl PictureCompatibilityRecord {
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn validate(&self, body: &str, picture_count: usize) -> crate::Result<()> {
        if body.get(self.position..self.position).is_none() {
            return Err(crate::Error::MalformedDocument(
                "RTF picture-compatibility position is not a UTF-8 body boundary".to_string(),
            ));
        }
        if self.picture_index >= picture_count {
            return Err(crate::Error::MalformedDocument(
                "RTF picture-compatibility index is outside the picture store".to_string(),
            ));
        }
        Ok(())
    }
}

impl crate::model::provenance::TextProvenance {
    pub(crate) fn pair_pictures(
        &mut self,
        pictures: &[crate::Picture<'_>],
        first: usize,
        second: usize,
    ) {
        let (Some(shape), Some(fallback)) = (pictures.get(first), pictures.get(second)) else {
            return;
        };
        let preferred = if self.placements.is_some() {
            prefer_for_conversion(shape, fallback)
        } else {
            readable(shape) || !readable(fallback)
        };
        self.picture_selection.resize(first, None);
        self.picture_selection
            .extend([Some(preferred), Some(!preferred)]);
    }
}

// All three Word targets can embed the bitmap directly. Prefer it to
// rasterizing a Macintosh PICT, which can fail or be disabled by policy.
pub(crate) fn prefer_for_conversion(
    shape: &crate::Picture<'_>,
    fallback: &crate::Picture<'_>,
) -> bool {
    use crate::{ImageType, picture::detect_image_type};
    let needs_conversion = shape.image_type == ImageType::Pict
        && detect_image_type(shape.data()) == ImageType::Unknown
        && matches!(
            detect_image_type(fallback.data()),
            ImageType::Png | ImageType::Jpeg
        );
    (!needs_conversion && readable(shape)) || !readable(fallback)
}

// A blip type can survive a lost or truncated payload. Check the framing
// without decoding an image on every open.
pub(crate) fn readable(picture: &crate::Picture<'_>) -> bool {
    use crate::ImageType;
    let data = picture.data();
    match crate::picture::detect_image_type(data) {
        ImageType::Png => ends(data, b"IEND\xaeB\x60\x82"),
        ImageType::Jpeg => jpeg_scan(data).map_or_else(
            || data.ends_with(b"\xff\xd9"),
            |scan| ends(scan, b"\xff\xd9"),
        ),
        ImageType::Unknown => {
            matches!(data.get(..4), Some([1 | 2, 0, 9, 0]))
                || matches!(picture.image_type, ImageType::Pict | ImageType::Dib)
        },
        _ => true,
    }
}

// Cameras and editors may append their own data to a complete image.
fn ends(data: &[u8], mark: &[u8]) -> bool {
    data.windows(mark.len()).rev().any(|bytes| bytes == mark)
}

/// The data from the first scan on. The segments before it can hold a
/// thumbnail with an end mark of its own.
fn jpeg_scan(data: &[u8]) -> Option<&[u8]> {
    let mut rest = data.strip_prefix(b"\xff\xd8")?;
    loop {
        let [0xff, marker, body @ ..] = rest else {
            return None;
        };
        rest = match marker {
            0xff => rest.get(1..)?,
            0xda => return Some(body),
            _ => body.get(usize::from(u16::from_be_bytes(*body.first_chunk()?))..)?,
        };
    }
}

impl crate::Package {
    /// Whether this raw picture is the unused rendition of a Word picture pair.
    #[must_use]
    pub fn picture_is_alternate(&self, index: usize) -> bool {
        self.model().text_provenance().picture_selection.get(index) == Some(&Some(false))
    }
}

impl crate::model::provenance::InlinePicture {
    pub(crate) fn partner(&self, package: &crate::Package) -> Option<usize> {
        package
            .model()
            .text_provenance()
            .picture_selection
            .get(self.index)?
            .as_ref()?;
        match self.wrapper? {
            PictureCompatibilityKind::ShapePicture => self.index.checked_add(1),
            PictureCompatibilityKind::NonShapePicture => self.index.checked_sub(1),
        }
    }
}
