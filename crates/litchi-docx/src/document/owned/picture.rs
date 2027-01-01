//! Picture insertion staged with a main-document edit.
//!
//! The image becomes a new media part related from the main part (a graph
//! change), and the picture a new run holding a drawing that references
//! it, so one commit publishes both.

mod svg;

use crate::document::RunAnchor;
use litchi_core::Position;

use super::super::transaction::{PictureMarkup, PictureRewrite};
use super::super::{ElementPath, Error, Refusal, Result};
use super::Edit;
use super::graph::HyperlinkTarget;
use crate::Package;
use crate::drawing::FloatingPosition;
use crate::format::ImageFormat;

const IMAGE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const STRICT_IMAGE_RELATIONSHIP: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/image";
/// EMUs per pixel at 96 DPI.
const EMUS_PER_PIXEL: i64 = 9_525;
/// The extent of a picture whose size is neither given nor readable: one
/// inch square.
const DEFAULT_EXTENT: i64 = 914_400;
/// The largest accepted extent: 22 inches, Word's page-size limit.
const MAX_EXTENT: i64 = 22 * 914_400;
/// The bounds of a DrawingML coordinate (ECMA-376 §20.1.10.16).
const MIN_COORDINATE: i64 = -27_273_042_329_600;
const MAX_COORDINATE: i64 = 27_273_042_316_900;

/// A picture to insert: the image bytes, an optional extent in EMUs, and
/// its name and description (alternative text).
///
/// Without an extent, the image's pixel size at 96 DPI is used for PNG,
/// JPEG, GIF and BMP images; when only one dimension is given, the other
/// follows the image's aspect ratio.
///
/// ```
/// use litchi_docx::document::NewPicture;
///
/// let picture = NewPicture::new(vec![0x89, b'P', b'N', b'G', b'\r', b'\n', 0x1a, b'\n'])
///     .with_size(Some(914_400), None)
///     .with_description("A logo");
/// assert_eq!(picture.description(), "A logo");
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NewPicture {
    data: Vec<u8>,
    width: Option<i64>,
    height: Option<i64>,
    name: Option<String>,
    description: String,
    crop: [Option<i32>; 4],
    floating: Option<Box<FloatingPosition>>,
    effect_extent: [i64; 4],
    decorative: bool,
    link: Option<HyperlinkTarget>,
    fallback: Option<Vec<u8>>,
}

impl NewPicture {
    /// A picture of `data` (PNG, JPEG, GIF, BMP, TIFF, EMF, WMF or SVG).
    ///
    /// An SVG image is stored beside a raster one, which readers without SVG
    /// support show: [`Self::with_fallback`], or a transparent pixel.
    #[must_use]
    pub fn new(data: Vec<u8>) -> Self {
        Self {
            data,
            width: None,
            height: None,
            name: None,
            description: String::new(),
            crop: [None; 4],
            floating: None,
            effect_extent: [0; 4],
            decorative: false,
            link: None,
            fallback: None,
        }
    }

    /// Whether `data` is an SVG image: well-formed XML without a DTD, whose
    /// root is an `svg` element.
    #[must_use]
    pub fn is_svg(data: &[u8]) -> bool {
        litchi_ooxml_common::picture::svg_root(data).is_some()
    }

    /// The intrinsic width and height of an SVG in EMUs, if present in
    /// its absolute dimensions or view box.
    #[must_use]
    pub fn svg_dimensions(data: &[u8]) -> Option<(i64, i64)> {
        svg::size(data)?
    }

    /// The raster image that stands for an SVG one.
    #[must_use]
    pub fn with_fallback(mut self, data: Vec<u8>) -> Self {
        self.fallback = Some(data);
        self
    }

    /// Mark the picture as decorative, so that assistive technology skips it.
    #[must_use]
    pub const fn with_decorative(mut self, decorative: bool) -> Self {
        self.decorative = decorative;
        self
    }

    /// The target that a click on the picture opens.
    #[must_use]
    pub fn with_hyperlink(mut self, target: HyperlinkTarget) -> Self {
        self.link = Some(target);
        self
    }

    /// The space in EMUs that effects take beyond the left, top, right and
    /// bottom edges.
    #[must_use]
    pub const fn with_effect_extent(mut self, edges: [i64; 4]) -> Self {
        self.effect_extent = edges;
        self
    }

    /// The extent in EMUs; either dimension may be left to the image.
    #[must_use]
    pub const fn with_size(mut self, width: Option<i64>, height: Option<i64>) -> Self {
        self.width = width;
        self.height = height;
        self
    }

    /// The drawing object's name (`Picture N` by default).
    #[must_use]
    pub fn with_name(mut self, name: impl Into<String>) -> Self {
        self.name = Some(name.into());
        self
    }

    /// The alternative text.
    #[must_use]
    pub fn with_description(mut self, description: impl Into<String>) -> Self {
        self.description = description.into();
        self
    }

    /// Crop the left, top, right and bottom edges in thousandths of one percent.
    /// A complete rectangle accepts signed values. A partial update requires 0 to 100,000.
    /// An omitted side defaults to zero.
    #[must_use]
    pub const fn with_crop(mut self, sides: [Option<i32>; 4]) -> Self {
        self.crop = sides;
        self
    }

    /// Create a floating picture. Defaults to zero offsets from the column
    /// and paragraph, with no wrapping, in front of the text.
    #[must_use]
    pub fn with_floating_position(mut self, position: FloatingPosition) -> Self {
        self.floating = Some(Box::new(position));
        self
    }

    /// The image bytes.
    #[must_use]
    pub fn data(&self) -> &[u8] {
        &self.data
    }

    /// The alternative text.
    #[must_use]
    pub fn description(&self) -> &str {
        &self.description
    }
}

impl Edit<Package> {
    /// Insert `picture` as a new run of the paragraph at `paragraph`,
    /// before its direct run `at` (after its last child for `None`), and
    /// return its position among the paragraph's pictures (the order
    /// of [`crate::Paragraph::images`]).
    ///
    /// The image is staged as a new part under `media/` with an `image`
    /// relationship of the main part.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_docx::Package;
    /// use litchi_docx::document::{ElementPath, ElementStep, NewPicture};
    ///
    /// // A 1x1 PNG.
    /// let png = [
    ///     0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, b'I', b'H', b'D', b'R',
    ///     0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0x1f, 0x15, 0xc4, 0x89,
    /// ];
    /// let mut builder = litchi_docx::Builder::new()?;
    /// builder.document()?.add_paragraph_with_text("Logo: ");
    /// let package = builder.build()?;
    /// let mut edit = package.edit()?;
    /// let paragraph = ElementPath::new([ElementStep::Paragraph(Position::new(0))]);
    /// edit.insert_picture_at(&paragraph, None, &NewPicture::new(png.to_vec()))?;
    /// let mut next = edit.commit()?.into_package();
    /// let reopened = Package::from_bytes(&next.to_bytes()?)?;
    /// let images = reopened.document()?.paragraphs()?[0].images()?;
    /// assert_eq!(images[0].width_emu(), 9_525);
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::InvalidPropertyValue`] for an unrecognized image,
    /// a fallback of an image that is not SVG, an invalid crop, an unsupported placement or an extent outside 1 EMU
    /// to 22 inches. Also returns the refusals of
    /// [`Self::insert_run_at`], or a resource-limit error.
    pub fn insert_picture_at(
        &mut self,
        paragraph: &ElementPath,
        at: Option<Position>,
        picture: &NewPicture,
    ) -> Result<Position> {
        self.insert_anchored_picture(paragraph, at.into(), picture)
    }

    /// As [`Self::insert_picture_at`], with either side of a run as the anchor.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::insert_picture_at`].
    #[doc(hidden)]
    pub fn insert_anchored_picture(
        &mut self,
        paragraph: &ElementPath,
        at: RunAnchor,
        picture: &NewPicture,
    ) -> Result<Position> {
        let invalid = || Error::Refused {
            position: 0,
            reason: Refusal::InvalidPropertyValue,
        };
        validate_layout(&picture.crop, picture.floating.as_deref())?;
        if picture
            .effect_extent
            .iter()
            .any(|edge| !(MIN_COORDINATE..=MAX_COORDINATE).contains(edge))
        {
            return Err(invalid());
        }
        // The image older readers show, and the SVG image it stands for.
        let (raster, svg) = match (
            ImageFormat::detect_from_bytes(&picture.data),
            &picture.fallback,
        ) {
            (Some(_), None) => (picture.data.as_slice(), None),
            (None, fallback) => (
                fallback.as_deref().unwrap_or(svg::TRANSPARENT_PNG),
                Some(svg::size(&picture.data).ok_or_else(invalid)?),
            ),
            (Some(_), Some(_)) => return Err(invalid()),
        };
        let format = ImageFormat::detect_from_bytes(raster).ok_or_else(invalid)?;
        let natural = match (svg, &picture.fallback) {
            (Some(Some(size)), _) => Some(size),
            (Some(None), None) => None,
            _ => pixel_size(raster, format).map(|(width, height)| {
                (
                    i64::from(width) * EMUS_PER_PIXEL,
                    i64::from(height) * EMUS_PER_PIXEL,
                )
            }),
        };
        let (width, height) = extent(picture, natural);
        if !(1..=MAX_EXTENT).contains(&width) || !(1..=MAX_EXTENT).contains(&height) {
            return Err(invalid());
        }
        let id = self
            .inner_mut()?
            .max_drawing_id()?
            .map_or(Some(1), |maximum| maximum.checked_add(1))
            .ok_or_else(invalid)?;
        let (relationship_id, svg) =
            self.picture_parts(raster, format, svg.map(|_| picture.data.as_slice()))?;
        let link = match &picture.link {
            Some(target) => Some(self.stage_drawing_link(target)?),
            None => None,
        };
        let name = picture
            .name
            .clone()
            .unwrap_or_else(|| format!("Picture {id}"));
        self.inner_mut()?.insert_picture_markup_at(
            paragraph,
            at,
            &relationship_id,
            &PictureMarkup {
                width,
                height,
                id,
                name: &name,
                description: &picture.description,
                decorative: picture.decorative,
                link: link.as_deref(),
                svg: svg.as_deref(),
                effect_extent: picture.effect_extent,
                crop: picture.crop,
                floating: picture.floating.as_deref(),
            },
        )
    }
}

/// A change of an existing picture: its extent, its name and description
/// (alternative text), and its image. Each part left unset keeps the picture's
/// current value.
///
/// ```
/// use litchi_docx::document::PictureChange;
///
/// let change = PictureChange::new()
///     .with_size(914_400, 457_200)
///     .with_description("The new logo");
/// assert!(!change.is_empty());
/// assert!(PictureChange::new().is_empty());
/// ```
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct PictureChange {
    extent: Option<(i64, i64)>,
    name: Option<String>,
    description: Option<String>,
    image: Option<Vec<u8>>,
    decorative: Option<bool>,
    crop: [Option<i32>; 4],
    floating: Option<Box<FloatingPosition>>,
}

impl PictureChange {
    /// A change that changes nothing.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// The new extent in EMUs (the drawing's `wp:extent` and the shape's
    /// own `a:ext`).
    #[must_use]
    pub const fn with_size(mut self, width: i64, height: i64) -> Self {
        self.extent = Some((width, height));
        self
    }

    /// The new drawing object name (`wp:docPr/@name`).
    #[must_use]
    pub fn with_name(mut self, name: impl Into<String>) -> Self {
        self.name = Some(name.into());
        self
    }

    /// The new alternative text (`wp:docPr/@descr`).
    #[must_use]
    pub fn with_description(mut self, description: impl Into<String>) -> Self {
        self.description = Some(description.into());
        self
    }

    /// Mark the picture as decorative, or remove the mark.
    #[must_use]
    pub const fn with_decorative(mut self, decorative: bool) -> Self {
        self.decorative = Some(decorative);
        self
    }

    /// Replace the displayed image with a raster, a metafile or an SVG.
    /// An unchanged SVG keeps its existing raster preview.
    #[must_use]
    pub fn with_image(mut self, data: Vec<u8>) -> Self {
        self.image = Some(data);
        self
    }

    /// Crop the left, top, right and bottom edges in thousandths of one percent.
    /// A complete rectangle accepts signed values. A partial update requires 0 to 100,000.
    /// An omitted side retains its source value.
    #[must_use]
    pub const fn with_crop(mut self, sides: [Option<i32>; 4]) -> Self {
        self.crop = sides;
        self
    }

    /// Change only the supplied fields of a floating picture. An offset
    /// replaces an alignment on the same axis and vice versa.
    #[must_use]
    pub fn with_floating_position(mut self, position: FloatingPosition) -> Self {
        self.floating = (position != FloatingPosition::default()).then(|| Box::new(position));
        self
    }

    /// Whether the change sets nothing.
    #[must_use]
    pub const fn is_empty(&self) -> bool {
        self.extent.is_none()
            && self.name.is_none()
            && self.description.is_none()
            && self.image.is_none()
            && self.decorative.is_none()
            && matches!(self.crop, [None, None, None, None])
            && self.floating.is_none()
    }
}

impl Edit<Package> {
    /// Change the picture at `picture` among the paragraph's
    /// pictures (the order of [`crate::Paragraph::images`]) and return
    /// whether anything changed.
    ///
    /// A new image is staged as a new part under `media/` with an `image`
    /// relationship. The previous media leaves the package when its
    /// last reference goes away.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_docx::Package;
    /// use litchi_docx::document::{ElementPath, ElementStep, NewPicture, PictureChange};
    ///
    /// let png = [
    ///     0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, b'I', b'H', b'D', b'R',
    ///     0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0x1f, 0x15, 0xc4, 0x89,
    /// ];
    /// let mut builder = litchi_docx::Builder::new()?;
    /// builder.document()?.add_paragraph_with_text("Logo: ");
    /// let package = builder.build()?;
    /// let paragraph = ElementPath::new([ElementStep::Paragraph(Position::new(0))]);
    /// let mut edit = package.edit()?;
    /// edit.insert_picture_at(&paragraph, None, &NewPicture::new(png.to_vec()))?;
    /// let package = edit.commit()?.into_package();
    /// let mut edit = package.edit()?;
    /// let change = PictureChange::new().with_size(914_400, 914_400).with_description("Logo");
    /// assert!(edit.set_picture_at(&paragraph, Position::new(0), &change)?);
    /// let images = edit.commit()?.into_package().document()?.paragraphs()?[0].images()?;
    /// assert_eq!((images[0].width_emu(), images[0].description()), (914_400, "Logo"));
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::InvalidPropertyValue`] for an extent outside 1 EMU
    /// to 22 inches, a name or description holding a control character,
    /// an unrecognized image, an invalid crop or an unsupported placement.
    /// A missing picture returns [`Refusal::RunNotFound`]. Resource limits
    /// also apply to the edit.
    pub fn set_picture_at(
        &mut self,
        paragraph: &ElementPath,
        picture: Position,
        change: &PictureChange,
    ) -> Result<bool> {
        let invalid = || Error::Refused {
            position: 0,
            reason: Refusal::InvalidPropertyValue,
        };
        validate_layout(&change.crop, change.floating.as_deref())?;
        if let Some((width, height)) = change.extent
            && (!(1..=MAX_EXTENT).contains(&width) || !(1..=MAX_EXTENT).contains(&height))
        {
            return Err(invalid());
        }
        let controls = |text: &str| text.chars().any(char::is_control);
        if change.name.as_deref().is_some_and(controls)
            || change.description.as_deref().is_some_and(controls)
        {
            return Err(invalid());
        }
        let format = change
            .image
            .as_deref()
            .and_then(ImageFormat::detect_from_bytes);
        if format.is_none()
            && change
                .image
                .as_deref()
                .is_some_and(|data| !NewPicture::is_svg(data))
        {
            return Err(invalid());
        }
        // The drawing first, so a missing picture stages no part.
        let mut changed = false;
        if change.extent.is_some()
            || change.name.is_some()
            || change.description.is_some()
            || change.crop.iter().any(Option::is_some)
            || change.floating.is_some()
        {
            changed = self.inner_mut()?.rewrite_picture_at(
                paragraph,
                picture,
                Some(&PictureRewrite {
                    extent: change.extent,
                    name: change.name.as_deref(),
                    description: change.description.as_deref(),
                    crop: change.crop,
                    floating: change.floating.as_deref(),
                    ..PictureRewrite::default()
                }),
            )?;
        }
        if change.decorative.is_some() {
            changed |= self.inner_mut()?.rewrite_picture_at(
                paragraph,
                picture,
                Some(&PictureRewrite {
                    decorative: change.decorative,
                    ..PictureRewrite::default()
                }),
            )?;
        }
        if let Some(data) = &change.image {
            let (before, source) = self.inner_mut()?.picture_source(paragraph, picture)?;
            let raster = if format.is_some() {
                data.as_slice()
            } else {
                svg::TRANSPARENT_PNG
            };
            let relationships = self.owner_relationships(&super::equation_object::Owner::Main)?;
            let same = |id: Option<&str>, bytes: &[u8]| -> Result<bool> {
                let target = relationships
                    .iter()
                    .find(|(key, _, _)| Some(key.as_str()) == id);
                let Some((_, _, Some(name))) = target else {
                    return Ok(false);
                };
                Ok(self
                    .part_payload(name)?
                    .is_some_and(|part| part.as_slice() == bytes))
            };
            // An unchanged vector keeps the preview made by the producer.
            if match format {
                Some(_) => source.svg().is_none() && same(source.raster(), data)?,
                None => same(source.svg(), data)?,
            } {
                return Ok(changed);
            }
            let strict = self.is_strict()?;
            let old = self.referenced_main_relationships()?;
            let (id, svg) = self.picture_parts(
                raster,
                format.unwrap_or(ImageFormat::Png),
                format.is_none().then_some(data.as_slice()),
            )?;
            let after = source.replace(&before, &id, svg.as_deref(), strict);
            self.inner_mut()?
                .replace_element(paragraph, &before, &std::sync::Arc::new(after))?;
            self.drop_released_relationships(&old)?;
            changed = true;
        }
        Ok(changed)
    }

    /// Stage the same preview and vector parts for insertion and replacement.
    fn picture_parts(
        &mut self,
        raster: &[u8],
        format: ImageFormat,
        vector: Option<&[u8]>,
    ) -> Result<(String, Option<String>)> {
        let relationship = if self.is_strict()? {
            STRICT_IMAGE_RELATIONSHIP
        } else {
            IMAGE_RELATIONSHIP
        };
        let (_, relationship_id) = self.add_related_part(
            relationship,
            "media/",
            "image",
            &format!(".{}", format.extension()),
            format.mime_type(),
            raster.to_vec(),
        )?;
        let svg = match vector {
            Some(bytes) => Some(
                self.add_related_part(
                    relationship,
                    "media/",
                    "image",
                    ".svg",
                    "image/svg+xml",
                    bytes.to_vec(),
                )?
                .1,
            ),
            None => None,
        };
        Ok((relationship_id, svg))
    }

    /// Remove the picture at `picture` among the paragraph's
    /// pictures: its drawing, and its run when the run holds nothing else.
    /// The image relationship goes too once the main document no longer
    /// names it, with the image part unless another relationship still
    /// reaches it.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::RunNotFound`] for a missing picture.
    pub fn remove_picture_at(&mut self, paragraph: &ElementPath, picture: Position) -> Result<()> {
        let before = self.referenced_main_relationships()?;
        self.inner_mut()?
            .rewrite_picture_at(paragraph, picture, None)?;
        self.drop_released_relationships(&before)
    }
}

impl Edit<crate::source_backed::Package> {
    /// Stage just the drawing removal. The caller reconciles relationships
    /// against the complete main part after all selections have been edited.
    #[doc(hidden)]
    pub fn remove_picture_markup(
        &mut self,
        paragraph: &ElementPath,
        picture: Position,
    ) -> Result<()> {
        self.inner_mut()?
            .rewrite_picture_at(paragraph, picture, None)?;
        Ok(())
    }
}

// Only validated Word tokens are interpolated into placement markup.
fn validate_layout(crop: &[Option<i32>; 4], position: Option<&FloatingPosition>) -> Result<()> {
    let invalid = || Error::Refused {
        position: 0,
        reason: Refusal::InvalidPropertyValue,
    };
    if crop.iter().any(Option::is_none) && crop.iter().flatten().any(|n| !(0..=100_000).contains(n))
    {
        return Err(invalid());
    }
    if let Some(pos) = position {
        for (axis, origins, alignments) in [
            (
                &pos.horizontal,
                ["column", "character", "leftMargin", "rightMargin"],
                ["left", "right"],
            ),
            (
                &pos.vertical,
                ["paragraph", "line", "topMargin", "bottomMargin"],
                ["top", "bottom"],
            ),
        ] {
            if (axis.offset.is_some() && axis.alignment.is_some())
                || axis.offset.is_some_and(|n| i32::try_from(n).is_err())
                || axis.relative.as_deref().is_some_and(|v| {
                    !matches!(v, "page" | "margin" | "insideMargin" | "outsideMargin")
                        && !origins.contains(&v)
                })
                || axis.alignment.as_deref().is_some_and(|v| {
                    !matches!(v, "center" | "inside" | "outside") && !alignments.contains(&v)
                })
            {
                return Err(invalid());
            }
        }
        if pos
            .wrap
            .is_some_and(|w| !matches!(w, "none" | "square" | "topAndBottom" | "tight" | "through"))
        {
            return Err(invalid());
        }
    }
    Ok(())
}

/// The picture's extent in EMUs: the given dimensions, completed from the
/// image's own size and aspect ratio.
fn extent(picture: &NewPicture, natural: Option<(i64, i64)>) -> (i64, i64) {
    // The product of two extents may exceed 64 bits.
    let scaled = |side: i64, other: i64, by: i64| {
        i64::try_from(i128::from(side) * i128::from(other) / i128::from(by)).unwrap_or(i64::MAX)
    };
    match (picture.width, picture.height, natural) {
        (Some(width), Some(height), _) => (width, height),
        (Some(width), None, Some((w, h))) if w > 0 => (width, scaled(width, h, w)),
        (None, Some(height), Some((w, h))) if h > 0 => (scaled(height, w, h), height),
        (None, None, Some(size)) => size,
        (width, height, _) => (
            width.unwrap_or(DEFAULT_EXTENT),
            height.unwrap_or(DEFAULT_EXTENT),
        ),
    }
}

/// The pixel size encoded in a PNG, GIF, BMP or JPEG header.
fn pixel_size(data: &[u8], format: ImageFormat) -> Option<(u32, u32)> {
    let be32 = |at: usize| Some(u32::from_be_bytes(data.get(at..at + 4)?.try_into().ok()?));
    let le16 = |at: usize| {
        Some(u32::from(u16::from_le_bytes(
            data.get(at..at + 2)?.try_into().ok()?,
        )))
    };
    let le32 = |at: usize| Some(i32::from_le_bytes(data.get(at..at + 4)?.try_into().ok()?));
    match format {
        ImageFormat::Png if data.get(12..16) == Some(b"IHDR") => Some((be32(16)?, be32(20)?)),
        ImageFormat::Gif => Some((le16(6)?, le16(8)?)),
        ImageFormat::Bmp => Some((le32(18)?.unsigned_abs(), le32(22)?.unsigned_abs())),
        ImageFormat::Jpeg => jpeg_size(data),
        _ => None,
    }
}

/// The pixel size of a JPEG's first start-of-frame segment.
fn jpeg_size(data: &[u8]) -> Option<(u32, u32)> {
    let mut at = 2usize;
    while at + 4 <= data.len() {
        if data[at] != 0xFF {
            return None;
        }
        let marker = data[at + 1];
        if marker == 0xFF {
            at += 1;
            continue;
        }
        let length = usize::from(u16::from_be_bytes([data[at + 2], data[at + 3]]));
        let frame = matches!(marker, 0xC0..=0xCF) && !matches!(marker, 0xC4 | 0xC8 | 0xCC);
        if frame {
            let height = u16::from_be_bytes([*data.get(at + 5)?, *data.get(at + 6)?]);
            let width = u16::from_be_bytes([*data.get(at + 7)?, *data.get(at + 8)?]);
            return Some((u32::from(width), u32::from(height)));
        }
        at = at.checked_add(2 + length)?;
    }
    None
}

fn validate_shape(change: &crate::drawing::ShapeChange) -> Result<()> {
    if let Some(pos) = &change.placement
        && [&pos.horizontal, &pos.vertical]
            .iter()
            .any(|axis| axis.offset.is_some() && axis.alignment.is_some())
    {
        return Err(crate::Error::refused(
            litchi_core::edit::RefusalKind::InvalidValue,
            "position drawing",
            "alignment and offset are mutually exclusive",
        )
        .into());
    }
    validate_layout(&[None; 4], change.placement.as_ref()).map_err(|_| {
        crate::Error::refused(
            litchi_core::edit::RefusalKind::InvalidValue,
            "position drawing",
            "invalid drawing placement",
        )
        .into()
    })
}

impl Edit<Package> {
    /// Change a DrawingML shape or text box by its unique `wp:docPr` identifier.
    ///
    /// # Errors
    /// Refuses invalid values, ambiguous identifiers, standalone VML, groups,
    /// unsupported markup alternatives and shapes outside direct body runs.
    /// A single Word shape choice retains its VML counterpart for edits
    /// representable in both formats. Other changes remove the legacy shape.
    pub fn set_shape(&mut self, id: u32, change: &crate::drawing::ShapeChange) -> Result<()> {
        validate_shape(change)?;
        self.inner_mut()?.rewrite_shape(id, change, None)
    }

    /// Apply a paragraph edit to the text box with this drawing identifier.
    /// The callback runs on each representation, including the VML fallback.
    ///
    /// # Errors
    /// Refuses ambiguous drawings, mismatched stories and unsupported edits.
    pub fn edit_text_box(
        &mut self,
        id: u32,
        edit: &mut dyn FnMut(&mut crate::document::raw::Tree) -> Result<()>,
    ) -> Result<()> {
        self.inner_mut()?
            .rewrite_shape(id, &crate::drawing::ShapeChange::default(), Some(edit))
    }

    /// Append an anchored shape to a paragraph. Supplying text creates a text box.
    /// Returns the new drawing identifier.
    ///
    /// # Errors
    /// Refuses invalid formatting, unavailable identifiers and unsupported run positions.
    pub fn insert_shape_at(
        &mut self,
        paragraph: &ElementPath,
        text: Option<&str>,
        change: &crate::drawing::ShapeChange,
    ) -> Result<u32> {
        validate_shape(change)?;
        use super::super::transaction::Edit as MainEdit;
        let mut maximum = MainEdit::drawing_ids(self.inner_mut()?.main_xml(), None)?.0;
        for part in self.package.opc_package().iter_parts().filter(|p| {
            p.content_type().contains("wordprocessingml")
                && p.content_type().ends_with("+xml")
                && !p.content_type().ends_with(".main+xml")
        }) {
            if let Some(xml) = self.part_payload(part.partname().as_str())? {
                maximum = maximum.max(MainEdit::drawing_ids(&xml, None)?.0);
            }
        }
        let id = maximum
            .checked_add(1)
            .filter(|&n| i32::try_from(n).is_ok())
            .ok_or_else(|| {
                crate::Error::refused(
                    litchi_core::edit::RefusalKind::InvalidValue,
                    "insert drawing",
                    "no greater signed 32-bit drawing identifier is available",
                )
            })?;
        self.inner_mut()?
            .insert_shape(paragraph, id, text, change)?;
        Ok(id)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn extents_follow_the_image_and_its_aspect_ratio() {
        let mut png = vec![0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13];
        png.extend_from_slice(b"IHDR");
        png.extend_from_slice(&200u32.to_be_bytes());
        png.extend_from_slice(&100u32.to_be_bytes());
        let picture = NewPicture::new(png.clone());
        let size = (200 * EMUS_PER_PIXEL, 100 * EMUS_PER_PIXEL);
        assert_eq!(pixel_size(&png, ImageFormat::Png), Some((200, 100)));
        assert_eq!(extent(&picture, Some(size)), size);
        let picture = NewPicture::new(png).with_size(Some(914_400), None);
        assert_eq!(extent(&picture, Some(size)), (914_400, 457_200));
        let gif = b"GIF89a\x10\x00\x20\x00".to_vec();
        assert_eq!(pixel_size(&gif, ImageFormat::Gif), Some((16, 32)));
        let jpeg = [
            0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x04, 0x00, 0x00, 0xFF, 0xC0, 0x00, 0x0B, 0x08, 0x00,
            0x30, 0x00, 0x40, 0x01, 0x01, 0x11, 0x00,
        ];
        assert_eq!(jpeg_size(&jpeg), Some((64, 48)));
    }
}
