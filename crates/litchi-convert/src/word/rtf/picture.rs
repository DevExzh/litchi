//! Image preparation and displayed extents for RTF pictures.

use super::super::{
    bridge,
    model::{ImageData, ImageKind, Inline, Picture, PictureCrops, RunProps},
    retained::Budget,
};
use crate::report::{Category, Location, Reason, Recorder};
use crate::{FileFormat, Result};
use litchi_imgconv::density::{bmp_dpi, jpeg_dpi, png_dpi, tiff_dpi};
use litchi_rtf::raw as r;
use std::io::Cursor;

const EMU_PER_INCH: f64 = 914_400.0;
const DEFAULT_DPI: u16 = 96;

fn raster_format(kind: ImageKind) -> Option<image::ImageFormat> {
    match kind {
        ImageKind::Png => Some(image::ImageFormat::Png),
        ImageKind::Jpeg => Some(image::ImageFormat::Jpeg),
        ImageKind::Bmp => Some(image::ImageFormat::Bmp),
        ImageKind::Gif => Some(image::ImageFormat::Gif),
        ImageKind::Tiff => Some(image::ImageFormat::Tiff),
        _ => None,
    }
}

pub(super) fn extent(
    pic: &litchi_rtf::raw::Picture<'_>,
    image: &ImageData,
    rec: &mut Recorder<'_>,
) -> Result<(i64, i64)> {
    let format = raster_format(image.kind);
    // A zero (or invalid negative) goal requests the natural size on
    // that axis. The other axis may still have a usable explicit goal.
    let width = pic.goal_width.filter(|&v| v > 0);
    let height = pic.goal_height.filter(|&v| v > 0);
    let needs_size = width.is_none() || height.is_none();
    let mut intrinsic = None;
    if let Some(format) = format
        && needs_size
    {
        let dims = image::ImageReader::with_format(Cursor::new(&image.bytes), format)
            .into_dimensions()
            .ok();
        if dims.is_none() {
            rec.degraded(Category::Images, Location::Document, Reason::Approximated)?;
        }
        let dpi = match format {
            image::ImageFormat::Png => png_dpi(&image.bytes),
            image::ImageFormat::Jpeg => jpeg_dpi(&image.bytes),
            image::ImageFormat::Tiff => tiff_dpi(&image.bytes),
            image::ImageFormat::Bmp => bmp_dpi(&image.bytes),
            _ => None,
        }
        .filter(|(x, y)| *x > 0.0 && *y > 0.0);
        if dpi.is_none() {
            rec.degraded(
                Category::Images,
                Location::Document,
                Reason::AssumedImageDpi { dpi: DEFAULT_DPI },
            )?;
        }
        let (x, y) = dpi.unwrap_or((f64::from(DEFAULT_DPI), f64::from(DEFAULT_DPI)));
        let emu = |pixels: Option<u32>, declared: Option<i32>, dpi: f64| {
            pixels
                .or_else(|| declared.and_then(|v| u32::try_from(v).ok()))
                .filter(|&v| v > 0)
                .map_or(914400, |v| {
                    (f64::from(v) * EMU_PER_INCH / dpi).round() as i64
                })
        };
        intrinsic = Some((
            emu(dims.map(|v| v.0), pic.width, x),
            emu(dims.map(|v| v.1), pic.height, y),
        ));
    } else if needs_size {
        rec.degraded(Category::Images, Location::Document, Reason::Approximated)?;
    }
    let axis =
        |goal: Option<i32>, natural: Option<i32>, physical: Option<i64>, scale: Option<i32>| {
            goal.map(|v| i64::from(v) * 635)
                .or(physical)
                .unwrap_or_else(|| i64::from(natural.filter(|&v| v > 0).unwrap_or(1440)) * 635)
                .saturating_mul(i64::from(scale.unwrap_or(100)))
                .div_euclid(100)
                .max(1)
        };
    Ok((
        axis(width, pic.width, intrinsic.map(|v| v.0), pic.scale_x),
        axis(height, pic.height, intrinsic.map(|v| v.1), pic.scale_y),
    ))
}

pub(super) fn controls(
    picture: &Picture,
    [l, t, r, b]: [i32; 4],
    natural: Option<[f64; 2]>,
) -> Option<[[i32; 4]; 2]> {
    let axis = |i: usize, size, a, b| {
        let span = crate::shared::units::emu_to_twips(size).value;
        let goal = natural
            .map(|v| (v[i] / 635.).round() as i32)
            .filter(|n| *n > 0);
        r::PictureCrop::scaled_axis(i32::try_from(span).ok()?, goal, a, b)
    };
    Some([
        axis(0, picture.width, l, r)?,
        axis(1, picture.height, t, b)?,
    ])
}

/// Keep the story queue small until the paragraph takes ownership.
pub(super) struct Image {
    index: usize,
    width: i64,
    height: i64,
}

impl Image {
    pub(super) fn inline(self) -> Inline {
        Inline::Picture(Picture {
            image: self.index,
            width: self.width,
            height: self.height,
            floating: None,
            description: None,
            props: RunProps::default(),
        })
    }
}

pub(super) type Pictures<'a> = (&'a mut Vec<ImageData>, &'a mut PictureCrops);

pub(super) fn collect(
    pic: &r::Picture<'_>,
    (images, crops): Pictures<'_>,
    target: FileFormat,
    rec: &mut Recorder<'_>,
    budget: &mut Budget,
) -> Result<Option<Image>> {
    let kind = bridge::model_kind(crate::shared::image::sniff(pic.data()));
    let k = if kind == ImageKind::Other {
        match pic.image_type {
            r::ImageType::Wmf => ImageKind::Wmf,
            r::ImageType::Emf => ImageKind::Emf,
            r::ImageType::Pict => ImageKind::Pict,
            r::ImageType::Dib => ImageKind::Bmp,
            _ => kind,
        }
    } else {
        kind
    };
    let cropped = [pic.crop.left, pic.crop.right, pic.crop.top, pic.crop.bottom]
        .into_iter()
        .flatten()
        .any(|edge| edge != 0);
    let mut image = ImageData {
        kind: k,
        bytes: if k == ImageKind::Bmp && !pic.data.starts_with(b"BM") {
            bridge::bitmap_file(&pic.data)
        } else if cropped
            && k == ImageKind::Wmf
            && matches!(pic.metafile_mode, Some(3 | 7 | 8))
            && let (Some(w), Some(h)) = (pic.width, pic.height)
            && let Some(file) = litchi_doc::image::placeable_wmf(&pic.data, w, h)
        {
            file
        } else {
            pic.data.to_vec()
        },
    };
    if pic.shape_properties.is_some() || pic.identity.is_some() {
        super::read::unsupported(rec, Category::Images)?;
    }
    let (mut width, mut height) = extent(pic, &image, rec)?;
    if let Some(message) = unavailable(&mut image, target, rec)? {
        rec.dropped(
            Category::Images,
            Location::Document,
            Reason::StoryPicture { message },
        )?;
        return Ok(None);
    }
    if cropped {
        if let (Some(crop), [Some(w), Some(h)]) = (pic.crop_percentages(), pic.display_twips())
            && w > 0
            && h > 0
        {
            width = i64::from(w) * 635;
            height = i64::from(h) * 635;
            budget.charge(64)?;
            let index = images.len();
            let _ = crops.place(images, index, index, crop);
        } else {
            rec.degraded(
                Category::Images,
                Location::Image { index: images.len() },
                Reason::StoryPicture { message: "An RTF picture crop could not be applied. The picture was left uncropped." },
            )?;
        }
    }
    budget.reserve(images, 1)?;
    budget.charge(image.bytes.capacity())?;
    images.push(image);
    Ok(Some(Image {
        index: images.len() - 1,
        width,
        height,
    }))
}

// The parser flattens these destinations to text. Keep the context across
// formatting groups and picture wrappers, including a paired fallback.
#[derive(Clone, Copy, Default)]
pub(super) enum Context {
    #[default]
    None,
    Field,
    LegacyBox,
    Object,
    ShapeFallback,
}

#[derive(Default)]
pub(super) struct Omissions {
    field: bool,
    legacy_box: bool,
    object: bool,
}

impl Omissions {
    pub(super) fn enter(
        &mut self,
        context: &mut Context,
        name: &str,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        // Word repeats shape text in a legacy text box for older readers.
        if matches!(context, Context::ShapeFallback) {
            return Ok(());
        }
        match name {
            "shprslt" => *context = Context::ShapeFallback,
            "fldrslt" => *context = Context::Field,
            "dptxbxtext" => *context = Context::LegacyBox,
            "result" => *context = Context::Object,
            "fldinst" | "objdata" => *context = Context::None,
            "pict" => {
                let (seen, message) = match context {
                    Context::None | Context::ShapeFallback => return Ok(()),
                    Context::Field => (
                        &mut self.field,
                        "Pictures in RTF field results, including hyperlinks and INCLUDEPICTURE fields, were left out.",
                    ),
                    Context::LegacyBox => (
                        &mut self.legacy_box,
                        "Pictures in old-style RTF text boxes were left out.",
                    ),
                    Context::Object => (
                        &mut self.object,
                        "RTF object preview pictures were left out.",
                    ),
                };
                if !*seen {
                    *seen = true;
                    rec.dropped(
                        Category::Images,
                        Location::Document,
                        Reason::StoryPicture { message },
                    )?;
                }
            },
            _ => {},
        }
        Ok(())
    }
}

// Only encodings that need a fallback or may fail the DOC picture writer
// need handling here. Reuse a successful PNG instead of decoding it again.
fn unavailable(
    image: &mut ImageData,
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<Option<&'static str>> {
    let message = match (target, image.kind) {
        (_, ImageKind::Other) => "A picture with an unrecognized image format was left out.",
        (FileFormat::Doc, ImageKind::Svg) => "An SVG picture was left out of the DOC file.",
        (FileFormat::Doc, ImageKind::Gif) | (_, ImageKind::Pict) => {
            // All three writers can use PNG. The shared encoder handles
            // Macintosh PICT for DOCX and GIF for binary Word.
            let format = if image.kind == ImageKind::Pict {
                FileFormat::Docx
            } else {
                target
            };
            let from = bridge::report_kind(image.kind);
            // Replace the encoder's generic loss with one picture warning.
            let mut probe = Recorder::new(rec.options());
            if let Some(png) = crate::shared::image::prepare(
                &image.bytes,
                from,
                format,
                Location::Document,
                &mut probe,
            )? {
                rec.degraded(
                    Category::Images,
                    Location::Document,
                    Reason::Transcoded { from, to: png.kind },
                )?;
                image.kind = bridge::model_kind(png.kind);
                image.bytes = png.bytes.into_owned();
                return Ok(None);
            }
            if rec.options().images == crate::ImagePolicy::Drop {
                "A picture that needed conversion to PNG was left out by the image policy."
            } else if image.kind == ImageKind::Pict {
                "A Macintosh PICT picture was left out because it could not be converted to PNG."
            } else {
                "A GIF picture was left out because it could not be converted to PNG."
            }
        },
        (FileFormat::Doc, ImageKind::Wmf | ImageKind::Emf | ImageKind::Bmp) => {
            // The DOC reader also recognizes a PICT header after a 512-byte prefix.
            let header = &image.bytes[..image.bytes.len().min(512 + 14)];
            if litchi_doc::writer::Picture::from_parts(header.to_vec(), 1, 1).is_ok() {
                return Ok(None);
            }
            "The DOC writer could not read a picture header and left the picture out."
        },
        _ => return Ok(None),
    };
    Ok(Some(message))
}
