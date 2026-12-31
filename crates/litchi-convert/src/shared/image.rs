//! Picture encodings the target can hold, and re-encoding of those it cannot.
//!
//! OOXML packages hold PNG, JPEG, GIF, BMP, TIFF, EMF, WMF and SVG parts but
//! no PICT. OfficeArt BLIP stores in DOC, XLS and PPT hold EMF, WMF, PICT,
//! JPEG, PNG, DIB and TIFF, but neither GIF nor SVG. A picture the target
//! cannot hold is re-encoded as PNG under
//! [`ImagePolicy::TranscodeToPng`], or dropped.
//!
//! An SVG picture is never rasterized here: DOCX, XLSX and PPTX keep a PNG
//! fallback beside every SVG, and converters copy that fallback instead.

use std::borrow::Cow;
use std::io::Cursor;

use litchi_core::FileFormat;
use litchi_imgconv::{InputFormat, OutputFormat};

use crate::error::Result;
use crate::options::ImagePolicy;
use crate::report::{Category, ImageKind, Location, Reason, Recorder};

/// A picture ready to be written into the target.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Picture<'source> {
    /// The encoded bytes.
    pub(crate) bytes: Cow<'source, [u8]>,
    /// Their encoding.
    pub(crate) kind: ImageKind,
}

/// The encoding of `bytes`, recognized from its signature.
///
/// PICT has no reliable signature; callers that know the encoding from a
/// BLIP type or a content type should use that instead.
pub(crate) fn sniff(bytes: &[u8]) -> ImageKind {
    const PNG: &[u8] = b"\x89PNG\r\n\x1a\n";
    const WMF_PLACEABLE: &[u8] = &[0xD7, 0xCD, 0xC6, 0x9A];
    if bytes.starts_with(PNG) {
        ImageKind::Png
    } else if bytes.starts_with(&[0xFF, 0xD8, 0xFF]) {
        ImageKind::Jpeg
    } else if bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a") {
        ImageKind::Gif
    } else if bytes.starts_with(b"BM") {
        ImageKind::Bmp
    } else if bytes.starts_with(b"II*\0") || bytes.starts_with(b"MM\0*") {
        ImageKind::Tiff
    } else if bytes.starts_with(&[1, 0, 0, 0]) && bytes.get(40..44) == Some(b" EMF") {
        ImageKind::Emf
    } else if bytes.starts_with(WMF_PLACEABLE) || (matches!(bytes.get(..4), Some([1 | 2, 0, 9, 0])))
    {
        ImageKind::Wmf
    } else if looks_like_svg(bytes) {
        ImageKind::Svg
    } else {
        ImageKind::Other
    }
}

fn looks_like_svg(bytes: &[u8]) -> bool {
    let head = &bytes[..bytes.len().min(1024)];
    let text = String::from_utf8_lossy(head);
    let text = text.trim_start_matches('\u{feff}').trim_start();
    (text.starts_with("<?xml") || text.starts_with("<svg") || text.starts_with("<!--"))
        && text.contains("<svg")
}

/// Whether `target` can hold a picture encoded as `kind`.
pub(crate) const fn target_holds(target: FileFormat, kind: ImageKind) -> bool {
    match target {
        FileFormat::Docx | FileFormat::Xlsx | FileFormat::Xlsb | FileFormat::Pptx => matches!(
            kind,
            ImageKind::Png
                | ImageKind::Jpeg
                | ImageKind::Gif
                | ImageKind::Bmp
                | ImageKind::Tiff
                | ImageKind::Emf
                | ImageKind::Wmf
                | ImageKind::Svg
        ),
        FileFormat::Rtf => matches!(
            kind,
            ImageKind::Png
                | ImageKind::Jpeg
                | ImageKind::Emf
                | ImageKind::Wmf
                | ImageKind::Pict
                | ImageKind::Bmp
        ),
        // Word for Windows cannot display a native Macintosh PICT BLIP.
        FileFormat::Doc if matches!(kind, ImageKind::Pict) => false,
        FileFormat::Doc | FileFormat::Xls | FileFormat::Ppt => matches!(
            kind,
            ImageKind::Png
                | ImageKind::Jpeg
                | ImageKind::Bmp
                | ImageKind::Tiff
                | ImageKind::Emf
                | ImageKind::Wmf
                | ImageKind::Pict
        ),
        _ => false,
    }
}

/// Prepares a picture encoded as `kind` for `target`.
///
/// A picture the target holds is borrowed unchanged and counted as
/// converted. Otherwise the [`ImagePolicy`] decides: a metafile (EMF, WMF,
/// PICT) is rendered to PNG through `litchi-imgconv`, a GIF is re-encoded
/// as PNG, and anything else, or a failed conversion, is dropped. `Ok(None)`
/// means the picture was dropped and the loss recorded.
///
/// # Errors
///
/// [`Error::LossRefused`](crate::Error::LossRefused) under
/// [`OnLoss::Fail`](crate::OnLoss::Fail).
pub(crate) fn prepare<'source>(
    bytes: &'source [u8],
    kind: ImageKind,
    target: FileFormat,
    location: Location,
    recorder: &mut Recorder<'_>,
) -> Result<Option<Picture<'source>>> {
    if target_holds(target, kind) {
        recorder.converted(Category::Images, 1);
        return Ok(Some(Picture {
            bytes: Cow::Borrowed(bytes),
            kind,
        }));
    }
    if recorder.options().images == ImagePolicy::Drop {
        recorder.dropped(
            Category::Images,
            location,
            Reason::ImageDroppedByPolicy { from: kind },
        )?;
        return Ok(None);
    }
    match transcode_to_png(bytes, kind, &recorder.options().image_limits) {
        Some(png) if target_holds(target, ImageKind::Png) => {
            recorder.degraded(
                Category::Images,
                location,
                Reason::Transcoded {
                    from: kind,
                    to: ImageKind::Png,
                },
            )?;
            Ok(Some(Picture {
                bytes: Cow::Owned(png),
                kind: ImageKind::Png,
            }))
        },
        _ => {
            recorder.dropped(
                Category::Images,
                location,
                Reason::ImageConversionFailed { from: kind },
            )?;
            Ok(None)
        },
    }
}

/// `bytes` encoded as `kind`, re-encoded as PNG; `None` when the encoding
/// cannot be converted or the conversion fails.
fn transcode_to_png(
    bytes: &[u8],
    kind: ImageKind,
    limits: &litchi_imgconv::Limits,
) -> Option<Vec<u8>> {
    let metafile = match kind {
        ImageKind::Emf => Some(InputFormat::Emf),
        ImageKind::Wmf => Some(InputFormat::Wmf),
        ImageKind::Pict => Some(InputFormat::Pict),
        _ => None,
    };
    if let Some(input) = metafile {
        let options = litchi_imgconv::Options::default().limits(*limits);
        return litchi_imgconv::convert_metafile(bytes, input, OutputFormat::Png, options)
            .ok()
            .map(|image| image.bytes);
    }
    if kind != ImageKind::Gif || bytes.len() > limits.max_encoded_bytes {
        return None;
    }
    let mut reader = image::ImageReader::with_format(Cursor::new(bytes), image::ImageFormat::Gif);
    let mut decode_limits = image::Limits::default();
    decode_limits.max_image_width = Some(limits.max_width);
    decode_limits.max_image_height = Some(limits.max_height);
    decode_limits.max_alloc = Some(limits.max_pixels.saturating_mul(4));
    reader.limits(decode_limits);
    let decoded = reader.decode().ok()?;
    let mut png = Cursor::new(Vec::new());
    decoded.write_to(&mut png, image::ImageFormat::Png).ok()?;
    let png = png.into_inner();
    (png.len() <= limits.max_output_bytes).then_some(png)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::options::Options;

    /// A minimal placeable WMF: header, one `META_EOF` record.
    fn tiny_wmf() -> Vec<u8> {
        let mut bytes = Vec::new();
        // Placeable header: key, handle, bounds 0,0,100,100, 1440 dpi, reserved, checksum.
        let words: [u16; 10] = [0xCDD7, 0x9AC6, 0, 0, 0, 100, 100, 1440, 0, 0];
        let mut checksum = 0u16;
        for word in &words[..10] {
            checksum ^= word;
        }
        for word in words {
            bytes.extend_from_slice(&word.to_le_bytes());
        }
        bytes.extend_from_slice(&checksum.to_le_bytes());
        // META header: type 1, header size 9 words, version 0x0300, size, objects, max record, params.
        let header: [u16; 9] = [1, 9, 0x0300, 12, 0, 0, 3, 0, 0];
        for word in header {
            bytes.extend_from_slice(&word.to_le_bytes());
        }
        // META_EOF: size 3 words, function 0.
        bytes.extend_from_slice(&3u32.to_le_bytes());
        bytes.extend_from_slice(&0u16.to_le_bytes());
        bytes
    }

    #[test]
    fn sniffs_common_signatures() {
        assert_eq!(sniff(b"\x89PNG\r\n\x1a\nrest"), ImageKind::Png);
        assert_eq!(sniff(&[0xFF, 0xD8, 0xFF, 0xE0]), ImageKind::Jpeg);
        assert_eq!(sniff(b"GIF89a...."), ImageKind::Gif);
        assert_eq!(sniff(&tiny_wmf()), ImageKind::Wmf);
        assert_eq!(
            sniff(b"<svg xmlns=\"http://www.w3.org/2000/svg\"/>"),
            ImageKind::Svg
        );
        assert_eq!(sniff(b"????"), ImageKind::Other);
    }

    #[test]
    fn held_pictures_are_borrowed_unchanged() {
        let options = Options::new();
        let mut recorder = Recorder::new(&options);
        let png = b"\x89PNG\r\n\x1a\n";
        let picture = prepare(
            png,
            ImageKind::Png,
            FileFormat::Doc,
            Location::Image { index: 0 },
            &mut recorder,
        )
        .unwrap()
        .unwrap();
        assert!(matches!(picture.bytes, Cow::Borrowed(_)));
        assert!(recorder.finish(()).report.is_lossless());
    }

    #[test]
    fn pict_is_transcoded_or_dropped_for_ooxml() {
        let options = Options::new().images(ImagePolicy::Drop);
        let mut recorder = Recorder::new(&options);
        let dropped = prepare(
            b"pict",
            ImageKind::Pict,
            FileFormat::Docx,
            Location::Image { index: 0 },
            &mut recorder,
        )
        .unwrap();
        assert_eq!(dropped, None);
        let report = recorder.finish(()).report;
        assert_eq!(
            report.findings()[0].reason,
            Reason::ImageDroppedByPolicy {
                from: ImageKind::Pict
            }
        );

        // Garbage PICT data fails to render and is dropped, not propagated.
        let options = Options::new();
        let mut recorder = Recorder::new(&options);
        let failed = prepare(
            b"pict",
            ImageKind::Pict,
            FileFormat::Docx,
            Location::Image { index: 0 },
            &mut recorder,
        )
        .unwrap();
        assert_eq!(failed, None);
        assert_eq!(
            recorder.finish(()).report.findings()[0].reason,
            Reason::ImageConversionFailed {
                from: ImageKind::Pict
            }
        );
    }

    #[test]
    fn wmf_renders_to_png_for_a_target_without_wmf() {
        let png = transcode_to_png(
            &tiny_wmf(),
            ImageKind::Wmf,
            &litchi_imgconv::Limits::default(),
        )
        .expect("WMF renders");
        assert_eq!(sniff(&png), ImageKind::Png);
    }
}
