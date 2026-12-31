//! Physical dimensions of uncropped Word pictures in EMUs.

use litchi_imgconv::density::{bmp_dpi, jpeg_dpi, png_dpi, tiff_dpi};

pub(super) fn natural(bytes: &[u8]) -> Option<[f64; 2]> {
    use crate::report::ImageKind;
    let dpi = match crate::shared::image::sniff(bytes) {
        ImageKind::Emf | ImageKind::Wmf => {
            let (w, h) = litchi_doc::writer::Picture::metafile_dimensions(bytes)?;
            return Some([w, h].map(|twips| f64::from(twips) * 635.0));
        },
        ImageKind::Svg => {
            let (w, h) = litchi_docx::document::NewPicture::svg_dimensions(bytes)?;
            return Some([w as f64, h as f64]);
        },
        ImageKind::Png => png_dpi(bytes),
        ImageKind::Jpeg => jpeg_dpi(bytes),
        ImageKind::Bmp => bmp_dpi(bytes),
        ImageKind::Tiff => tiff_dpi(bytes),
        ImageKind::Gif => None,
        _ => return None,
    };
    let (x, y) = dpi
        .filter(|(x, y)| *x > 0. && *y > 0.)
        .unwrap_or((96., 96.));
    let (w, h) = image::ImageReader::new(std::io::Cursor::new(bytes))
        .with_guessed_format()
        .ok()?
        .into_dimensions()
        .ok()?;
    (w > 0 && h > 0).then_some([f64::from(w) * 914_400. / x, f64::from(h) * 914_400. / y])
}
