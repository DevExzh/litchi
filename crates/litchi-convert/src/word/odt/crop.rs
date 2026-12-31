//! ODF clips use lengths on the original image, independent of frame size.

use crate::shared::odf::units::{emu_to_cm, parse_length};
use litchi_imgconv::density::{bmp_dpi, jpeg_dpi, png_dpi, tiff_dpi};

fn natural(bytes: &[u8]) -> Option<[f64; 2]> {
    use crate::report::ImageKind;
    let dpi = match crate::shared::image::sniff(bytes) {
        ImageKind::Emf | ImageKind::Wmf => {
            let (w, h) = litchi_doc::writer::Picture::metafile_dimensions(bytes)?;
            return Some([w, h].map(|twips| f64::from(twips) * 635.0));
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

pub(super) fn read(clip: &str, bytes: &[u8]) -> Option<[i32; 4]> {
    if clip == "auto" {
        return Some([0; 4]);
    }
    let raw = clip.trim().strip_prefix("rect(")?.strip_suffix(')')?;
    let mut values = raw
        .split(|c: char| c == ',' || c.is_ascii_whitespace())
        .filter(|s| !s.is_empty());
    let mut lengths = [0; 4];
    for edge in &mut lengths {
        let value = values.next()?;
        if !matches!(value, "auto" | "0") {
            *edge = parse_length(value)?.emu()?.value;
        }
    }
    if values.next().is_some() {
        return None;
    }
    if lengths == [0; 4] {
        return Some([0; 4]);
    }
    let [w, h] = natural(bytes)?;
    let [t, r, b, l] = lengths;
    let frac = |v: i64, size: f64| {
        let scaled = (v as f64 * 100_000. / size).round();
        (f64::from(i32::MIN)..=f64::from(i32::MAX))
            .contains(&scaled)
            .then_some(scaled as i32)
    };
    Some([frac(l, w)?, frac(t, h)?, frac(r, w)?, frac(b, h)?])
}

pub(super) fn write([l, t, r, b]: [i32; 4], bytes: &[u8]) -> Option<String> {
    let [w, h] = natural(bytes)?;
    let length = |v: i32, size: f64| emu_to_cm((f64::from(v) * size / 100_000.).round() as i64);
    Some(format!(
        "rect({}, {}, {}, {})",
        length(t, h),
        length(r, w),
        length(b, h),
        length(l, w)
    ))
}
