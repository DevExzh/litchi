//! Inline pictures replay at their marker in the text. The image payload
//! belongs to the Data block, which several characters can share.
use super::{Key, Out, Props, SemanticLimits, warn};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_doc::{Document, Run, image::PictureFields};
use std::collections::HashSet;

#[derive(Default)]
pub(super) struct Pictures {
    offsets: HashSet<u32>,
    bytes: usize,
}

impl Pictures {
    pub(super) fn props(&mut self, doc: &Document, run: &Run) -> Option<Props<'static>> {
        let image = run.image()?;
        if image.drawing_shape_id().is_some() || !self.offsets.insert(image.pic_offset()) {
            return None;
        }
        let stream = doc.data_stream()?;
        let p = PictureFields::try_parse(stream, image.pic_offset() as usize)?;
        let width = i32::from(p.dxa_goal) * i32::from(p.mx) / 1000;
        let height = i32::from(p.dya_goal) * i32::from(p.my) / 1000;
        if !(1..=32767).contains(&width) || !(1..=32767).contains(&height) {
            return None;
        }
        let file = doc.image_data(image).ok()?;
        let bytes = file.data().ok()?;
        let mime = match file.extension() {
            "png" => "png",
            "jpg" | "jpeg" => "jpeg",
            "bmp" | "dib" => "bmp",
            "tif" | "tiff" => "tiff",
            _ => return None,
        };
        let (alt, crop) = image.inline_attributes(stream).ok()?;
        if crop[0].saturating_add(crop[2]) >= 65536 || crop[1].saturating_add(crop[3]) >= 65536 {
            return None;
        }
        // The aggregate crop parser takes signed thousandths of a percent.
        if crop
            .iter()
            .any(|&edge| i64::from(edge).abs() * 100_000 > i64::from(i32::MAX) * 65_536)
        {
            return None;
        }
        let budget = (4 * 1024 * 1024usize)
            .min(SemanticLimits::default().max_staged_bytes() / 2 - self.bytes)
            .checked_sub(128 + alt.as_ref().map_or(0, String::len))?;
        if alt
            .as_deref()
            .is_some_and(|s| s.encode_utf16().count() > 32767)
        {
            return None;
        }
        // Replay the converted bytes, so the size charged here includes
        // exactly the payload that the inline writer will embed.
        let bytes = litchi_imgconv::frame::office_bitmap(bytes, budget / 4 * 3)?;
        let mime = if matches!(bytes, std::borrow::Cow::Owned(_)) {
            "png"
        } else {
            mime
        };
        litchi_doc::writer::Picture::bitmap_dimensions(&bytes).ok()?;
        let mut src = format!("data:image/{mime};base64,");
        STANDARD.encode_string(bytes.as_ref(), &mut src);
        self.bytes += 4 * bytes.len().div_ceil(3) + 128 + alt.as_ref().map_or(0, String::len);
        let mut props = Props::new()
            .with(Key::wire("src"), src)
            .with(Key::wire("width"), i64::from(width) * 635)
            .with(Key::wire("height"), i64::from(height) * 635);
        if let Some(alt) = alt {
            props.push(Key::wire("alt"), alt);
        }
        if crop != [0; 4] {
            props.push(Key::wire("crop"), crate::format::doc::crop_text(crop));
        }
        Some(props)
    }

    pub(super) fn any(&self) -> bool {
        self.bytes != 0
    }
}

/// A plain body append retains both endpoints in best effort. Its text,
/// piece, formatting runs and indices grow the saved file by at most two
/// bytes per text byte plus 128 bytes per paragraph. Allow 64 KiB for the
/// template and stream rounding. The picture follows the last append.
pub(super) fn plain_body(items: &[crate::batch::BatchItem<'static>]) -> bool {
    let Some((picture, body)) = items.split_last() else {
        return false;
    };
    if picture.kind.as_deref() != Some("picture") {
        return false;
    }
    let mut file = 65536usize;
    let mut kept = 0usize;
    for item in body {
        if item.dump_version.is_some() {
            file += item.doc_fonts.as_deref().map_or(0, str::len);
        } else if (item.parent.as_deref() == Some("/body")
            && item.kind.as_deref() == Some("paragraph")
            || item.path.as_deref() == Some("/body/p[1]"))
            && item
                .props
                .as_ref()
                .is_none_or(|props| props.iter().all(|(k, _)| k.as_str() == "text"))
        {
            file += 128 + super::limits::text(item);
        } else {
            return false;
        }
        kept = kept.saturating_add(file * 2);
    }
    let limits = SemanticLimits::default();
    kept.saturating_add((file + super::limits::text(picture) + 128 * body.len()) * 2)
        < limits.max_snapshot_bytes()
        && super::limits::within_limits(items, limits)
}

pub(super) fn settle(out: &mut Out) {
    if !super::limits::tables_fit(&out.items) && !plain_body(&out.items) {
        let mut rank = 0;
        let mut ranks = out
            .items
            .iter()
            .map(|item| {
                if item.kind.as_deref() == Some("picture") {
                    rank += 1;
                    rank
                } else {
                    0
                }
            })
            .collect();
        let mut skipped = false;
        super::super::trial::settle(
            litchi_core::FileFormat::Doc,
            &mut out.items,
            &mut ranks,
            true,
            &|items, _| super::limits::retained(items),
            &mut |_, _, _| skipped = true,
        );
        if skipped {
            warn(
                out,
                "dump skipped DOC pictures to stay within replay limits",
            );
        }
    }
}
