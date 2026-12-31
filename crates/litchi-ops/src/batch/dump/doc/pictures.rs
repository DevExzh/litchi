//! Inline pictures replay at their marker in the text. The image payload
//! belongs to the Data block, which several characters can share.
use super::super::{Dump, File, FileFormat, Result, trial};
use super::{Code, Error, Key, Out, Props, SemanticLimits};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_doc::{Document, Image, Run, image::PictureFields};
use std::borrow::Cow;
use std::collections::{HashMap, HashSet};

/// Source parents in encounter order. A later trial can cut pictures in
/// several passes, so the first cut need not be the first missing picture.
#[derive(Clone, Default)]
pub(in crate::batch::dump) struct Locations(pub(super) Vec<(String, usize)>);

impl Locations {
    pub(super) fn omitted(&mut self, node: &crate::format::doc::Node<'_>) {
        let n = node.inline_picture_count();
        if n != 0 {
            self.record(&node.positional_path().to_string(), n);
        }
    }

    pub(super) fn record(&mut self, parent: &str, count: usize) {
        if count != 0 {
            if let Some((last, n)) = self.0.last_mut()
                && last == parent
            {
                *n += count;
            } else {
                self.0.push((parent.to_owned(), count));
            }
        }
    }

    pub(in crate::batch::dump) fn report(self, dump: &mut Dump) {
        if self.0.is_empty() {
            return;
        }
        let mut kept = HashMap::new();
        for item in &dump.items {
            if item.kind.as_deref() == Some("picture")
                && let Some(parent) = item.parent.as_deref()
            {
                *kept.entry(parent).or_insert(0usize) += 1;
            }
        }
        let mut first = None;
        let mut count = 0;
        for (path, n) in self.0 {
            let missing = n.saturating_sub(kept.remove(path.as_str()).unwrap_or(0));
            if missing != 0 {
                first.get_or_insert(path);
                count += missing;
            }
        }
        if let Some(path) = first {
            let noun = if count == 1 { "picture" } else { "pictures" };
            let message = format!("dump skipped {count} inline DOC {noun}, first at {path}");
            dump.warnings
                .push(Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Doc));
        }
    }
}

/// Retry only if the full plan would displace another command. Count
/// the markers left out on the second walk, without decoding them again.
#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(in crate::batch::dump) enum Plan {
    #[default]
    Include,
    Checked,
    Retry,
    Without(usize),
}

#[derive(Default)]
pub(super) struct Pictures {
    // Even an undecodable picture can make a table available once its
    // marker is stripped from the cell text.
    pub(super) pictured_cell: bool,
    // Copies in the text share one payload. Remember what a repeat need not
    // decode again: payloads that cannot replay and converted bitmaps.
    failed: HashSet<u32>,
    converted: HashMap<u32, Vec<u8>>,
    bytes: usize,
}

impl Pictures {
    pub(super) fn props(&mut self, doc: &Document, run: &Run) -> Option<Props<'static>> {
        let image = run.image()?;
        let offset = image.pic_offset();
        if image.drawing_shape_id().is_some() || self.failed.contains(&offset) {
            return None;
        }
        let props = self.read(doc, image);
        if props.is_none() {
            self.failed.insert(offset);
        }
        props
    }

    fn read(&mut self, doc: &Document, image: &Image) -> Option<Props<'static>> {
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
        let limit = budget / 4 * 3;
        let known = self.converted.get(&image.pic_offset());
        let bytes = match known {
            Some(png) if png.len() > limit => return None,
            Some(png) => Cow::Borrowed(png.as_slice()),
            None => litchi_imgconv::frame::office_bitmap(bytes, limit)?,
        };
        let mime = if known.is_some() || matches!(bytes, Cow::Owned(_)) {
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
        if let Cow::Owned(png) = bytes {
            self.converted.insert(image.pic_offset(), png);
        }
        if let Some(alt) = alt {
            props.push(Key::wire("alt"), alt);
        }
        if crop != [0; 4] {
            props.push(Key::wire("crop"), crate::format::doc::crop_text(crop));
        }
        Some(props)
    }

    pub(super) fn any(&self) -> bool {
        self.pictured_cell || self.bytes != 0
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

/// A picture can make a whole table or a comment anchor writable. Test
/// these together before cutting any of the commands they depend on.
pub(super) fn all_fit(out: &mut Out) -> bool {
    let mut ranks = vec![0; out.items.len()];
    trial::settle_with(
        FileFormat::Doc,
        &mut out.items,
        &mut ranks,
        true,
        true,
        &|items, _| super::limits::retained(items),
        &mut |_, _, _| (),
    )
}

/// Recover the same tables, comment offsets and formatting as the dump
/// without pictures. Only independent picture appends can spend the rest
/// of its budget. Their original parent paths are already in the commands.
pub(in crate::batch::dump) fn retry(file: &File, mut full: Dump) -> Result<Dump> {
    // A section or an inserted contents field can change paragraph indices.
    let changes_positions = full.items.iter().any(|i| {
        i.kind.as_deref() == Some("section")
            || i.parent.as_deref() == Some("/body") && i.kind.as_deref() == Some("field")
    });
    // A run after a marker can merge with the preceding text when the
    // marker is missing. Never append a picture after such a run.
    let mut later = HashSet::new();
    let mut pictures = Vec::new();
    for item in full.items.drain(..).rev() {
        let Some(parent) = item.parent.as_deref() else {
            continue;
        };
        if item.kind.as_deref() == Some("picture") && !parent.starts_with("/body/tbl[") {
            if !changes_positions && parent.starts_with("/body/p[") && !later.contains(parent) {
                pictures.push(item);
            }
            continue;
        }
        if parent.starts_with("/body/p[") && item.kind.as_deref() != Some("comment") {
            later.insert(parent.to_owned());
        }
    }
    drop(later);
    drop(full);
    let without = |sections| file.dump_content(true, Some(sections), false);
    let mut base = super::limits::settle(without(usize::MAX)?, &without)?;
    let Plan::Without(count) = base.doc_pictures else {
        return Ok(base);
    };
    if count == 0 {
        return Ok(base);
    }
    if !pictures.is_empty() {
        let mut ranks = vec![0; base.items.len()];
        ranks.extend(1..=pictures.len() as u32);
        base.items.extend(pictures.into_iter().rev());
        trial::settle_with(
            FileFormat::Doc,
            &mut base.items,
            &mut ranks,
            true,
            true,
            &|items, _| super::limits::retained(items),
            &mut |_, _, _| (),
        );
    }
    Ok(base)
}
