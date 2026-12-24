//! Word inline picture groups, including paired legacy fallback groups.

use super::super::{escape, picture::PicturePatch};
use super::{Error, Expected, InlineObject, Package, Source, Splices, UNSAFE};
use crate::edit::picture_payload::hex_digit;
use crate::{ImageType, Picture, PictureCompatibilityKind as Wrapper};
use std::borrow::Cow;
use std::io::Write as _;

impl InlineObject {
    /// Create a PNG or JPEG with its measured pixel dimensions. Prefer
    /// physical density in the image, falling back to 96 pixels per inch.
    ///
    /// # Errors
    /// Refuses unsupported payloads, text and unrepresentable geometry.
    pub fn picture(mut patch: PicturePatch, pixels: [u32; 2]) -> Result<Self, Error> {
        let data = patch.data.as_deref().ok_or(UNSAFE)?;
        let kind = crate::picture::detect_image_type(data);
        let mut picture = Picture::new(kind, Cow::Borrowed(data));
        let mut size = picture.display_twips();
        for (axis, px) in size.iter_mut().zip(pixels) {
            *axis = Some(
                axis.or_else(|| i32::try_from(px.checked_mul(15)?).ok())
                    .filter(|&n| n > 0)
                    .ok_or(UNSAFE)?,
            );
        }
        let [Some(w), Some(h)] = size else {
            return Err(UNSAFE);
        };
        let scale = |v: i32, n: i32, d: i32| {
            i32::try_from((i64::from(v) * i64::from(n) + i64::from(d / 2)) / i64::from(d))
                .ok()
                .filter(|&n| n > 0)
                .ok_or(UNSAFE)
        };
        patch.extent = match patch.extent {
            [None, None] => size,
            [Some(x), None] => [Some(x), Some(scale(x, h, w)?)],
            [None, Some(y)] => [Some(scale(y, w, h)?), Some(y)],
            both => both,
        };
        picture.goal_width = Some(w);
        picture.goal_height = Some(h);
        let values = patch.plan(&picture)?.unwrap_or_default();
        let mut bytes = Vec::with_capacity(data.len().saturating_mul(2).saturating_add(200));
        bytes.extend_from_slice(br"{\uc1{\*\shppict{\pict");
        if let Some(alt) = patch.alt.as_deref().filter(|s| !s.is_empty()) {
            bytes.extend_from_slice(br"{\*\picprop{\sp{\sn wzDescription}{\sv ");
            bytes.extend_from_slice(escape(alt).as_bytes());
            bytes.extend_from_slice(b"}}}");
        }
        // Word spells picw and pich in hundredths of a millimetre.
        let [gw, gh, sx, sy, l, t, r, b] = values;
        let _ = write!(
            bytes,
            r"\picscalex{}\picscaley{}\piccropl{}\piccropr{}\piccropt{}\piccropb{}\picw{}\pich{}\picwgoal{}\pichgoal{}",
            sx.unwrap_or(100),
            sy.unwrap_or(100),
            l.unwrap_or(0),
            r.unwrap_or(0),
            t.unwrap_or(0),
            b.unwrap_or(0),
            scale(w, 2540, 1440)?,
            scale(h, 2540, 1440)?,
            gw.unwrap_or(w),
            gh.unwrap_or(h)
        );
        bytes.extend_from_slice(if kind == ImageType::Png {
            br"\pngblip "
        } else {
            br"\jpegblip "
        });
        for b in data {
            bytes.extend_from_slice(&[hex_digit(b >> 4, false), hex_digit(b & 15, false)]);
        }
        bytes.extend_from_slice(b"}}}");
        Ok(Self {
            bytes,
            expected: Expected::Picture(patch),
        })
    }
}

pub(super) fn remove(
    source: &Source<'_>,
    package: &Package,
    indices: &[usize],
    out: &mut Splices,
) -> Result<(), Error> {
    let mut groups = source.groups.iter().enumerate();
    let mut twin = None;
    let mut found = 0;
    for anchor in &package.model().text_provenance().pictures {
        if anchor.wrapper == Some(Wrapper::NonShapePicture) {
            if twin.take() != Some(anchor.offset) {
                continue;
            }
        } else {
            twin = None;
            if indices.binary_search(&anchor.index).is_err() {
                continue;
            }
            found += 1;
            if anchor.wrapper.is_some() {
                twin = Some(anchor.offset);
            }
        }
        let (i, pict) = groups
            .find(|(_, g)| g.open + 1 == anchor.token)
            .ok_or(UNSAFE)?;
        if pict.word != b"pict" {
            return Err(UNSAFE);
        }
        let group = if anchor.wrapper.is_some() {
            let parents = source.groups.get(..i).ok_or(UNSAFE)?;
            let (outer, ancestors) = parents.split_last().ok_or(UNSAFE)?;
            if !matches!(outer.word.as_slice(), b"shppict" | b"nonshppict")
                || outer.close != pict.close + 1
                || outer.depth + 1 != pict.depth
                || !source
                    .bytes()
                    .get(outer.word_span.end..pict.range.start)
                    .ok_or(UNSAFE)?
                    .iter()
                    .all(u8::is_ascii_whitespace)
            {
                return Err(UNSAFE);
            }
            // Consume only the exact Unicode scope emitted by the encoder.
            ancestors
                .last()
                .filter(|g| {
                    g.close == outer.close + 1
                        && source.bytes().get(g.range.start..outer.range.start) == Some(br"{\uc1")
                })
                .unwrap_or(outer)
        } else {
            pict
        };
        out.push((group.range.clone(), Vec::new()));
    }
    if found != indices.len() {
        return Err(UNSAFE);
    }
    Ok(())
}
