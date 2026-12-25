//! Word inline picture groups, including paired legacy fallback groups.

use super::super::{Group, escape, picture::PicturePatch};
use super::{Error, Expected, InlineObject, InlinePlace, Package, SCOPE, Source, Splices, refused};
use crate::edit::picture_payload::hex_digit;
use crate::model::provenance::InlinePicture;
use crate::{ImageType, Picture, PictureCompatibilityKind as Wrapper};
use std::borrow::Cow;
use std::io::Write as _;

const WRAPPER: &[u8] = br"{\*\shppict";

/// Write a picture that shares its place with another one without the
/// `\shppict` wrapper: a second such wrapper at one place is read as a
/// duplicate of the first.
pub(super) fn unwrap_neighbors(package: &Package, items: &mut [(InlinePlace, InlineObject)]) {
    let taken = package.model().picture_compatibility_records();
    let mut last = None;
    for (place, object) in items {
        if !matches!(object.expected, Expected::Picture(_)) {
            continue;
        }
        let at = place.position;
        if last == Some(at)
            || taken
                .binary_search_by_key(&at, |record| record.position)
                .is_ok()
        {
            object.bytes.drain(SCOPE.len()..SCOPE.len() + WRAPPER.len());
            object.bytes.pop();
        }
        last = Some(at);
    }
}

impl InlineObject {
    /// Create a PNG or JPEG with its measured pixel dimensions. Prefer
    /// physical density in the image, falling back to 96 pixels per inch.
    ///
    /// # Errors
    /// Refuses unsupported payloads, text and unrepresentable geometry.
    pub fn picture(mut patch: PicturePatch, pixels: [u32; 2]) -> Result<Self, Error> {
        let data = patch.data.as_deref().ok_or_else(refused)?;
        let kind = crate::picture::detect_image_type(data);
        let mut picture = Picture::new(kind, Cow::Borrowed(data));
        let mut size = picture.display_twips();
        for (axis, px) in size.iter_mut().zip(pixels) {
            *axis = Some(
                axis.or_else(|| i32::try_from(px.checked_mul(15)?).ok())
                    .filter(|&n| n > 0)
                    .ok_or_else(refused)?,
            );
        }
        let [Some(w), Some(h)] = size else {
            return Err(refused());
        };
        let scale = |v: i32, n: i32, d: i32| {
            i32::try_from((i64::from(v) * i64::from(n) + i64::from(d / 2)) / i64::from(d))
                .ok()
                .filter(|&n| n > 0)
                .ok_or_else(refused)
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
        // SCOPE and WRAPPER come first.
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
        Ok(Self::new(bytes, Expected::Picture(Box::new(patch))))
    }
}

/// The whole group of a parsed picture, with its wrapper and the Unicode scope
/// that the encoder writes.
fn group<'a>(source: &'a Source<'_>, anchor: &InlinePicture) -> Option<&'a Group> {
    let groups = &source.groups;
    let open = anchor.token.checked_sub(1)?;
    let mut i = groups.binary_search_by_key(&open, |g| g.open).ok()?;
    let pict = groups.get(i).filter(|g| g.word == b"pict")?;
    let mut group = pict;
    if anchor.wrapper.is_some() {
        i = i.checked_sub(1)?;
        group = groups.get(i)?;
        let blank = |gap: std::ops::Range<usize>| {
            let gap = source.bytes().get(gap);
            gap.is_some_and(|gap| gap.iter().all(u8::is_ascii_whitespace))
        };
        if !matches!(group.word.as_slice(), b"shppict" | b"nonshppict")
            || group.depth + 1 != pict.depth
            || !blank(group.word_span.end..pict.range.start)
            || !blank(pict.range.end..group.range.end.saturating_sub(1))
        {
            return None;
        }
    }
    let scope = i.checked_sub(1).and_then(|i| groups.get(i)).filter(|g| {
        g.close == group.close + 1
            && source.bytes().get(g.range.start..group.range.start) == Some(SCOPE)
    });
    Some(scope.unwrap_or(group))
}

/// Where every picture of the body ends, a fallback copy included.
pub(super) fn ends(source: &Source<'_>, package: &Package) -> Option<Vec<usize>> {
    let mut ends = Vec::new();
    let mut last = None;
    for anchor in &package.model().text_provenance().pictures {
        let end = group(source, anchor)?.range.end;
        if anchor.wrapper != Some(Wrapper::NonShapePicture) {
            ends.push(end);
            last = Some(anchor.offset);
        } else if last == Some(anchor.offset)
            && let Some(last) = ends.last_mut()
        {
            *last = end;
        }
    }
    Some(ends)
}

/// The number of pictures in the body.
#[inline(never)]
pub(super) fn count(package: &Package) -> usize {
    package.inline_pictures_from(0, 0).count()
}

pub(super) fn remove(
    source: &Source<'_>,
    package: &Package,
    indices: &[usize],
    out: &mut Splices,
) -> Result<(), Error> {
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
        let group = group(source, anchor).ok_or_else(refused)?;
        out.push((group.range.clone(), Vec::new()));
    }
    if found != indices.len() {
        return Err(refused());
    }
    Ok(())
}
