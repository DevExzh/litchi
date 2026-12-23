//! Inline pictures and their Word compatibility copies, edited on one source.

use super::{Bump, Commit, Error, Group, Package, Source, Token, control_name, escape};
use crate::edit::{
    Edit, byte_offsets, ensure_changed_publication_allowed, picture_payload, run_transport,
    splice_body_ranges,
};
use crate::{ImageType, Picture, PictureCompatibilityKind as Wrapper};
use std::ops::Range;

mod raster;

type Splices = Vec<(Range<usize>, Vec<u8>)>;

/// A partial update of an inline picture. Unspecified fields retain their values.
#[derive(Clone, Debug, Default)]
pub struct PicturePatch {
    /// Display width and height in twips.
    pub extent: [Option<i32>; 2],
    /// Left, top, right and bottom edges in thousandths of one percent.
    pub crop: [Option<i32>; 4],
    /// Replacement alternative text.
    pub alt: Option<String>,
    /// Replacement PNG or JPEG bytes.
    pub data: Option<Vec<u8>>,
}

fn ratio(value: i32, multiplier: i32, divisor: i32) -> Option<i32> {
    if divisor <= 0 {
        return None;
    }
    let n = i64::from(value) * i64::from(multiplier);
    let d = i64::from(divisor);
    i32::try_from((n + n.signum() * (d / 2)) / d).ok()
}

impl Picture<'_> {
    /// Scaled goal extents in twips, falling back to the stored dimensions.
    #[must_use]
    pub fn display_twips(&self) -> [Option<i32>; 2] {
        let scaled = |goal: Option<i32>, scale: Option<i32>| {
            i32::try_from(i64::from(goal?) * i64::from(scale.unwrap_or(100)) / 100).ok()
        };
        [
            scaled(self.goal_width, self.scale_x).or(self.width),
            scaled(self.goal_height, self.scale_y).or(self.height),
        ]
    }

    fn goals(&self) -> [Option<i32>; 2] {
        [
            self.goal_width.or(self.width),
            self.goal_height.or(self.height),
        ]
    }

    fn edges(&self) -> [Option<i32>; 4] {
        [
            self.crop.left,
            self.crop.top,
            self.crop.right,
            self.crop.bottom,
        ]
    }

    /// Crop distances as fractions of the original picture, in thousandths of a percent.
    #[must_use]
    pub fn crop_percentages(&self) -> Option<[i32; 4]> {
        let edges = self.edges();
        if edges.iter().all(Option::is_none) {
            return None;
        }
        let mut result = [0; 4];
        let [w, h] =
            raster::twips(self.data()).map_or_else(|| self.goals(), |sizes| sizes.map(Some));
        for ((slot, edge), size) in result.iter_mut().zip(edges).zip([w, h, w, h]) {
            if let Some(n) = edge
                && n != 0
            {
                *slot = ratio(n, 100_000, size?)?;
            }
        }
        Some(result)
    }

    /// The scalar OfficeArt description of the picture.
    #[must_use]
    pub fn alt_text(&self) -> Option<&str> {
        self.shape_properties
            .as_ref()?
            .properties
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case("wzDescription"))
            .map(|p| p.value.as_ref())
    }
}

impl PicturePatch {
    /// Whether an assignment differs from the original displayed properties.
    #[must_use]
    pub fn changes(&self, picture: &Picture<'_>) -> bool {
        let extent = picture.display_twips();
        let crop = picture.crop_percentages().unwrap_or_default();
        self.extent
            .iter()
            .zip(extent)
            .any(|(v, old)| v.is_some() && *v != old)
            || self
                .crop
                .iter()
                .zip(crop)
                .any(|(v, old)| v.is_some_and(|v| v != old))
            || self
                .alt
                .as_deref()
                .is_some_and(|s| s != picture.alt_text().unwrap_or_default())
            || self.data.as_deref().is_some_and(|b| b != picture.data())
    }
}

impl Package {
    /// Main-story picture indices and text offsets in source order, excluding fallback copies.
    /// Start at the first picture meeting both lower bounds.
    pub fn inline_pictures_from(
        &self,
        offset: usize,
        index: usize,
    ) -> impl Iterator<Item = (usize, usize)> + '_ {
        let anchors = &self.model().text_provenance().pictures;
        let first = anchors.partition_point(|a| a.offset < offset || a.index < index);
        anchors
            .get(first..)
            .unwrap_or_default()
            .iter()
            .filter(|p| p.wrapper != Some(Wrapper::NonShapePicture))
            .map(|p| (p.index, p.offset))
    }
}

const INVALID: Error = Error::unsupported_source("invalid or ambiguous RTF inline picture update");

impl Edit {
    /// Publish a batch indexed by the source package's inline pictures.
    ///
    /// # Errors
    /// Refuses duplicate or invalid targets, conflicting edits, limits, and failed readback.
    pub fn commit_pictures(mut self, updates: &[(usize, PicturePatch)]) -> Result<Commit, Error> {
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(updates.len())?;
        let package = self.source.clone();
        let pictures = package.pictures();
        let mut pending = vec![None; pictures.len()];
        for (index, patch) in updates {
            if pending
                .get_mut(*index)
                .ok_or(INVALID)?
                .replace(patch)
                .is_some()
            {
                return Err(Error::PatchConflict);
            }
        }
        let anchors = &package.model().text_provenance().pictures;
        let mut changed = 0;
        let mut found = 0;
        for (i, anchor) in anchors.iter().enumerate() {
            if anchor.wrapper == Some(Wrapper::NonShapePicture) {
                continue;
            }
            let index = anchor.index;
            let Some(patch) = *pending.get(index).ok_or(INVALID)? else {
                continue;
            };
            found += 1;
            if !patch.changes(pictures.get(index).ok_or(INVALID)?) {
                *pending.get_mut(index).ok_or(INVALID)? = None;
                continue;
            }
            changed += 1;
            let charge = patch
                .data
                .as_ref()
                .map_or(0, Vec::len)
                .saturating_mul(2)
                .saturating_add(patch.alt.as_ref().map_or(0, String::len));
            self.charge_replacement(charge)?;
            if anchor.wrapper == Some(Wrapper::ShapePicture)
                && let Some(next) = anchors.get(i + 1)
                && next.wrapper == Some(Wrapper::NonShapePicture)
                && next.offset == anchor.offset
            {
                self.charge_replacement(charge)?;
                *pending.get_mut(next.index).ok_or(INVALID)? = Some(patch);
            }
        }
        if found != updates.len() {
            return Err(INVALID);
        }
        if changed == 0 {
            return Ok(Commit::new(self.source, package, 0, Vec::new()));
        }
        ensure_changed_publication_allowed(&package)?;
        let bytes = package.source_bytes().ok_or(INVALID)?;
        let view = run_transport(bytes)?;
        let input = view
            .as_deref()
            .or_else(|| std::str::from_utf8(bytes).ok())
            .ok_or(INVALID)?;
        let arena = Bump::new();
        let source = Source::new(&package, input, &arena)?;
        let mut out = Vec::new();
        let mut groups = source.groups.iter().enumerate();
        for anchor in anchors {
            let index = anchor.index;
            let Some(patch) = *pending.get(index).ok_or(INVALID)? else {
                continue;
            };
            let (g, group) = groups
                .find(|(_, group)| group.open + 1 >= anchor.token)
                .ok_or(INVALID)?;
            if group.open + 1 != anchor.token || group.word != b"pict" {
                return Err(INVALID);
            }
            let nested = source.groups.get(g..).ok_or(INVALID)?;
            let end = nested.iter().take_while(|p| p.open < group.close).count();
            splice_picture(
                &source,
                nested.get(..end).ok_or(INVALID)?,
                pictures.get(index).ok_or(INVALID)?,
                patch,
                &mut out,
            )?;
        }
        out.sort_by_key(|(range, _)| (range.start, range.end));
        if view.is_some() {
            byte_offsets(
                input,
                &mut out.iter_mut().flat_map(|(r, _)| [&mut r.start, &mut r.end]),
            )?;
        }
        let output = splice_body_ranges(bytes, &out, package.limits())?;
        let next = Package::from_bytes_with_options(&output, package.options())?;
        if package.text() != next.text()
            || pictures.len() != next.pictures().len()
            || !package
                .inline_pictures_from(0, 0)
                .eq(next.inline_pictures_from(0, 0))
        {
            return Err(INVALID);
        }
        for ((old, new), patch) in pictures.iter().zip(next.pictures()).zip(pending) {
            if let Some(patch) = patch {
                let expected = geometry(old, patch)?;
                if expected
                    .iter()
                    .zip(fields(new))
                    .any(|(v, n)| v.is_some() && *v != n)
                    || new.data() != patch.data.as_deref().unwrap_or(old.data())
                    || new.image_type
                        != patch
                            .data
                            .as_deref()
                            .filter(|data| *data != old.data())
                            .map_or(old.image_type, crate::picture::detect_image_type)
                    || new.alt_text().unwrap_or_default()
                        != patch.alt.as_deref().or(old.alt_text()).unwrap_or_default()
                {
                    return Err(INVALID);
                }
            } else if old != new {
                return Err(INVALID);
            }
        }
        Ok(Commit::new(self.source, next, changed, Vec::new()))
    }
}

static WORDS: [&[u8]; 8] = [
    b"picwgoal",
    b"pichgoal",
    b"picscalex",
    b"picscaley",
    b"piccropl",
    b"piccropt",
    b"piccropr",
    b"piccropb",
];

fn fields(p: &Picture<'_>) -> [Option<i32>; 8] {
    let [l, t, r, b] = p.edges();
    [
        p.goal_width,
        p.goal_height,
        p.scale_x,
        p.scale_y,
        l,
        t,
        r,
        b,
    ]
}

// Resolve extents first, then project all affected crop percentages onto the
// final unscaled rectangle, including explicitly repeated percentages.
fn geometry(p: &Picture<'_>, patch: &PicturePatch) -> Result<[Option<i32>; 8], Error> {
    let [old_w, old_h] = p.display_twips();
    let [w, h] = patch.extent;
    let w = w.filter(|v| Some(*v) != old_w);
    let h = h.filter(|v| Some(*v) != old_h);
    if w.is_some_and(|v| v <= 0) || h.is_some_and(|v| v <= 0) {
        return Err(INVALID);
    }
    let old_raster = raster::twips(p.data());
    let [old_w, old_h] = old_raster.map_or_else(|| p.goals(), |sizes| sizes.map(Some));
    let [gw, gh] = p.goals();
    let replacement = patch.data.as_deref().map_or(old_raster, raster::twips);
    let [new_w, new_h] = replacement.map_or([w.or(gw), h.or(gh)], |sizes| sizes.map(Some));
    let dx = new_w.filter(|v| Some(*v) != old_w);
    let dy = new_h.filter(|v| Some(*v) != old_h);
    let [cl, ct, cr, cb] = patch.crop;
    let [l, t, r, b] = p.edges();
    let edge = |old: Option<i32>,
                percent: Option<i32>,
                goal: Option<i32>,
                new: Option<i32>|
     -> Result<Option<i32>, Error> {
        let old = old.unwrap_or(0);
        let value = if let Some(percent) = percent {
            if new.is_none()
                && (old == 0 && percent == 0
                    || goal.and_then(|g| ratio(old, 100_000, g)) == Some(percent))
            {
                return Ok(None);
            }
            let n = ratio(percent, new.or(goal).ok_or(INVALID)?, 100_000).ok_or(INVALID)?;
            if (new.is_none() && n == old) || (n == 0 && percent != 0) {
                return Err(INVALID);
            }
            n
        } else if let Some(size) = new
            && old != 0
        {
            ratio(old, size, goal.ok_or(INVALID)?).ok_or(INVALID)?
        } else {
            return Ok(None);
        };
        Ok((value != old).then_some(value))
    };
    Ok([
        w,
        h,
        w.and(p.scale_x).map(|_| 100),
        h.and(p.scale_y).map(|_| 100),
        edge(l, cl, old_w, dx)?,
        edge(t, ct, old_h, dy)?,
        edge(r, cr, old_w, dx)?,
        edge(b, cb, old_h, dy)?,
    ])
}

fn splice_picture(
    source: &Source<'_>,
    groups: &[Group],
    picture: &Picture<'_>,
    patch: &PicturePatch,
    out: &mut Splices,
) -> Result<(), Error> {
    use std::io::Write as _;
    let root = groups.first().ok_or(INVALID)?;
    let child = |word: &[u8]| {
        groups
            .iter()
            .find(|g| g.depth == root.depth + 1 && g.word == word)
    };
    let props = child(b"picprop");
    let at = props.map_or(root.word_span.end, |g| g.range.end);
    let mut insert = Vec::new();
    if let Some(alt) = &patch.alt
        && picture.alt_text().unwrap_or_default() != alt
    {
        if alt.trim() != alt || alt.chars().any(char::is_control) {
            return Err(INVALID);
        }
        let value = format!("{{\\sv {}}}", escape(alt));
        let mut descriptions = picture
            .shape_properties
            .iter()
            .flat_map(|s| &s.properties)
            .enumerate()
            .filter(|(_, p)| p.name.eq_ignore_ascii_case("wzDescription"));
        if let Some((index, property)) = descriptions.next() {
            if descriptions.next().is_some() || property.binary_value.is_some() {
                return Err(INVALID);
            }
            let sv = groups
                .iter()
                .filter(|g| g.depth == root.depth + 3 && g.word == b"sv")
                .nth(index)
                .ok_or(INVALID)?;
            out.push((sv.range.clone(), value.into_bytes()));
        } else {
            let record = format!("{{\\sp{{\\sn wzDescription}}{value}}}");
            if let Some(g) = props {
                let pos = g.range.end - 1;
                out.push((pos..pos, record.into_bytes()));
            } else {
                let _ = write!(insert, "{{\\*\\picprop{record}}}");
            }
        }
    }
    let data = patch.data.as_deref().filter(|b| *b != picture.data());
    if let Some(bytes) = data {
        let kind = crate::picture::detect_image_type(bytes);
        picture_payload::validate_supported_image(kind, bytes)?;
        insert.extend_from_slice(if kind == ImageType::Png {
            br"\pngblip"
        } else {
            br"\jpegblip"
        });
        if let Some(uid) = child(b"blipuid") {
            out.push((uid.range.clone(), Vec::new()));
        }
    }
    let mut changes = geometry(picture, patch)?;
    let mut depth = 0usize;
    let mut replaced = false;
    let range = root.open + 2..root.close;
    let tokens = source.tokens.get(range.clone()).ok_or(INVALID)?;
    let spans = source.spans.get(range).ok_or(INVALID)?;
    for (token, span) in tokens.iter().zip(spans.iter().cloned()) {
        let raw = source.bytes().get(span.clone()).ok_or(INVALID)?;
        match token {
            Token::OpenBrace => depth += 1,
            Token::CloseBrace => depth -= 1,
            _ if depth != 0 => {},
            Token::Control(_) => {
                let name = control_name(raw);
                if let Some(j) = WORDS.iter().position(|&word| word == name)
                    && let Some(n) = changes.get_mut(j).and_then(Option::take)
                {
                    let end = span.end - usize::from(raw.ends_with(b" "));
                    out.push((span.start + 1 + name.len()..end, n.to_string().into_bytes()));
                } else if data.is_some()
                    && matches!(
                        name,
                        b"pngblip"
                            | b"jpegblip"
                            | b"wmetafile"
                            | b"emfblip"
                            | b"bliptag"
                            | b"blipupi"
                            | b"macpict"
                    )
                {
                    out.push((span, Vec::new()));
                }
            },
            Token::Text(text) if text.trim().is_empty() => {},
            Token::Text(_) | Token::Binary(_) => {
                let Some(data) = data else { break };
                let mut payload = Vec::new();
                if !replaced {
                    payload.reserve(data.len() * 2 + 1);
                    payload.push(b'\n');
                    for &b in data {
                        payload.push(picture_payload::hex_digit(b >> 4, false));
                        payload.push(picture_payload::hex_digit(b & 15, false));
                    }
                    replaced = true;
                }
                out.push((span, payload));
            },
        }
    }
    for (name, value) in WORDS.iter().zip(changes) {
        if let Some(n) = value {
            insert.push(b'\\');
            insert.extend_from_slice(name);
            let _ = write!(insert, "{n}");
        }
    }
    if !insert.is_empty() {
        insert.push(b' ');
        out.push((at..at, insert));
    }
    Ok(())
}
