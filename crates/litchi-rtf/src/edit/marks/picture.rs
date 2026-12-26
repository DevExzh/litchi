//! Inline pictures and their Word compatibility copies, edited on one source.

use super::{Bump, Commit, Error, Group, Package, Source, Token, control_name, escape};
use crate::edit::{
    Edit, byte_offsets, ensure_changed_publication_allowed, picture_payload, run_transport,
    splice_body_ranges,
};
use crate::{ImageType, Picture, PictureCompatibilityKind as Wrapper};
use std::ops::Range;

mod geometry;
use geometry::{Controls, fields};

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

impl Picture<'_> {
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
        self.check(picture).unwrap_or(true)
    }

    /// Check one update against its original picture and report whether it changes anything.
    ///
    /// # Errors
    /// Refuses unrepresentable geometry, invalid alternative text or an unsupported image.
    pub fn check(&self, picture: &Picture<'_>) -> Result<bool, Error> {
        Ok(self.plan(picture)?.is_some())
    }

    pub(super) fn plan(&self, picture: &Picture<'_>) -> Result<Option<Controls>, Error> {
        let data = self.data.as_deref().filter(|b| *b != picture.data());
        let controls = geometry::resolve(picture, self, data.is_some())?;
        let alt = self
            .alt
            .as_deref()
            .filter(|s| *s != picture.alt_text().unwrap_or_default());
        if let Some(s) = alt
            && (s.trim() != s || s.chars().any(char::is_control))
        {
            return Err(Error::unsupported_source(
                "RTF picture alt text cannot have outer spaces or control characters",
            ));
        }
        if let Some(text) = alt {
            // Escaped symbols and Unicode controls split transport tokens.
            // Check the token limit before a reparse loses the command index.
            let token_limit = crate::parser::MAX_TEXT_INTERMEDIATE_BYTES;
            if text.len() > token_limit {
                let longest = text
                    .as_bytes()
                    .split(|b| !b.is_ascii() || matches!(b, b'{' | b'}' | b'\\'))
                    .map(<[u8]>::len)
                    .max()
                    .unwrap_or(0);
                crate::error::Ceiling::new("RTF picture alt text token", token_limit)
                    .check(longest)?;
            }
        }
        if let Some(bytes) = self.data.as_deref() {
            picture_payload::validate_supported_image(
                crate::picture::detect_image_type(bytes),
                bytes,
            )
            .map_err(|_| {
                Error::unsupported_source("RTF picture src requires PNG or JPEG image data")
            })?;
        }
        Ok((alt.is_some() || data.is_some() || controls != [None; 8]).then_some(controls))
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

const INVALID: Error = Error::unsupported_source(
    "cannot isolate or verify the RTF picture controls in the source group",
);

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
        let mut controls = Vec::with_capacity(updates.len());
        for (ordinal, (index, patch)) in updates.iter().enumerate() {
            controls.push(
                patch
                    .plan(pictures.get(*index).ok_or(INVALID)?)
                    .map_err(|e| e.at_update(ordinal))?,
            );
            if pending
                .get_mut(*index)
                .ok_or(INVALID)?
                .replace((ordinal, patch))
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
            let Some((ordinal, patch)) = *pending.get(index).ok_or(INVALID)? else {
                continue;
            };
            found += 1;
            if controls.get(ordinal).ok_or(INVALID)?.is_none() {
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
            self.charge_replacement(charge)
                .map_err(|e| e.at_update(ordinal))?;
            if anchor.wrapper == Some(Wrapper::ShapePicture)
                && let Some(next) = anchors.get(i + 1)
                && next.wrapper == Some(Wrapper::NonShapePicture)
                && next.offset == anchor.offset
            {
                self.charge_replacement(charge)
                    .map_err(|e| e.at_update(ordinal))?;
                *pending.get_mut(next.index).ok_or(INVALID)? = Some((ordinal, patch));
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
            let Some((ordinal, patch)) = *pending.get(index).ok_or(INVALID)? else {
                continue;
            };
            let missing = || INVALID.at_update(ordinal);
            let (g, group) = groups
                .find(|(_, group)| group.open + 1 >= anchor.token)
                .ok_or_else(missing)?;
            if group.open + 1 != anchor.token || group.word != b"pict" {
                return Err(missing());
            }
            let nested = source.groups.get(g..).ok_or_else(missing)?;
            let end = nested.iter().take_while(|p| p.open < group.close).count();
            splice_picture(
                &source,
                nested.get(..end).ok_or_else(missing)?,
                pictures.get(index).ok_or_else(missing)?,
                patch,
                controls
                    .get(ordinal)
                    .copied()
                    .flatten()
                    .ok_or_else(missing)?,
                &mut out,
            )
            .map_err(|e| e.at_update(ordinal))?;
        }
        litchi_core::sort::by_key(&mut out, |(range, _)| (range.start, range.end));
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
            if let Some((ordinal, patch)) = patch {
                let expected = controls.get(ordinal).copied().flatten().ok_or(INVALID)?;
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
                    return Err(INVALID.at_update(ordinal));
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

fn splice_picture(
    source: &Source<'_>,
    groups: &[Group],
    picture: &Picture<'_>,
    patch: &PicturePatch,
    mut changes: Controls,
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
        let mut size = "wzDescription".len().saturating_add(alt.len());
        let mut count = 1;
        for p in picture.shape_properties.iter().flat_map(|s| &s.properties) {
            if !p.name.eq_ignore_ascii_case("wzDescription") {
                count += 1;
                size = size
                    .saturating_add(p.name.len())
                    .saturating_add(p.value.len())
                    .saturating_add(p.binary_value.as_deref().map_or(0, <[u8]>::len));
            }
        }
        crate::error::Ceiling::new(
            "RTF picture shape properties",
            crate::MAX_PICTURE_SHAPE_PROPERTIES,
        )
        .check(count)?;
        crate::error::Ceiling::new(
            "RTF picture shape-property bytes",
            crate::MAX_PICTURE_SHAPE_PROPERTY_BYTES,
        )
        .check(size)?;
        let value = format!("{{\\sv {}}}", escape(alt));
        let mut descriptions = picture
            .shape_properties
            .iter()
            .flat_map(|s| &s.properties)
            .enumerate()
            .filter(|(_, p)| p.name.eq_ignore_ascii_case("wzDescription"));
        if let Some((index, property)) = descriptions.next() {
            if descriptions.next().is_some() || property.binary_value.is_some() {
                return Err(Error::unsupported_source(
                    "RTF alt needs a single text description",
                ));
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
    for (new, old) in changes.iter_mut().zip(fields(picture)) {
        if *new == old {
            *new = None;
        }
    }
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
