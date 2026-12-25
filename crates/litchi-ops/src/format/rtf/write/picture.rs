//! Main-story picture assignments and positional batches.

use super::super::spec::PICTURE_PROPS;
use super::objects::refuse;
use super::update::unsupported;
use super::{Commit, Rtf, bound, native_edit, publish_format};
use crate::error::{Code, Error, Result};
use crate::props::{CoerceScratch, Props, safe_coerce_error};
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use litchi_core::FileFormat;
use litchi_rtf::edit::PicturePatch;

static ALIASES: [(&str, usize); 5] = [
    ("w", 0),
    ("h", 1),
    ("altText", 3),
    ("description", 3),
    ("path", 9),
];

fn invalid() -> Error {
    Error::new(
        Code::InvalidValue,
        "invalid or conflicting RTF picture properties",
    )
    .with_format(FileFormat::Rtf)
}

fn percentage(raw: &str, signed: bool) -> Option<i32> {
    let raw = raw.trim();
    let percent;
    let value = if raw.ends_with('%') {
        raw
    } else {
        percent = format!("{raw}%");
        &percent
    };
    let (min, max) = if signed {
        (i32::MIN, i32::MAX)
    } else {
        (0, 100_000)
    };
    litchi_drawingml::lexical::percentage_in(value, min, max).ok()
}

fn read_source(src: &str, maximum: usize) -> Result<Vec<u8>> {
    let check = |n| bound(LimitKind::StagedBytes, n, maximum);
    if let Some(uri) = src.strip_prefix("data:") {
        use base64::Engine as _;
        let (header, data) = uri.split_once(',').ok_or_else(invalid)?;
        if !header.ends_with(";base64") {
            return Err(invalid());
        }
        check(data.len() / 4 * 3)?;
        return base64::engine::general_purpose::STANDARD
            .decode(data.trim())
            .map_err(|_| invalid());
    }
    crate::format::picture_bytes(src, maximum, check)
}

fn resolve(key: &str) -> Option<usize> {
    PICTURE_PROPS
        .iter()
        .position(|p| p.access.set && key.eq_ignore_ascii_case(p.name))
        .or_else(|| {
            ALIASES
                .iter()
                .find(|(name, _)| key.eq_ignore_ascii_case(name))
                .map(|a| a.1)
        })
}

// Keep the wire spelling available to the warning retry. If two edges on
// the same axis conflict, drop the later one first.
fn picture_error(error: litchi_rtf::edit::Error, props: &Props<'_>) -> Error {
    use litchi_rtf::edit::Error as Native;
    let cause = match &error {
        Native::Update { source, .. } => source.as_ref(),
        e => e,
    };
    if let Native::PictureCrop { vertical, reason } = cause {
        let mut extent = None;
        let mut crop = None;
        for (key, _) in props.iter() {
            match resolve(key.as_str()) {
                Some(4) => crop = Some(key),
                Some(i @ 5..=8) if (i % 2 == 0) == *vertical => crop = Some(key),
                Some(i @ 0..=1) if (i == 1) == *vertical => extent = Some(key),
                _ => {},
            }
        }
        if let Some(key) = crop.or(extent) {
            return unsupported(key.as_str(), reason);
        }
    }
    super::update::error(error, &[])
}

fn parse(props: &Props<'_>, limit: usize) -> Result<PicturePatch> {
    let mut patch = PicturePatch::default();
    let mut seen = 0_u16;
    let mut src = None;
    for (key, value) in props.iter() {
        let index = resolve(key.as_str()).ok_or_else(|| {
            unsupported(
                key.as_str(),
                "the requested RTF picture property is not writable",
            )
        })?;
        let bad = || invalid().with_property_wire(key.as_str().to_owned());
        // The compound spelling assigns all four edges. Check conflicts
        // after parsing, so malformed values remain invalid in warning mode.
        let mask = if index == 4 { 0b1111 << 5 } else { 1 << index };
        let mut scratch = CoerceScratch::new();
        let scalar = value
            .coerce(PICTURE_PROPS[index].ty, &mut scratch)
            .map_err(|e| {
                safe_coerce_error(e)
                    .with_property_wire(key.as_str().to_owned())
                    .with_format(FileFormat::Rtf)
            })?;
        match (index, scalar) {
            (0 | 1, Some(Scalar::Length(length))) => {
                let n = length.checked_twips().ok_or_else(bad)?;
                if n <= 0 {
                    return Err(bad());
                }
                patch.extent[index] = Some(n);
            },
            (3, Some(Scalar::Text(s))) => patch.alt = Some(s.to_owned()),
            (4, Some(Scalar::Text(s))) => {
                if s.contains(',') {
                    let mut parts = s.split(',');
                    for edge in &mut patch.crop {
                        *edge =
                            Some(percentage(parts.next().ok_or_else(bad)?, true).ok_or_else(bad)?);
                    }
                    if parts.next().is_some() {
                        return Err(bad());
                    }
                } else {
                    patch.crop = [Some(percentage(s, false).ok_or_else(bad)?); 4];
                }
            },
            (5..=8, Some(Scalar::Text(s))) => {
                patch.crop[index - 5] = Some(percentage(s, false).ok_or_else(bad)?)
            },
            (9, _) => src = Some((key, value.as_text().ok_or_else(bad)?)),
            _ => return Err(bad()),
        }
        if seen & mask != 0 {
            return Err(unsupported(
                key.as_str(),
                "conflicting RTF picture assignments",
            ));
        }
        seen |= mask;
    }
    if seen == 0 {
        return Err(invalid());
    }
    if let Some((key, src)) = src {
        patch.data = Some(
            read_source(src, limit).map_err(|e| e.with_property_wire(key.as_str().to_owned()))?,
        );
    }
    Ok(patch)
}

pub(super) fn create(props: &Props<'_>, limit: usize) -> Result<litchi_rtf::edit::InlineObject> {
    let patch = if props.is_empty() {
        PicturePatch::default()
    } else {
        parse(props, limit)?
    };
    let key = |index| {
        props
            .iter()
            .find(|(k, _)| resolve(k.as_str()) == Some(index))
            .map_or("src", |(k, _)| k.as_str())
    };
    let data = patch.data.as_deref().ok_or_else(|| {
        refuse(
            Code::MissingProperty,
            "src",
            "an RTF picture needs a PNG or JPEG source".into(),
        )
    })?;
    let others: [(&[u8], _); 7] = [
        (b"GIF8", "GIF"),
        (b"BM", "BMP"),
        (b"\x01\0\0\0", "EMF"),
        (b"\xd7\xcd\xc6\x9a", "WMF"),
        (b"II*\0", "TIFF"),
        (b"MM\0*", "TIFF"),
        (b"<", "SVG"),
    ];
    if let Some((_, name)) = others.iter().find(|(start, _)| data.starts_with(start)) {
        let message = format!("a new RTF picture is PNG or JPEG; convert this {name} image first");
        return Err(refuse(Code::UnsupportedProperty, key(9), message.into()));
    }
    let pixels = litchi_imgconv::frame::dimensions(data)
        .filter(|_| litchi_imgconv::frame::complete(data))
        .ok_or_else(|| {
            let message = "the PNG or JPEG image of a new RTF picture is damaged";
            refuse(Code::InvalidValue, key(9), message.into())
        })?;
    if patch
        .alt
        .as_ref()
        .is_some_and(|s| s.trim() != s || s.chars().any(char::is_control))
    {
        return Err(unsupported(
            key(3),
            "RTF alt text cannot contain controls or outer spaces",
        ));
    }
    bound(LimitKind::StagedBytes, charge(&patch), limit)?;
    litchi_rtf::edit::InlineObject::picture(patch, pixels).map_err(|e| picture_error(e, props))
}

fn charge(patch: &PicturePatch) -> usize {
    size_of::<PicturePatch>()
        .saturating_add(patch.alt.as_ref().map_or(0, String::len))
        .saturating_add(patch.data.as_ref().map_or(0, Vec::len).saturating_mul(2))
}

fn publish(
    file: &Rtf,
    updates: &[(usize, PicturePatch)],
    commands: &[usize],
    props: Option<&Props<'_>>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let native = native_edit(file, limits)?
        .commit_pictures(updates)
        .map_err(|e| match props {
            Some(props) => picture_error(e, props),
            None => super::update::error(e, commands),
        })?;
    publish_format(file, native, limits)
}

pub(super) fn set(
    file: &Rtf,
    indices: &[usize],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    bound(
        LimitKind::Operations,
        indices.len(),
        limits.max_operations(),
    )?;
    let patch = parse(props, limits.max_staged_bytes())?;
    bound(
        LimitKind::StagedBytes,
        charge(&patch).saturating_mul(indices.len()),
        limits.max_staged_bytes(),
    )?;
    let updates: Vec<_> = indices
        .iter()
        .copied()
        .zip(std::iter::repeat_n(patch, indices.len()))
        .collect();
    publish(file, &updates, &[], Some(props), limits)
}

/// Picture edits never renumber paragraphs or pictures. Index the original
/// anchors once, flushing before a second command touches the same picture.
pub(super) struct Batch {
    pub(super) first: usize,
    starts: Vec<usize>,
    indices: Vec<usize>,
    seen: Vec<bool>,
    bytes: usize,
    updates: Vec<(usize, PicturePatch)>,
    commands: Vec<usize>,
}

impl Batch {
    pub(super) fn new(file: &Rtf, first: usize) -> Self {
        let package = &file.0.package;
        let mut pictures = package.inline_pictures_from(0, 0).peekable();
        let mut indices = Vec::new();
        let mut starts = vec![0];
        for p in package.body().paragraphs() {
            let anchors = super::super::stories::anchor_range(p);
            while let Some((index, _)) = pictures.next_if(|(_, pos)| anchors.contains(pos)) {
                indices.push(index);
            }
            starts.push(indices.len());
        }
        Self {
            first,
            starts,
            seen: vec![false; indices.len()],
            indices,
            bytes: 0,
            updates: Vec::new(),
            commands: Vec::new(),
        }
    }

    pub(super) fn push(
        &mut self,
        command: usize,
        file: &Rtf,
        (paragraph, ordinal): (usize, usize),
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<bool>> {
        let Some(&start) = self.starts.get(paragraph) else {
            return Ok(None);
        };
        let i = start.saturating_add(ordinal);
        if self.starts.get(paragraph + 1).is_none_or(|end| i >= *end)
            || self.seen[i]
            || self.updates.len() >= limits.max_expanded_targets()
        {
            return Ok(None);
        }
        let index = self.indices[i];
        let patch = parse(props, limits.max_staged_bytes())?;
        let bytes = self.bytes.saturating_add(charge(&patch));
        bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
        let changed = patch
            .check(&file.0.package.pictures()[index])
            .map_err(|e| picture_error(e, props))?;
        self.commands.push(command);
        self.seen[i] = true;
        self.bytes = bytes;
        self.updates.push((index, patch));
        Ok(Some(changed))
    }

    pub(super) fn commit(self, file: &Rtf, limits: &SemanticLimits) -> Result<(Rtf, Commit)> {
        let commit = publish(file, &self.updates, &self.commands, None, limits)?;
        Ok((commit.after.clone(), commit))
    }
}
