//! Inline pictures in paragraphs of the body, cells, headers and notes.

use super::super::edit::{story_text, unsupported_property};
use super::super::node::Item;
use super::super::{Doc, Nav, Node, WriteCommit, objects, spec};
use super::{
    Code, Error, FileFormat, Kind, LengthSpec, LimitKind, NewNode, Path, Props, Result,
    SemanticLimits, invalid, limit, text, twips,
};
use crate::path::PathArg;
use litchi_doc::writer::Picture;

static ALIASES: [(&str, usize); 5] = [
    ("w", 0),
    ("h", 1),
    ("altText", 2),
    ("description", 2),
    ("path", 6),
];

fn percent(raw: &str, signed: bool) -> Option<i32> {
    let raw = raw.trim();
    let mut value = raw.to_owned();
    if !value.ends_with('%') {
        value.push('%');
    }
    let (low, high) = if signed {
        (i32::MIN, i32::MAX)
    } else {
        (0, 100_000)
    };
    let n = litchi_drawingml::lexical::percentage_in(&value, low, high).ok()?;
    i32::try_from((i64::from(n) * 65_536 + i64::from(n.signum()) * 50_000) / 100_000).ok()
}

// Never enlarge a smaller bitmap. An auxiliary story can use several
// page layouts, so leave its size alone when the section is ambiguous.
fn fit(parent: &Node<'_>, at: u32, w: u32, h: u32) -> Option<(u32, u32)> {
    let sections = parent.doc.parsed().sections();
    let section = match sections {
        [only] => only,
        _ => sections.get(sections.partition_point(|s| s.end_cp <= at))?,
    };
    let page = section.page;
    let m = page.margins;
    let x = page
        .width_twips
        .checked_sub(m.left_twips)?
        .checked_sub(m.right_twips)?
        .checked_sub(m.gutter_twips)?;
    let y = page
        .height_twips
        .checked_sub(m.top.distance_twips())?
        .checked_sub(m.bottom.distance_twips())?;
    let (x, y) = (u32::from(x).min(32767), u32::from(y).min(32767));
    let x = if let Item::CellParagraph(cell, _, Some(width)) = parent.item() {
        let padding = |value: Option<i16>| i32::from(value.unwrap_or(0).max(0));
        let available = width - padding(cell.padding_left()) - padding(cell.padding_right());
        x.min(u32::try_from(available).ok()?)
    } else {
        x
    };
    if x == 0 || y == 0 {
        return None;
    }
    if w <= x && h <= y {
        return Some((w, h));
    }
    let (w, h) = (u64::from(w), u64::from(h));
    Some(if u64::from(x) * h <= u64::from(y) * w {
        (x, ((u64::from(x) * h + w / 2) / w).max(1) as u32)
    } else {
        (((u64::from(y) * w + h / 2) / h).max(1) as u32, y)
    })
}

/// The decode budget applies to the source, even when the caller
/// requests a smaller display size. JPEG stays encoded.
fn source_error(data: &[u8], key: &str) -> Error {
    let limits = litchi_imgconv::Limits::default();
    let pixels = litchi_imgconv::frame::dimensions(data).or_else(|| {
        // The DOC bitmap reader returns the 96 dpi size in twips.
        Picture::bitmap_dimensions(data)
            .ok()
            .map(|(w, h)| [w / 15, h / 15])
    });
    if !data.starts_with(b"\xff\xd8")
        && pixels.is_some_and(|[w, h]| {
            w > limits.max_width
                || h > limits.max_height
                || u64::from(w) * u64::from(h) > limits.max_pixels
        })
    {
        return Error::new(Code::LimitExceeded,format!(
            "reduce the source picture to at most {} by {} pixels and {} pixels total before insertion",
            limits.max_width, limits.max_height, limits.max_pixels,
        )).with_format(FileFormat::Doc).with_property_wire(key.to_owned());
    }
    if data.starts_with(b"BM") {
        return invalid(
            "supply a complete BMP with pixels after the declared palette and bottom-up rows for RLE compression, or convert it to PNG",
            key,
        );
    }
    invalid("supply a complete PNG, JPEG, GIF, BMP or TIFF picture", key)
}

fn parse<'a>(
    parent: &Node<'_>,
    at: u32,
    props: &'a Props<'_>,
    maximum: usize,
) -> Result<(Picture, &'a str, [i32; 4])> {
    let mut extent = [None; 2];
    let mut size_key = None;
    let mut alt = "";
    let mut crop = [0; 4];
    let mut src = None;
    let mut seen = 0u16;
    for (key, value) in props.iter() {
        let key = key.as_str();
        let index = spec::PICTURE_PROPS
            .iter()
            .position(|p| p.access.add && p.name.eq_ignore_ascii_case(key))
            .or_else(|| {
                ALIASES
                    .iter()
                    .find(|(name, _)| name.eq_ignore_ascii_case(key))
                    .map(|a| a.1)
            })
            .ok_or_else(|| {
                unsupported_property(
                    key,
                    "a DOC inline picture takes src, width, height, alt and crop",
                )
            })?;
        let bad = || {
            invalid(
                match index {
                    2 => "DOC picture alt text cannot contain a NUL character",
                    8 => {
                        "use one crop percentage from 0 to 100 or four percentages in left,top,right,bottom order"
                    },
                    _ => "use a crop percentage from 0 to 100",
                },
                key,
            )
        };
        let mask = if index == 8 { 15 << 9 } else { 1 << index };
        let mut scratch = crate::props::CoerceScratch::new();
        let edge = if index >= 8 {
            match value.coerce(crate::value::ValueType::Text, &mut scratch) {
                Ok(Some(crate::value::Scalar::Text(s))) => s,
                _ => return Err(bad()),
            }
        } else {
            ""
        };
        match index {
            0 | 1 => {
                let n = twips(value, LengthSpec::EXTENT, key).map_err(|_| {
                    invalid(
                        "use a picture length such as 36pt, 2cm or 1in, or an integer in EMUs",
                        key,
                    )
                })?;
                if !(1..=32767).contains(&n) {
                    return Err(invalid("DOC picture lengths must be 1 to 32767 twips", key));
                }
                extent[index] = Some(n as u32);
                size_key = Some(key);
            },
            2 => {
                alt = if value.is_null() {
                    ""
                } else {
                    text(value, key)?
                };
                if alt.encode_utf16().count() > 32767 {
                    return Err(unsupported_property(
                        key,
                        "shorten the DOC picture description to 32767 UTF-16 units",
                    ));
                }
                if alt.contains('\0') {
                    return Err(bad());
                }
            },
            6 => src = Some((key, text(value, key)?)),
            8 => {
                let raw = edge;
                if raw.contains(',') {
                    let mut parts = raw.split(',');
                    for edge in &mut crop {
                        *edge = percent(parts.next().ok_or_else(bad)?, true).ok_or_else(bad)?;
                    }
                    if parts.next().is_some() {
                        return Err(bad());
                    }
                } else {
                    crop.fill(percent(raw, false).ok_or_else(bad)?);
                }
            },
            _ => crop[index - 9] = percent(edge, false).ok_or_else(bad)?,
        }
        if seen & mask != 0 {
            return Err(unsupported_property(key, "conflicting picture properties"));
        }
        seen |= mask;
        if crop[0].saturating_add(crop[2]) >= 65536 || crop[1].saturating_add(crop[3]) >= 65536 {
            return Err(unsupported_property(
                key,
                "leave some of the picture visible on each axis",
            ));
        }
    }
    let (name, src) = src.ok_or_else(|| {
        Error::new(Code::MissingProperty, "a DOC picture needs src")
            .with_format(FileFormat::Doc)
            .with_property_wire("src")
    })?;
    let data = objects::source(src, maximum).map_err(|e| e.with_property_wire(name.to_owned()))?;
    let data = match litchi_imgconv::frame::office_bitmap(&data, maximum)
        .ok_or_else(|| source_error(&data, name))?
    {
        std::borrow::Cow::Borrowed(_) => data,
        std::borrow::Cow::Owned(encoded) => encoded,
    };
    let size_error = || {
        invalid(
            "DOC picture dimensions must fit 1 to 32767 twips. Supply a smaller width or height, or set both dimensions",
            size_key.unwrap_or(name),
        )
    };
    let picture = if size_key.is_none() {
        let (w, h) = Picture::bitmap_dimensions(&data).map_err(|_| source_error(&data, name))?;
        let (w, h) = fit(parent, at, w, h).unwrap_or((w, h));
        Picture::from_parts(data, w, h).map_err(|_| size_error())?
    } else {
        Picture::sized(data, extent).map_err(|_| size_error())?
    };
    limit(
        LimitKind::StagedBytes,
        picture
            .data()
            .len()
            .saturating_add(alt.len().saturating_mul(2)),
        maximum,
    )?;
    Ok((picture, alt, crop))
}

impl Doc {
    pub(super) fn add_picture(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Path<'static>)> {
        if parent.element_kind() != Kind::Paragraph {
            return Err(super::unsupported("add a DOC picture to a paragraph"));
        }
        limit(LimitKind::Operations, 1, limits.max_operations())?;
        let at = story_text::run_place(self, parent, node.placement())?;
        let (picture, alt, crop) = parse(parent, at, node.props(), limits.max_staged_bytes())?;
        let mut edit = self.native_edit(limits)?;
        edit.insert_inline_picture(at, &picture, alt, crop).map_err(|err| {
            use litchi_doc::body_text::{Error as Body, Refusal};
            match err {
                litchi_doc::package::edit::Error::Body(Body::Refused(Refusal::ComplexField)) =>
                    super::unsupported("place the DOC picture before or after the field, outside its instruction and result"),
                _ => err.into(),
            }
        })?;
        let commit = self.publish(edit, 1, limits)?;
        let path = Path::from_steps(
            parent
                .path()
                .steps()
                .iter()
                .map(|step| step.to_step().into_owned()),
        );
        let saved = crate::path::resolve::get(&Nav::new(&commit.after), &PathArg::from(path))?;
        let index = saved
            .native_paragraph()?
            .map(|p| objects::pictures(&saved, p))
            .transpose()?
            .and_then(|v| {
                v.iter()
                    .position(|n| matches!(n.item(), Item::Picture(p) if p.cp == at))
            })
            .ok_or_else(|| Error::new(Code::InternalError, "the new DOC picture is missing"))?;
        Ok((commit, story_text::child_path(parent, "picture", index)))
    }
}
