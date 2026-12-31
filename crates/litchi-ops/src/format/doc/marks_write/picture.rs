//! Inline pictures in paragraphs of the body, cells, headers and notes.

use super::super::edit::{story_text, unsupported_property};
use super::super::node::Item;
use super::super::{Doc, Nav, Node, WriteCommit, objects, spec};
use super::{
    Code, Error, FileFormat, Kind, LengthSpec, LimitKind, NewNode, Path, Props, Result,
    SemanticLimits, invalid, limit, text, twips,
};
use crate::Placement;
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

struct Changes<'a> {
    extent: [Option<u32>; 2],
    size_key: Option<&'a str>,
    alt: Option<&'a str>,
    crop: [i32; 4],
    src: Option<(&'a str, &'a str)>,
}

fn parse<'a>(props: &'a Props<'_>, mut crop: [i32; 4], floating: bool) -> Result<Changes<'a>> {
    let mut extent = [None; 2];
    let mut size_key = None;
    let mut alt = None;
    let mut crop_keys = [None; 2];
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
                let description = if value.is_null() {
                    ""
                } else {
                    text(value, key)?
                };
                alt = Some(description);
                if description.encode_utf16().count() > 32767 {
                    return Err(unsupported_property(
                        key,
                        "shorten the DOC picture description to 32767 UTF-16 units",
                    ));
                }
                if description.contains('\0') {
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
        if floating && !matches!(index, 2 | 6) {
            return Err(unsupported_property(
                key,
                "a floating DOC picture supports alt and compatible bitmap replacement",
            ));
        }
        if index == 8 {
            crop_keys.fill(Some(key));
        } else if index > 8 {
            crop_keys[(index - 9) % 2] = Some(key);
        }
    }
    // Both edges can change together. Validate the final pair even when
    // the first key by itself would leave no image visible.
    for (axis, key) in crop_keys.into_iter().enumerate() {
        if let Some(key) = key
            && crop[axis].saturating_add(crop[axis + 2]) >= 65536
        {
            return Err(unsupported_property(
                key,
                "leave some of the picture visible on each axis",
            ));
        }
    }
    Ok(Changes {
        extent,
        size_key,
        alt,
        crop,
        src,
    })
}

fn bitmap(data: Vec<u8>, maximum: usize, name: &str) -> Result<Vec<u8>> {
    Ok(
        match litchi_imgconv::frame::office_bitmap(&data, maximum)
            .ok_or_else(|| source_error(&data, name))?
        {
            std::borrow::Cow::Borrowed(_) => data,
            std::borrow::Cow::Owned(encoded) => encoded,
        },
    )
}

fn insertion<'a>(
    parent: &Node<'_>,
    at: u32,
    props: &'a Props<'_>,
    maximum: usize,
) -> Result<(Picture, &'a str, [i32; 4])> {
    let Changes {
        extent,
        size_key,
        alt,
        crop,
        src,
    } = parse(props, [0; 4], false)?;
    let alt = alt.unwrap_or_default();
    let (name, src) = src.ok_or_else(|| {
        Error::new(Code::MissingProperty, "a DOC picture needs src")
            .with_format(FileFormat::Doc)
            .with_property_wire("src")
    })?;
    let data = objects::source(src, maximum).map_err(|e| e.with_property_wire(name.to_owned()))?;
    let data = bitmap(data, maximum, name)?;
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
        copy: Option<&objects::Picture>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Path<'static>)> {
        if parent.element_kind() != Kind::Paragraph {
            return Err(super::unsupported("add a DOC picture to a paragraph"));
        }
        limit(LimitKind::Operations, 1, limits.max_operations())?;
        let at = match node.placement() {
            Some(side @ (Placement::Before(path) | Placement::After(path)))
                if path
                    .path()
                    .steps()
                    .last()
                    .is_some_and(|step| step.name().eq_ignore_ascii_case("picture")) =>
            {
                let anchor = crate::path::resolve::get(&Nav::new(self), path)?;
                let Item::Picture(pic) = anchor.item() else {
                    return Err(super::unsupported("choose a picture of this paragraph"));
                };
                if !parent
                    .native_paragraph()?
                    .and_then(litchi_doc::Paragraph::content_cp_range)
                    .is_some_and(|range| range.start() <= pic.cp && pic.cp < range.end())
                {
                    return Err(super::unsupported("choose a picture of this paragraph"));
                }
                pic.cp + u32::from(matches!(side, Placement::After(_)))
            },
            _ => story_text::run_place(self, parent, node.placement())?,
        };
        let mut edit = self.native_edit(limits)?;
        if let Some(pic) = copy {
            transfer(&mut edit, pic, at, true)?;
            if !node.props().is_empty() {
                stage(self, &mut edit, at, pic, node.props(), limits)?;
            }
        } else {
            let (picture, alt, crop) =
                insertion(parent, at, node.props(), limits.max_staged_bytes())?;
            edit.insert_inline_picture(at, &picture, alt, crop)
                .map_err(placement_error)?;
        }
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

pub(super) fn set(
    doc: &Doc,
    pic: &objects::Picture,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let mut edit = doc.native_edit(limits)?;
    stage(doc, &mut edit, pic.cp, pic, props, limits)?;
    doc.publish(edit, props.len(), limits)
}

// A valid image that cannot replace this target is skippable in warning
// mode. Malformed payloads must still fail the whole command.
fn rejected_source(data: Vec<u8>, max: usize, name: &str, reason: &'static str) -> Error {
    if litchi_imgconv::frame::office_bitmap(&data, max).is_none() {
        let error = source_error(&data, name);
        if Picture::from_parts(data, 1, 1).is_err() {
            return error;
        }
    }
    unsupported_property(name, reason)
}

fn stage(
    doc: &Doc,
    edit: &mut litchi_doc::Edit<'_>,
    cp: u32,
    pic: &objects::Picture,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    let shape = pic.image.drawing_shape_id();
    let Changes {
        extent,
        alt,
        crop,
        src,
        ..
    } = parse(props, pic.crop, shape.is_some())?;
    let key = props.iter().next().map_or("", |(k, _)| k.as_str());
    let mut replacement = None;
    if let Some((name, src)) = src {
        let max = limits.max_staged_bytes();
        let raw = objects::source(src, max).map_err(|e| e.with_property_wire(name.to_owned()))?;
        if pic.prog_id.is_some() {
            // Even the same bytes are a cached field result. Only the
            // embedded object can authoritatively replace that preview.
            return Err(rejected_source(
                raw,
                max,
                name,
                "change the embedded DOC object instead of its preview",
            ));
        }
        if shape.is_some() {
            edit.replace_picture_payload(pic.cp, shape, &raw)
                .map_err(|err| match err {
                    litchi_doc::package::edit::Error::Body(
                        litchi_doc::body_text::Error::Refused(_),
                    ) => rejected_source(
                        raw,
                        max,
                        name,
                        "use an unshared floating DOC bitmap of the same format and byte length",
                    ),
                    _ => Error::from(err).with_property_wire(name.to_owned()),
                })?;
        } else {
            let reader = doc.reader()?;
            let current = reader.image_data(&pic.image).ok();
            let same =
                |data: &[u8]| current.as_ref().and_then(|file| file.data().ok()) == Some(data);
            if !same(&raw) {
                let data = if current.as_ref().is_some_and(|file| {
                    file.data().is_ok_and(|d| d.len() == raw.len())
                        && Picture::from_parts_as(raw.clone(), file.kind(), 1, 1).is_ok()
                }) {
                    raw
                } else {
                    bitmap(raw, max, name)?
                };
                let picture = Picture::from_parts(data, 1, 1)
                    .map_err(|_| invalid("supply a DOC bitmap", name))?;
                if !same(picture.data()) {
                    replacement = Some(picture);
                }
            }
        }
    }
    let extent = std::array::from_fn(|i| {
        extent[i]
            .filter(|&n| pic.extent.map(|(x, y)| [x, y][i]) != Some(n as i32))
            .map(|n| n as u16)
    });
    let alt = alt.filter(|s| *s != pic.alt.as_deref().unwrap_or_default());
    let crop = (crop != pic.crop).then_some(crop);
    if extent != [None; 2] || alt.is_some() || crop.is_some() || replacement.is_some() {
        edit.update_picture(cp, shape, extent, alt, crop, replacement.as_ref())
            .map_err(|err| match err {
                litchi_doc::package::edit::Error::Body(litchi_doc::body_text::Error::Refused(
                    _,
                )) => unsupported_property(
                    key,
                    "select a DOC picture with its own marker outside a group or embedded object",
                ),
                _ => Error::from(err).with_property_wire(key.to_owned()),
            })?;
    }
    Ok(())
}

fn transfer(
    edit: &mut litchi_doc::Edit<'_>,
    pic: &objects::Picture,
    at: u32,
    copy: bool,
) -> Result<()> {
    if pic.image.drawing_shape_id().is_some() {
        return Err(super::unsupported(
            "move or copy a floating DOC picture with its paragraph",
        ));
    }
    edit.place_inline_picture(pic.cp, at, copy)
        .map_err(placement_error)
}

pub(super) fn placement_error(err: litchi_doc::package::edit::Error) -> Error {
    use litchi_doc::body_text::{Error as Body, Refusal};
    match err {
        litchi_doc::package::edit::Error::Body(Body::Refused(Refusal::ComplexField)) => {
            super::unsupported(
                "place the DOC picture before or after the field, outside its instruction and result",
            )
        },
        litchi_doc::package::edit::Error::Body(Body::Refused(
            Refusal::DrawingDependency { .. } | Refusal::AnchoredContent,
        )) => super::unsupported(
            "select an independent DOC picture outside a field, drawing group or anchored range",
        ),
        _ => err.into(),
    }
}

pub(in crate::format::doc) fn move_picture(
    node: &Node<'_>,
    pic: &objects::Picture,
    placement: &Placement<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let doc = node.doc;
    let nav = Nav::new(doc);
    let at = match placement {
        Placement::Before(path) | Placement::After(path) => {
            let sibling = crate::path::resolve::get(&nav, path)?;
            let after = matches!(placement, Placement::After(_));
            if let Item::Picture(other) = sibling.item() {
                other.cp + u32::from(after)
            } else if let Some(range) = sibling.run().and_then(litchi_doc::Run::cp_range) {
                if after { range.end() } else { range.start() }
            } else {
                return Err(super::unsupported(
                    "place the DOC picture beside a run or picture",
                ));
            }
        },
        _ => {
            let parent = match placement {
                Placement::Into(path, _) => crate::path::resolve::get(&nav, path)?,
                _ => {
                    let path = node.path();
                    let steps = path.steps();
                    let parent = Path::from_steps(
                        steps[..steps.len() - 1]
                            .iter()
                            .map(|step| step.to_step().into_owned()),
                    );
                    crate::path::resolve::get(&nav, &PathArg::from(parent))?
                },
            };
            if parent.element_kind() != Kind::Paragraph {
                return Err(super::unsupported("move a DOC picture into a paragraph"));
            }
            match placement {
                Placement::Into(_, Some(index)) | Placement::Position(index) => {
                    let p = parent
                        .native_paragraph()?
                        .ok_or_else(|| super::unsupported("missing DOC paragraph"))?;
                    let mut pictures = objects::pictures(&parent, p)?;
                    pictures.retain(|n| matches!(n.item(),Item::Picture(p) if p.cp!=pic.cp));
                    if index.get() > pictures.len() {
                        return Err(Error::new(
                            Code::OutOfRange,
                            "DOC picture index exceeds the paragraph's picture count",
                        ));
                    }
                    match pictures.get(index.get()).map(Node::item) {
                        Some(Item::Picture(p)) => p.cp,
                        _ => story_text::run_place(doc, &parent, None)?,
                    }
                },
                Placement::Start => story_text::run_place(doc, &parent, Some(placement))?,
                _ => story_text::run_place(doc, &parent, None)?,
            }
        },
    };
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = doc.native_edit(limits)?;
    transfer(&mut edit, pic, at, false)?;
    doc.publish(edit, 1, limits)
}
