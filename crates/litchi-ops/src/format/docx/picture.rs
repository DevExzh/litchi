//! Inline and floating pictures, including placement and crop.
//!
//! `add(<paragraph>, picture, {src, width, height, alt, name})` reads the
//! image from a base64 `data:` URI or a local file path, bounded by the
//! default staged-byte limit, and stages it through the leaf
//! `insert_picture_at`: a media part, its relationship and a run holding
//! the drawing, in one commit.
//!
//! `set` writes `width`, `height` (the drawing's and the
//! shape's extent; one side keeps the other), `alt`, `name` and `src` (a
//! new image part the picture then names) through the leaf
//! `set_picture_at`; `remove` drops the drawing, and its run when the run
//! holds nothing else, through `remove_picture_at`.

use litchi_core::{FileFormat, Position};
use litchi_docx::document::{ElementPath, NewPicture, PictureChange};
use litchi_docx::drawing::{AxisPosition, FloatingPosition};

use super::element::{element_path, refusal};
use super::node::{Node, Value};
use super::setters::Setter;
use super::spec::Kind;
use super::write::{Commit, WorkEdit};
use super::{Docx, DocxEditor};
use crate::error::{Code, Error, Result};
use crate::props::Props;
use crate::registry::{Access, Operation};
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;

fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message)
        .with_format(FileFormat::Docx)
        .with_property_wire("src")
}

fn bound(observed: usize, maximum: usize) -> Result<()> {
    if observed > maximum {
        return Err(crate::transaction::Error::Limit {
            kind: LimitKind::StagedBytes,
            observed,
            maximum,
        }
        .into());
    }
    Ok(())
}

/// Read a picture source: a base64 `data:` URI or a local file path.
pub(super) fn read_source(src: &str, maximum: usize) -> Result<Vec<u8>> {
    if let Some(rest) = src.strip_prefix("data:") {
        let (header, payload) = rest.split_once(',').ok_or_else(|| {
            error(
                Code::InvalidValue,
                "a data URI needs a comma before its payload",
            )
        })?;
        if !header.ends_with(";base64") {
            return Err(error(
                Code::UnsupportedCapability,
                "only base64 data URIs are accepted",
            ));
        }
        // Base64 expands by 4/3; refuse before decoding.
        bound(payload.len() / 4 * 3, maximum)?;
        use base64::Engine as _;
        return base64::engine::general_purpose::STANDARD
            .decode(payload.trim())
            .map_err(|_| error(Code::InvalidValue, "the data URI payload is not base64"));
    }
    crate::format::picture_bytes(src, maximum, |size| bound(size, maximum))
}

#[derive(Default)]
struct PictureProps {
    src: Option<String>,
    width: Option<i64>,
    height: Option<i64>,
    alt: Option<String>,
    name: Option<String>,
    crop: [Option<i32>; 4],
    floating: Option<FloatingPosition>,
}

pub(super) fn crop_percent(raw: &str) -> Result<i32> {
    crop_value(raw, 0, 100_000).map_err(|_| {
        Error::new(
            Code::InvalidValue,
            "a crop percentage must be between 0 and 100",
        )
    })
}

fn crop_value(raw: &str, min: i32, max: i32) -> Result<i32> {
    let value = raw.trim();
    let percent;
    let value = if value.ends_with('%') {
        value
    } else {
        percent = format!("{value}%");
        &percent
    };
    litchi_drawingml::lexical::percentage_in(value, min, max)
        .map_err(|_| Error::new(Code::InvalidValue, "invalid crop percentage"))
}

fn aggregate_edge(raw: &str) -> Result<i32> {
    crop_value(raw, i32::MIN, i32::MAX)
}

fn prepare(props: &Props<'_>, operation: Operation) -> Result<PictureProps> {
    let mut p = PictureProps::default();
    let mut anchor = false;
    let mut aggregate = false;
    for (key, value) in props.iter() {
        let (_, entry) = super::spec::PICTURE_REGISTRY
            .resolve(key.as_str())
            .map_err(|error| error.with_property_wire(key.as_str().to_owned()))?;
        if value.is_null() && matches!(entry.access, Access::SetAndAdd(Setter::PictureAlt)) {
            continue;
        }
        entry
            .prepare(operation, value, |setter, value| {
                let invalid = || Error::new(Code::InvalidValue, "invalid picture property value");
                match (setter, value.ok_or_else(invalid)?) {
                    (Setter::PictureSrc, Scalar::Text(s)) => p.src = Some(s.to_owned()),
                    (Setter::PictureWidth, Scalar::Length(n)) => p.width = Some(n.emu()),
                    (Setter::PictureHeight, Scalar::Length(n)) => p.height = Some(n.emu()),
                    (Setter::PictureAlt, Scalar::Text(s)) => p.alt = Some(s.to_owned()),
                    (Setter::PictureName, Scalar::Text(s)) => p.name = Some(s.to_owned()),
                    (Setter::PictureAnchor, Scalar::Bool(v)) => anchor = v,
                    (Setter::PictureBehind, Scalar::Bool(v)) => {
                        p.floating.get_or_insert_default().behind_text = Some(v)
                    },
                    (Setter::PictureStack, Scalar::Int(v)) => {
                        p.floating.get_or_insert_default().relative_height =
                            Some(u32::try_from(v).map_err(|_| invalid())?)
                    },
                    (Setter::PictureWrap, Scalar::Text(s)) => {
                        let mode = ["none", "square", "topAndBottom", "tight", "through"]
                            .into_iter()
                            .find(|v| v.eq_ignore_ascii_case(s))
                            .ok_or_else(invalid)?;
                        p.floating.get_or_insert_default().wrap = Some(mode);
                    },
                    (Setter::PictureOffset(horizontal), Scalar::Length(n)) => {
                        p.axis(horizontal).offset = Some(n.emu())
                    },
                    (Setter::PictureRelative(horizontal), Scalar::Text(s)) => {
                        p.axis(horizontal).relative = Some(s.to_owned())
                    },
                    (Setter::PictureAlign(horizontal), Scalar::Text(s)) => {
                        p.axis(horizontal).alignment = Some(s.to_owned())
                    },
                    (Setter::PictureCrop(side), Scalar::Text(s)) => {
                        if aggregate || (side.is_none() && p.crop.iter().any(Option::is_some)) {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "use crop or individual crop edges separately",
                            ));
                        }
                        if let Some(i) = side {
                            p.crop[usize::from(i)] = Some(crop_percent(s)?);
                        } else {
                            aggregate = true;
                            if s.contains(',') {
                                let mut parts = s.split(',');
                                for edge in &mut p.crop {
                                    *edge =
                                        Some(aggregate_edge(parts.next().ok_or_else(invalid)?)?);
                                }
                                if parts.next().is_some() {
                                    return Err(invalid());
                                }
                            } else {
                                p.crop = [Some(crop_percent(s)?); 4];
                            }
                        }
                    },
                    _ => return Err(invalid()),
                }
                Ok(())
            })
            .map_err(|error| {
                error
                    .with_property_wire(key.as_str().to_owned())
                    .with_format(FileFormat::Docx)
            })?;
    }
    if let Some(position) = &p.floating {
        for (axis, key) in [
            (&position.horizontal, "hPosition"),
            (&position.vertical, "vPosition"),
        ] {
            if axis.offset.is_some() && axis.alignment.is_some() {
                return Err(Error::new(
                    Code::InvalidValue,
                    "picture alignment and offset are mutually exclusive on the same axis",
                )
                .with_format(FileFormat::Docx)
                .with_property_wire(key));
            }
        }
    }
    if anchor {
        p.floating.get_or_insert_default();
    } else if matches!(operation, Operation::Add) && p.floating.is_some() {
        return Err(anchor_required());
    }
    Ok(p)
}

fn anchor_required() -> Error {
    Error::new(
        Code::InvalidValue,
        "picture placement requires a floating picture (anchor=true)",
    )
    .with_property_wire("anchor")
    .with_format(FileFormat::Docx)
}

impl PictureProps {
    fn axis(&mut self, horizontal: bool) -> &mut AxisPosition {
        let pos = self.floating.get_or_insert_default();
        if horizontal {
            &mut pos.horizontal
        } else {
            &mut pos.vertical
        }
    }
}

fn image(src: &str) -> Result<Vec<u8>> {
    let data = read_source(src, SemanticLimits::default().max_staged_bytes())?;
    if litchi_docx::ImageFormat::detect_from_bytes(&data).is_none() {
        return Err(error(
            Code::InvalidValue,
            "the picture source is not a recognized image",
        ));
    }
    Ok(data)
}

/// A new picture from its add properties.
pub(super) fn new_picture(props: &Props<'_>) -> Result<NewPicture> {
    let p = prepare(props, Operation::Add)?;
    let src = p.src.ok_or_else(|| {
        error(
            Code::MissingProperty,
            "a new DOCX picture needs its image source",
        )
    })?;
    let mut picture = NewPicture::new(image(&src)?)
        .with_size(p.width, p.height)
        .with_crop(p.crop);
    if let Some(alt) = p.alt {
        picture = picture.with_description(alt);
    }
    if let Some(name) = p.name {
        picture = picture.with_name(name);
    }
    if let Some(pos) = p.floating {
        picture = picture.with_floating_position(pos);
    }
    Ok(picture)
}

/// The paragraph path and picture position of a picture node.
fn picture_target(docx: &Docx, node: &Node<'_>) -> Result<(ElementPath, Position)> {
    let paragraph = super::nested::parent_node(docx, node)?;
    let ordinal = node
        .address
        .steps()
        .last()
        .map(|step| Position::new(step.ordinal as usize))
        .ok_or_else(|| error(Code::InternalError, "the picture node has no address"))?;
    Ok((element_path(&paragraph)?, ordinal))
}

impl Docx {
    /// A `set` whose targets are pictures; `Err` hands the
    /// editor back for other targets.
    pub(super) fn try_set_picture(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
    ) -> Result<std::result::Result<Commit, DocxEditor>> {
        if nodes.is_empty() || nodes.iter().any(|node| node.kind != Kind::Picture) {
            return Ok(Err(editor));
        }
        let p = prepare(props, Operation::Set)?;
        let mut change = PictureChange::new().with_crop(p.crop);
        if let Some(alt) = p.alt {
            change = change.with_description(alt);
        }
        if let Some(name) = p.name {
            change = change.with_name(name);
        }
        if let Some(pos) = p.floating {
            if nodes.iter().any(|node| matches!(&node.value,Value::Picture(pic) if pic.floating_position().is_none())) {
                return Err(anchor_required());
            }
            change = change.with_floating_position(pos);
        }
        if let Some(src) = p.src {
            change = change.with_image(image(&src)?);
        }
        let mut targets = Vec::with_capacity(nodes.len());
        for node in nodes {
            let Value::Picture(picture) = &node.value else {
                return Err(error(
                    Code::InternalError,
                    "the picture node holds no picture",
                ));
            };
            let (paragraph, ordinal) = picture_target(self, node)?;
            let mut change = change.clone();
            if p.width.is_some() || p.height.is_some() {
                change = change.with_size(
                    p.width.unwrap_or(picture.width_emu()),
                    p.height.unwrap_or(picture.height_emu()),
                );
            }
            targets.push((paragraph, ordinal, change));
        }
        self.owner().check_source()?;
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(refusal("pictures need the owning package editor"));
        };
        for (paragraph, ordinal, change) in &targets {
            if !change.is_empty() {
                eager
                    .set_picture_at(paragraph, *ordinal, change)
                    .map_err(Error::from)?;
            }
        }
        edit.commit(self).map(Ok)
    }

    /// Remove pictures selected by their paths.
    pub(super) fn remove_pictures(&self, editor: DocxEditor, nodes: &[Node<'_>]) -> Result<Commit> {
        let mut targets = Vec::with_capacity(nodes.len());
        for node in nodes {
            targets.push(picture_target(self, node)?);
        }
        // Later pictures first, so earlier positions stay valid.
        targets.sort_by(|left, right| {
            super::nested::order_key(&right.0)
                .cmp(&super::nested::order_key(&left.0))
                .then(right.1.cmp(&left.1))
        });
        targets.dedup();
        self.owner().check_source()?;
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(refusal("pictures need the owning package editor"));
        };
        for (paragraph, ordinal) in &targets {
            eager
                .remove_picture_at(paragraph, *ordinal)
                .map_err(Error::from)?;
        }
        edit.commit(self)
    }
}
