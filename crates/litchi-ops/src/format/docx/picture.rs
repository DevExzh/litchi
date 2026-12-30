//! Inline and floating pictures, including placement and crop.
//!
//! `add(<paragraph>, picture, {src, width, height, alt, name})` reads the
//! image from a base64 `data:` URI or a local file path, bounded by the
//! default staged-byte limit, and stages it through the leaf
//! `insert_picture_at`: a media part, its relationship and a run holding
//! the drawing, in one commit.
//!
//! An SVG `src` is stored with a raster image for readers without SVG
//! support: `fallback`, or a transparent pixel.
//!
//! `set` writes `width`, `height` (the drawing's and the
//! shape's extent; one side keeps the other), `alt`, `name` and `src` (a
//! new image part the picture then names) through the leaf
//! `set_picture_at`; `remove` drops the drawing, and its run when the run
//! holds nothing else, through `remove_picture_at`.

use litchi_core::{FileFormat, Position};
use litchi_docx::document::{ElementPath, HyperlinkTarget, NewPicture, PictureChange};
use litchi_docx::drawing::{AxisPosition, FloatingPosition};
use litchi_docx::image::Story;

use super::element::{StoryKey, element_path, refusal};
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
    decorative: Option<bool>,
    link: Option<HyperlinkTarget>,
    effect_extent: Option<[i64; 4]>,
    /// The key as the caller spelled it, and the source.
    fallback: Option<(String, String)>,
}

/// The target of a picture's click link: an address, or `#` and a bookmark
/// name.
fn link_target(raw: &str) -> Result<HyperlinkTarget> {
    let invalid = |message| Err(Error::new(Code::InvalidValue, message));
    if raw.chars().any(char::is_control) {
        return invalid("a picture link cannot contain control characters");
    }
    let value = raw.trim();
    if let Some(bookmark) = value.strip_prefix('#') {
        if bookmark.is_empty() {
            return invalid("a picture link to a bookmark needs its name after `#`");
        }
        return Ok(HyperlinkTarget::Anchor(bookmark.to_owned()));
    }
    if value.is_empty() {
        return invalid("a picture link needs an address, or `#` and a bookmark name");
    }
    // Schemes that run or carry content instead of naming a place.
    let scheme = value.split_once(':').map_or("", |(scheme, _)| scheme);
    if ["javascript", "vbscript", "data"]
        .iter()
        .any(|unsafe_scheme| scheme.eq_ignore_ascii_case(unsafe_scheme))
    {
        return invalid("the link scheme is not allowed");
    }
    Ok(HyperlinkTarget::Url(value.to_owned()))
}

/// The four edges of `effectExtent`: `left,top,right,bottom` in EMUs.
fn effect_extent(raw: &str) -> Result<[i64; 4]> {
    let mut edges = [0; 4];
    let mut parts = raw.split(',');
    for edge in &mut edges {
        // The range of a DrawingML coordinate (ECMA-376 §20.1.10.16).
        *edge = parts
            .next()
            .and_then(|part| part.trim().parse().ok())
            .filter(|edge| (-27_273_042_329_600..=27_273_042_316_900).contains(edge))
            .ok_or_else(effect_extent_error)?;
    }
    if parts.next().is_some() {
        return Err(effect_extent_error());
    }
    Ok(edges)
}

fn effect_extent_error() -> Error {
    Error::new(
        Code::InvalidValue,
        "an effect extent is four whole numbers of EMUs: left,top,right,bottom",
    )
}

/// The target of the click link of `picture`, resolved through the part that
/// holds `node`.
pub(super) fn link(
    node: &Node<'_>,
    picture: &litchi_docx::image::InlineImage,
) -> Result<Option<String>> {
    let Some(id) = picture.hyperlink_relationship_id() else {
        return Ok(None);
    };
    let key = story_of(node)?;
    let story = story(key.as_ref());
    super::parts::source_or(
        node.docx,
        |package| package.relationship_target(story, id),
        |package| package.relationship_target(story, id),
    )
}

/// The story that holds `node`, or `None` for the main one.
pub(super) fn story_of(node: &Node<'_>) -> Result<Option<StoryKey>> {
    let key = node
        .address
        .steps()
        .iter()
        .find(|step| {
            matches!(
                step.kind,
                Kind::Header | Kind::Footer | Kind::Footnote | Kind::Endnote
            )
        })
        .map(|step| super::parts::story_of(node.docx, step.kind, step.ordinal as usize))
        .transpose()?
        .map(|(key, _)| key);
    Ok(key)
}

/// The part whose relationships the story `key` uses.
pub(super) fn story(key: Option<&StoryKey>) -> Story<'_> {
    match key {
        None => Story::Main,
        Some(StoryKey::Part(name)) => Story::Part(name),
        Some(StoryKey::Note(litchi_docx::document::NoteKind::Endnote, _)) => Story::Endnotes,
        Some(StoryKey::Note(..)) => Story::Footnotes,
    }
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
                    (Setter::PictureSrc, Scalar::Text(s)) => {
                        if p.src.replace(s.to_owned()).is_some() {
                            return Err(Error::new(
                                Code::InvalidArgument,
                                "a picture source was assigned more than once",
                            ));
                        }
                    },
                    (Setter::PictureWidth, Scalar::Length(n)) => p.width = Some(n.emu()),
                    (Setter::PictureHeight, Scalar::Length(n)) => p.height = Some(n.emu()),
                    (Setter::PictureAlt, Scalar::Text(s)) => p.alt = Some(s.to_owned()),
                    (Setter::PictureName, Scalar::Text(s)) => p.name = Some(s.to_owned()),
                    (Setter::PictureAnchor, Scalar::Bool(v)) => anchor = v,
                    (Setter::PictureDecorative, Scalar::Bool(v)) => p.decorative = Some(v),
                    (Setter::PictureLink, Scalar::Text(s)) => p.link = Some(link_target(s)?),
                    (Setter::PictureEffectExtent, Scalar::Text(s)) => {
                        p.effect_extent = Some(effect_extent(s)?)
                    },
                    (Setter::PictureFallback, Scalar::Text(s)) => {
                        p.fallback = Some((key.as_str().to_owned(), s.to_owned()))
                    },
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

fn source(key: &str, src: &str) -> Result<Vec<u8>> {
    read_source(src, SemanticLimits::default().max_staged_bytes())
        .map_err(|error| error.with_property_wire(key))
}

/// The raster image `key` names.
pub(super) fn image(key: &str, src: &str) -> Result<Vec<u8>> {
    let data = source(key, src)?;
    if litchi_docx::ImageFormat::detect_from_bytes(&data).is_none() {
        return Err(not_an_image(key));
    }
    Ok(data)
}

fn not_an_image(key: &str) -> Error {
    error(
        Code::InvalidValue,
        "the picture source is not a recognized image",
    )
    .with_property_wire(key)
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
    let data = source("src", &src)?;
    let raster = litchi_docx::ImageFormat::detect_from_bytes(&data).is_some();
    if let Some((key, _)) = p.fallback.as_ref().filter(|_| raster) {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "a fallback image stands for an SVG source only",
        )
        .with_format(FileFormat::Docx)
        .with_property_wire(key.as_str()));
    }
    if !raster && !NewPicture::is_svg(&data) {
        return Err(error(
            Code::InvalidValue,
            "the picture source is neither a recognized image nor well-formed SVG without a DTD",
        )
        .with_property_wire("src"));
    }
    let mut picture = NewPicture::new(data)
        .with_size(p.width, p.height)
        .with_crop(p.crop)
        .with_effect_extent(p.effect_extent.unwrap_or_default())
        .with_decorative(p.decorative == Some(true));
    if let Some((key, fallback)) = p.fallback {
        picture = picture.with_fallback(image(&key, &fallback)?);
    }
    if let Some(link) = p.link {
        picture = picture.with_hyperlink(link);
    }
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
        if let Some(decorative) = p.decorative {
            change = change.with_decorative(decorative);
        }
        if let Some(src) = p.src {
            let data = source("src", &src)?;
            if litchi_docx::ImageFormat::detect_from_bytes(&data).is_none()
                && !NewPicture::is_svg(&data)
            {
                return Err(not_an_image("src"));
            }
            change = change.with_image(data);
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
                    .map_err(|e| {
                        if let litchi_docx::document::Error::Refused {
                            reason: litchi_docx::document::Refusal::UnmodelledProperty,
                            ..
                        } = e
                            && let Some((key, _)) =
                                props.iter().find(|(k, _)| k.eq_ignore_ascii_case("src"))
                        {
                            return error(
                                Code::UnsupportedProperty,
                                "cannot identify the embedded image, replace the picture instead",
                            )
                            .with_property_wire(key.as_str());
                        }
                        Error::from(e)
                    })?;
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
