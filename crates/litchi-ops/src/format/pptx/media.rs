//! Media pictures.
//!
//! A `p:pic` whose non-visual properties name an audio or video file is a
//! media picture: `/slide[N]/video[M]`, `/slide[N]/audio[M]` and
//! `/slide[N]/media[M]` (either kind) address it, each kind with its own
//! counter, and it stays the picture it always was (`picture[K]`, and the
//! slide's view lists it as a picture). It reads and writes the frame keys,
//! the PowerPoint 2010 playback trim (`trimStart`, `trimEnd`, in
//! milliseconds) and, in the slide's timing tree, `volume` (percent),
//! `autoPlay` and `loop`.
//!
//! - `add(/slide[N], video|audio|media, {src, poster, name, x, y, width,
//!   height})` embeds the file with its poster image (`media` takes its
//!   kind from the file); OfficeCLI generates a poster when none is given,
//!   Litchi requires one.
//! - `remove` deletes the picture (the ordinary shape removal).

use std::sync::Arc;

use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};
use litchi_pptx::media_parts::{Kind as MediaKind, Summary};
use litchi_pptx::opened::{MediaFile, MediaPlayback, MediaPlaybackChange};
use litchi_pptx::shape::owned::Handle;
use litchi_pptx::time::{Offset, Unit};

use super::node::{Item, TreeContainer, TreeItem};
use super::spec::{Kind, MEDIA_WRITE_TABLE, MediaSetter, Playback};
use super::structure::{bound, error};
use super::write::{Commit, Proof, native_snapshot_budget, opened_edit_options, validate_text};
use super::{Editable, Nav, Pptx, steps};
use crate::path::PathArg;
use crate::registry::Operation;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, Error, NewNode, Placement, Props, Result};

/// The default media frame: 1in from the top-left corner, 4in × 3in.
const DEFAULT_BOUNDS: (i64, i64, i64, i64) = (914_400, 914_400, 3_657_600, 2_743_200);

/// The media summary of a scene element, when it is a media picture.
pub(super) fn summary(handle: &Handle) -> Result<Option<Summary>> {
    if steps::tree_kind(handle) != Some(Kind::Picture) {
        return Ok(None);
    }
    Ok(litchi_pptx::media_parts::summary(handle.view())?)
}

/// Whether a media picture of `media` kind is an element of `kind`.
pub(super) const fn matches(kind: Kind, media: MediaKind) -> bool {
    matches!(
        (kind, media),
        (Kind::Media, _) | (Kind::Video, MediaKind::Video) | (Kind::Audio, MediaKind::Audio)
    )
}

/// The media pictures of `kind` among `handles`, with their ordinals.
pub(super) fn select(
    handles: impl Iterator<Item = Handle>,
    kind: Kind,
) -> Result<Vec<(u32, Handle)>> {
    let mut out = Vec::new();
    for handle in handles {
        if summary(&handle)?.is_some_and(|summary| matches(kind, summary.kind)) {
            let ordinal = u32::try_from(out.len()).unwrap_or(u32::MAX);
            out.push((ordinal, handle));
        }
    }
    Ok(out)
}

/// The media picture items of `kind` in a container.
pub(super) fn items(
    container: TreeContainer,
    handles: impl Iterator<Item = Handle>,
    kind: Kind,
) -> Result<Vec<Item>> {
    Ok(select(handles, kind)?
        .into_iter()
        .map(|(ordinal, handle)| {
            Item::Tree(TreeItem::in_container(container, kind, handle, ordinal))
        })
        .collect())
}

/// The trim value of a media picture: `start` or `end`, milliseconds.
pub(super) fn trim(tree: &TreeItem, start: bool) -> Result<Option<String>> {
    Ok(summary(&tree.handle)?
        .and_then(|summary| summary.trim)
        .and_then(|trim| if start { trim.start } else { trim.end })
        .map(|offset| offset.as_str().to_owned()))
}

/// How the slide plays a media picture.
pub(super) fn playback(tree: &TreeItem) -> MediaPlayback {
    let id = tree.handle.view().id();
    id.map_or_else(MediaPlayback::default, |id| {
        tree.handle.scene().media_playback(id)
    })
}

/// A trim: milliseconds, a number with a unit (`1.5s`, `500ms`) or a clock
/// time (`0:01.5`, `00:00:01.500`).
fn offset(text: &str) -> Option<Offset> {
    let text = text.trim();
    let Some((rest, seconds)) = text.rsplit_once(':') else {
        return Offset::parse(text).ok();
    };
    let digits = |text: &str, two: bool| {
        let part: u64 = text.parse().ok()?;
        (text.bytes().all(|b| b.is_ascii_digit()) && (!two || (text.len() <= 2 && part < 60)))
            .then_some(part)
    };
    let minutes = match rest.split_once(':') {
        Some((hours, minutes)) => digits(hours, false)?
            .checked_mul(60)?
            .checked_add(digits(minutes, true)?)?,
        None => digits(rest, false)?,
    };
    let (whole, fraction) = seconds.split_once('.').unwrap_or((seconds, "0"));
    let whole = digits(whole, true)?.checked_add(minutes.checked_mul(60)?)?;
    digits(fraction, false)?;
    Offset::decimal(&format!("{whole}.{fraction}"), Unit::Second).ok()
}

/// Name the assignment a refused playback edit is about: the trim the
/// refusal names, else the first setting that lives in the timing tree.
pub(super) fn playback_error(source: litchi_pptx::Error, props: &Props<'_>) -> Error {
    let refusal = source
        .refusal()
        .filter(|refusal| refusal.kind() != litchi_core::edit::RefusalKind::Protected);
    let refused = refusal.map(|refusal| refusal.operation());
    let reason = refusal.map(|refusal| refusal.reason());
    let key = refused.and_then(|refused| {
        props.iter().map(|(key, _)| key.as_str()).find(|key| {
            if matches!(refused, "trimStart" | "trimEnd") {
                key.eq_ignore_ascii_case(refused)
            } else {
                ["volume", "autoPlay", "autoStart", "loop"]
                    .iter()
                    .any(|name| key.eq_ignore_ascii_case(name))
            }
        })
    });
    match key.zip(reason) {
        Some((key, reason)) => {
            error(Code::UnsupportedProperty, reason).with_property_wire(key.to_owned())
        },
        None => super::write::native_error(source),
    }
}

impl Playback {
    /// Stage a playback setting.
    pub(super) fn stage(
        self,
        change: &mut MediaPlaybackChange,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        let trim = |value| match value {
            None => Ok(Offset::ZERO),
            Some(Scalar::Text(text)) if text.eq_ignore_ascii_case("none") => Ok(Offset::ZERO),
            Some(Scalar::Text(text)) => offset(text).ok_or_else(|| {
                error(
                    Code::InvalidValue,
                    "a trim is a time in milliseconds, such as 1500, 1.5s or 00:00:01.500",
                )
            }),
            Some(_) => Err(error(Code::InvalidValue, "a trim is a time")),
        };
        match (self, value) {
            (Self::TrimStart, value) => change.trim_start = Some(trim(value)?),
            (Self::TrimEnd, value) => change.trim_end = Some(trim(value)?),
            (Self::Volume, Some(Scalar::Number(percent))) => {
                change.volume = Some((percent * 1000.0).round() as u32);
            },
            (Self::AutoPlay, Some(Scalar::Bool(on))) => change.auto_play = Some(on),
            (Self::Loop, Some(Scalar::Bool(on))) => change.repeat = Some(on),
            _ => return Err(error(Code::InvalidValue, "invalid playback setting")),
        }
        Ok(())
    }
}

/// The content type, extension and kind of a media file named `src`.
fn media_type(src: &str) -> Option<(&'static str, &'static str, MediaKind)> {
    let header = src
        .strip_prefix("data:")
        .and_then(|rest| rest.split_once(';'))
        .map(|(header, _)| header.to_ascii_lowercase());
    let extension = src
        .rsplit('.')
        .next()
        .map(str::to_ascii_lowercase)
        .unwrap_or_default();
    let table: [(&str, &str, &str, MediaKind); 11] = [
        ("video/mp4", "mp4", "m4v", MediaKind::Video),
        ("video/quicktime", "mov", "mov", MediaKind::Video),
        ("video/x-ms-wmv", "wmv", "wmv", MediaKind::Video),
        ("video/x-msvideo", "avi", "avi", MediaKind::Video),
        ("video/mpeg", "mpeg", "mpg", MediaKind::Video),
        ("video/webm", "webm", "webm", MediaKind::Video),
        ("audio/mpeg", "mp3", "mp3", MediaKind::Audio),
        ("audio/wav", "wav", "wav", MediaKind::Audio),
        ("audio/mp4", "m4a", "m4a", MediaKind::Audio),
        ("audio/x-ms-wma", "wma", "wma", MediaKind::Audio),
        ("audio/ogg", "ogg", "oga", MediaKind::Audio),
    ];
    table
        .into_iter()
        .find_map(|(content_type, ext, other, kind)| {
            let hit = match &header {
                Some(header) => header == content_type,
                None => extension == ext || extension == other,
            };
            hit.then_some((content_type, ext, kind))
        })
}

impl Pptx {
    /// `add(/slide[N], video|audio|media, {...})`.
    pub(super) fn add_media(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let requested = match node.kind_name().to_ascii_lowercase().as_str() {
            "video" => Some(MediaKind::Video),
            "audio" => Some(MediaKind::Audio),
            _ => None,
        };
        let resolved = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let Item::Slide(slide) = resolved.item() else {
            return Err(error(
                Code::UnsupportedType,
                "media requires a slide parent",
            ));
        };
        let slide = slide.position as usize;
        drop(resolved);
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "media insertion currently supports end placement",
            )
            .with_suggestion("omit placement or use Placement::End"));
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let request = super::write::request::Request::for_add(Kind::Media, node.props(), limits)?;
        let mut src = None;
        let mut poster = None;
        let mut name = None;
        let mut geometry = [None; 4];
        let mut playback = MediaPlaybackChange::default();
        let mut assigned = 0_u32;
        for (key, value) in node.props().iter() {
            let (index, entry) = MEDIA_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            let bit = 1_u32 << index;
            if assigned & bit != 0 {
                return Err(error(
                    Code::InvalidArgument,
                    "a media property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            assigned |= bit;
            entry.prepare(Operation::Add, value, |setter, scalar| {
                match (setter, scalar) {
                    (MediaSetter::Playback(key), value) => {
                        // As OfficeCLI's `add`: a volume of at most 1 is a
                        // fraction. Its `set` reads every number as percent.
                        let value = match value {
                            Some(Scalar::Number(part)) if part > 0.0 && part <= 1.0 => {
                                Some(Scalar::Number(part * 100.0))
                            },
                            value => value,
                        };
                        key.stage(&mut playback, value)?;
                    },
                    (MediaSetter::Src, Some(Scalar::Text(value))) => src = Some(value.to_owned()),
                    (MediaSetter::Poster, Some(Scalar::Text(value))) => {
                        poster = Some(value.to_owned());
                    },
                    (MediaSetter::Name, Some(Scalar::Text(value))) => {
                        validate_text(value)?;
                        name = Some(value.to_owned());
                    },
                    (setter, Some(Scalar::Length(value))) => {
                        let slot = match setter {
                            MediaSetter::X => 0,
                            MediaSetter::Y => 1,
                            MediaSetter::Width => 2,
                            _ => 3,
                        };
                        geometry[slot] = Some(value.emu());
                    },
                    _ => {},
                }
                Ok(())
            })?;
        }
        let src = src.ok_or_else(|| {
            error(Code::MissingProperty, "media requires a src").with_property_wire("src")
        })?;
        let poster = poster.ok_or_else(|| {
            error(Code::MissingProperty, "media requires a poster image")
                .with_property_wire("poster")
                .with_suggestion("poster=/path/to/thumbnail.png")
        })?;
        let (content_type, extension, kind) = media_type(&src).ok_or_else(|| {
            error(
                Code::UnsupportedCapability,
                "the media type is not recognized from the file's extension or data URI",
            )
            .with_property_wire("src")
        })?;
        if requested.is_some_and(|requested| requested != kind) {
            return Err(error(
                Code::InvalidValue,
                "the media file's type does not match the element kind",
            )
            .with_property_wire("src"));
        }
        let available = request
            .limits(super::write::request::Owner::Payload, limits)
            .max_staged_bytes();
        let data = super::picture::read_source(&src, available)?;
        let image = super::picture::read_source(&poster, available.saturating_sub(data.len()))
            .map_err(|error| error.with_property_wire("poster"))?;
        let (image_type, image_extension) = super::picture::classify(&image).ok_or_else(|| {
            error(
                Code::UnsupportedCapability,
                "the poster is not a PNG, JPEG, GIF, BMP or TIFF image",
            )
            .with_property_wire("poster")
        })?;
        let element = match requested {
            Some(MediaKind::Video) => Kind::Video,
            Some(MediaKind::Audio) => Kind::Audio,
            None => Kind::Media,
        };
        let scene = self
            .slide_scene(slide)?
            .ok_or_else(|| error(Code::PathNotFound, "slide parent is missing"))?;
        let ordinal = select(scene.roots(), element)?.len();
        let name = name.unwrap_or_else(|| {
            format!(
                "{} {}",
                if kind == MediaKind::Video {
                    "Video"
                } else {
                    "Audio"
                },
                ordinal + 1
            )
        });
        let bounds = (
            geometry[0].unwrap_or(DEFAULT_BOUNDS.0),
            geometry[1].unwrap_or(DEFAULT_BOUNDS.1),
            geometry[2].unwrap_or(DEFAULT_BOUNDS.2),
            geometry[3].unwrap_or(DEFAULT_BOUNDS.3),
        );
        let source = self.editable_owner()?;
        let base = super::smartart::eager(&source, self.0.ooxml_limits)?;
        let mut native = base
            .edit_with_options(opened_edit_options(native_snapshot_budget(limits)))
            .map_err(super::write::native_error)?;
        let id = native.add_media(
            slide,
            kind,
            &MediaFile {
                data: &data,
                content_type,
                extension,
            },
            &MediaFile {
                data: &image,
                content_type: image_type,
                extension: image_extension,
            },
            &name,
            bounds,
        )?;
        if playback != MediaPlaybackChange::default() {
            let kind = litchi_pptx::opened::InsertedKind::Picture;
            let (shape, _) = native.inserted_shape_location(slide, id, kind)?;
            native
                .set_media_playback(slide, shape.get(), &playback)
                .map_err(|e| playback_error(e, node.props()))?;
        }
        let (target, patch) = native.commit()?.into_parts();
        let target = Arc::new(target);
        let after = self.adopt_eager(Arc::clone(&target));
        let published = after
            .slide_scene(slide)?
            .ok_or_else(|| error(Code::PathNotFound, "the media slide is missing"))?;
        let (ordinal, _) = select(published.roots(), element)?
            .into_iter()
            .find(|(_, handle)| handle.view().id() == Some(id))
            .ok_or_else(|| {
                error(
                    Code::UnsupportedCapability,
                    "the inserted media is not visible in its collection",
                )
            })?;
        let path = Path::from_steps([
            Step::new("slide").with(Predicate::Index(Position::new(slide))),
            Step::new(element.name_static())
                .with(Predicate::Index(Position::new(ordinal as usize))),
        ]);
        after.verify_inserted_drawing(&path, element, id, 0)?;
        Ok((
            Commit::new(
                after,
                source,
                Editable::Eager(target),
                Proof::Eager(patch),
                1,
            ),
            path,
        ))
    }
}

impl Kind {
    /// The element name of a media kind.
    const fn name_static(self) -> &'static str {
        match self {
            Self::Video => "video",
            Self::Audio => "audio",
            _ => "media",
        }
    }
}
