//! PPT audio and video share the picture store, but their sources are
//! document objects. A source link is never followed on read or replay.
use super::super::spec::MEDIA_FRAME;
use super::{
    Code, Error, FileFormat, Kind, LimitKind, NativeTarget, Node, Operation, Placement, Plan,
    Position, Ppt, Props, Result, Scalar, SemanticLimits, WriteCommit, admit_shape_props,
    authored_charge, bound, build_plans, finish_commit, invalid_geometry, native_edit_error, ole,
    picture, stage_structural, text, unsupported_target,
};
use litchi_ppt::{
    external_media::{Settings, Source},
    package::edit::{Edit, PictureSource},
};

fn error(code: Code, reason: &'static str, key: &str) -> Error {
    Error::new(code, reason)
        .with_format(FileFormat::Ppt)
        .with_property_wire(key)
}

fn source(file: &Ppt, src: &str, limit: usize) -> Result<Source> {
    let linked = src.strip_prefix("link:");
    let path = linked.unwrap_or(src);
    let unsupported = || {
        error(
            Code::UnsupportedProperty,
            "embed a local WAV file or link a sound or movie by file name",
            "src",
        )
    };
    if let Some(path) = src.strip_prefix("ppt:") {
        let p = crate::path::raw::path(path)?;
        let frame = crate::path::resolve::get(&super::Nav::new(file), &p)?;
        let id = frame
            .shape()
            .and_then(|s| s.as_media_frame()?.external_object_id())
            .ok_or_else(unsupported)?;
        let reader = file.reader()?;
        let list = reader.external_media()?.ok_or_else(unsupported)?;
        let Some(litchi_ppt::external_media::Object::EmbeddedWav(a)) = list.get(id) else {
            return Err(unsupported());
        };
        let sounds = reader.sound_inventory()?.ok_or_else(unsupported)?;
        let sound = a
            .sound_id
            .and_then(|i| sounds.get(i))
            .ok_or_else(unsupported)?;
        bound(LimitKind::StagedBytes, sound.data.len(), limit)?;
        return Ok(Source::Wave(sound.data.to_vec()));
    }
    if !path.starts_with("data:") && path.contains("://")
        || path.starts_with("//")
        || path.starts_with(r"\\")
    {
        return Err(unsupported());
    }
    let data = path.starts_with("data:");
    let ext = path.rsplit_once('.').map_or("", |(_, x)| x);
    if linked.is_none() && (data || ext.eq_ignore_ascii_case("wav")) {
        if data
            && !path.split_once(';').is_some_and(|(t, _)| {
                t.eq_ignore_ascii_case("data:audio/wav")
                    || t.eq_ignore_ascii_case("data:audio/x-wav")
            })
        {
            return Err(unsupported());
        }
        return Ok(Source::Wave(picture::read(path, limit)?));
    }
    Ok(if linked_kind(path).ok_or_else(unsupported)? {
        Source::Movie(path.to_owned())
    } else {
        Source::Audio(path.to_owned())
    })
}

/// True for a movie and false for an audio link. Dumps admit the same paths.
pub(crate) fn linked_kind(path: &str) -> Option<bool> {
    if path.contains('\0')
        || path.encode_utf16().count() > 32768
        || path.starts_with("data:")
        || path.contains("://")
        || path.starts_with("//")
        || path.starts_with(r"\\")
    {
        return None;
    }
    match path.rsplit_once('.')?.1.to_ascii_lowercase().as_str() {
        "avi" | "wmv" | "mp4" | "m4v" | "mov" | "mpg" | "mpeg" | "webm" | "asf" => Some(true),
        "mp3" | "wav" | "mid" | "midi" | "wma" | "m4a" | "aif" | "aiff" | "ogg" | "oga" | "au" => {
            Some(false)
        },
        _ => None,
    }
}

#[derive(Debug, Clone, Default)]
pub(super) struct Input {
    source: Option<Source>,
    poster: Option<std::sync::Arc<PictureSource>>,
    settings: Settings,
    pub(super) targets: Vec<NativeTarget>,
    key: String,
    playback: Option<String>,
}

pub(super) fn requested(props: &Props<'_>) -> bool {
    props.iter().any(|(k, _)| {
        MEDIA_FRAME.lookup(k.as_str()).is_some_and(|(_, e)| {
            matches!(
                e.access,
                crate::registry::Access::SetAndAdd(super::ShapeSetter::Source)
            )
        })
    })
}

impl Input {
    fn parse<'a>(
        file: &Ppt,
        props: &'a Props<'_>,
        op: Operation,
        limits: &SemanticLimits,
    ) -> Result<(Self, Props<'a>)> {
        let mut input = Self::default();
        let mut frame = Props::new();
        let mut seen = 0u32;
        for (name, value) in props.iter() {
            let key = name.as_str();
            let (i, e) = MEDIA_FRAME
                .resolve(key)
                .map_err(|err| text::property_error(key, err))?;
            if seen & (1 << i) != 0 {
                return Err(error(
                    Code::InvalidArgument,
                    "a property was assigned twice",
                    key,
                ));
            }
            seen |= 1 << i;
            if !matches!(
                e.access,
                crate::registry::Access::SetAndAdd(super::ShapeSetter::Source)
            ) {
                if matches!(op, Operation::Add) && !e.readable().access.add {
                    return Err(error(
                        Code::UnsupportedProperty,
                        "this property cannot be set on a new media frame",
                        key,
                    ));
                }
                // An explicit empty name on add keeps the new frame unnamed.
                if matches!(op, Operation::Add)
                    && e.spec.name == "name"
                    && value.as_text() == Some("")
                {
                    continue;
                }
                frame.push(name.reborrow(), value.reborrow());
                continue;
            }
            if input.key.is_empty() {
                input.key = key.to_owned()
            }
            if e.spec.name == "autoPlay"
                || input.playback.is_none() && !matches!(e.spec.name, "src" | "poster")
            {
                input.playback = Some(key.to_owned());
            }
            let s = &mut input.settings;
            e.prepare(op, value, |_, v| {
                match (e.spec.name, v) {
                    ("src", Some(Scalar::Text(path))) => {
                        input.source = Some(source(file, path, limits.max_staged_bytes())?)
                    },
                    ("poster", Some(Scalar::Text(path))) => {
                        if path.starts_with(r"\\")
                            || path.starts_with("//")
                            || !path.starts_with("data:") && path.contains("://")
                        {
                            return Err(error(
                                Code::UnsupportedProperty,
                                "use a local poster image or a base64 data URI",
                                key,
                            ));
                        }
                        let poster = picture::source(file, Some(path), limits)?;
                        if let PictureSource::File(bytes) = &poster {
                            litchi_ppt::writer::blip::picture_payload(bytes).map_err(|e| {
                                native_edit_error(litchi_ppt::slide_order::Error::Refused(e).into())
                            })?;
                        }
                        input.poster = Some(std::sync::Arc::new(poster));
                    },
                    ("autoPlay", Some(Scalar::Bool(on))) => s.auto_play = Some(on),
                    ("loop", Some(Scalar::Bool(on))) => s.loop_playback = Some(on),
                    ("rewind", Some(Scalar::Bool(on))) => s.rewind = Some(on),
                    ("hide", Some(Scalar::Bool(on))) => s.hide = Some(on),
                    ("volume", Some(Scalar::Number(n))) => {
                        s.volume = Some(
                            (n * if matches!(op, Operation::Add) && n <= 1.0 {
                                100_000.
                            } else {
                                1000.
                            })
                            .round() as u32,
                        )
                    },
                    ("stopAfterSlides", Some(Scalar::Int(n))) => s.slides = Some(n as u16),
                    ("playAcrossSlides", Some(Scalar::Bool(on))) => s.across = Some(on),
                    _ => return Err(invalid_geometry("invalid media setting")),
                }
                Ok(())
            })
            .map_err(|e| text::property_error(key, e))?;
        }
        if input.settings.across.is_some() && input.settings.slides.is_some() {
            return Err(error(
                Code::InvalidArgument,
                "choose playAcrossSlides or stopAfterSlides",
                "playAcrossSlides",
            ));
        }
        let wave = match &input.source {
            Some(Source::Wave(data)) => data.len(),
            _ => 0,
        };
        if let Some(PictureSource::File(data)) = input.poster.as_deref() {
            bound(
                LimitKind::StagedBytes,
                wave.saturating_add(data.len()),
                limits.max_staged_bytes(),
            )?;
        }
        Ok((input, frame))
    }

    fn check(&self, kind: Kind) -> Result<()> {
        if matches!(
            (kind, &self.source),
            (Kind::Video, Some(Source::Audio(_) | Source::Wave(_)))
                | (Kind::Audio, Some(Source::Movie(_)))
        ) {
            return Err(error(
                Code::UnsupportedProperty,
                if kind == Kind::Video {
                    "a video frame needs a movie file"
                } else {
                    "an audio frame needs a sound file"
                },
                "src",
            ));
        }
        Ok(())
    }

    pub(super) fn stage(self, edit: &mut Edit) -> Result<()> {
        for target in self.targets {
            edit.replace_media(
                target,
                self.source.as_ref(),
                self.poster.as_deref(),
                self.settings,
            )
            .map_err(|e| {
                if let litchi_ppt::package::edit::Error::Native(
                    litchi_ppt::slide_order::Error::Refused(
                        litchi_ppt::slide_order::Refusal::UnsupportedElement {
                            element: "media playback",
                            reason,
                        },
                    ),
                ) = &e
                {
                    return error(
                        Code::UnsupportedProperty,
                        reason,
                        self.playback.as_deref().unwrap_or(&self.key),
                    );
                }
                let err = native_edit_error(e);
                if err.property_wire() == Some("src") && self.source.is_none() {
                    err.with_property_wire(self.playback.as_deref().unwrap_or(&self.key))
                } else {
                    err
                }
            })?;
        }
        Ok(())
    }
}

pub(super) fn plans(
    nodes: Vec<Node<'_>>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<Plan>> {
    let (mut input, frame) = Input::parse(nodes[0].file(), props, Operation::Set, limits)?;
    for n in &nodes {
        let picture = n.shape().and_then(|s| s.as_media_frame());
        if picture.is_some_and(|p| p.external_object_id().is_none()) && input.source.is_none() {
            return Err(error(
                Code::UnsupportedProperty,
                "this poster has no clip. Supply src to reconnect it",
                &input.key,
            ));
        }
        input
            .check(n.element())
            .map_err(|e| text::authored_key(e, props))?;
        input.targets.push(n.native_shape_target().ok_or_else(|| {
            error(
                Code::UnsupportedProperty,
                "select a direct media frame",
                &input.key,
            )
        })?);
    }
    let mut plans = vec![Plan::Media(Box::new(input))];
    if !frame.is_empty() {
        plans.extend(build_plans(nodes, &frame, limits)?)
    }
    Ok(plans)
}

#[cold]
pub(super) fn history_advice(error: Error) -> Error {
    use std::error::Error as _;
    if matches!(
        error
            .source()
            .and_then(|cause| cause.downcast_ref::<super::TransactionError>()),
        Some(super::TransactionError::Limit {
            kind: LimitKind::SnapshotBytes,
            ..
        })
    ) {
        return error.with_suggestion(
            "add the clips in several smaller batches to stay within the edit history size limit",
        );
    }
    error
}

pub(super) fn add(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    kind: Kind,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let slide = parent
        .slide()
        .filter(|_| {
            parent.element() == Kind::Slide
                && matches!(node.placement(), None | Some(Placement::End))
        })
        .ok_or_else(|| unsupported_target("append a sound or movie directly to a slide"))?;
    let props = node.props();
    authored_charge(props, 1, limits)?;
    super::admit_structural_targets(1, limits)?;
    let (input, frame) = Input::parse(file, props, Operation::Add, limits)?;
    input
        .check(kind)
        .map_err(|e| text::authored_key(e, props))?;
    let source = input
        .source
        .ok_or_else(|| error(Code::MissingProperty, "supply a file to play", "src"))?;
    let icon = PictureSource::File(litchi_ooxml_common::embedded::PLACEHOLDER.to_vec());
    let poster = input.poster.as_deref().unwrap_or(&icon);
    let mut values = if frame.is_empty() {
        Default::default()
    } else {
        admit_shape_props(&frame, kind, limits)?
    };
    // Match PPTX's one-inch inset and four-by-three-inch poster.
    for (value, inches) in values.geometry.iter_mut().zip([1, 1, 4, 3]) {
        value.get_or_insert(inches * 914_400);
    }
    if !props.iter().any(|(k, _)| k.eq_ignore_ascii_case("name")) {
        let page = file
            .reader()?
            .slide_at(slide.get())?
            .ok_or_else(|| unsupported_target("missing slide"))?;
        let number = super::super::elements::frames(file, page.shapes()?, kind)?.len() + 1;
        let label = if matches!(source, Source::Movie(_)) {
            "Video"
        } else {
            "Audio"
        };
        values
            .drawing
            .push(litchi_ppt::slide_order::DrawingChange::Name(format!(
                "{label} {number}"
            )));
    }
    let anchor = ole::anchor(values.geometry, props)?;
    let mut at = 0;
    let native = stage_structural(
        file,
        1 + usize::from(!values.drawing.is_empty()),
        limits,
        |edit| {
            let target = edit.append_media(slide, anchor, &source, poster, input.settings)?;
            at = target.shape().get();
            if !values.drawing.is_empty() {
                edit.set_drawing(target, None, &values.drawing)?
            }
            Ok(())
        },
    )
    .map_err(|e| text::authored_key(e, props))?;
    let commit = finish_commit(file, native, limits)?;
    let page = commit
        .after
        .reader()?
        .slide_at(slide.get())?
        .ok_or_else(|| unsupported_target("missing slide"))?;
    let frames = super::super::elements::frames(&commit.after, page.shapes()?, kind)?;
    let ordinal = frames
        .iter()
        .position(|f| f.0 == at)
        .ok_or_else(|| unsupported_target("the media frame did not reopen on its slide"))?;
    Ok((
        commit,
        crate::path::Path::from_steps([
            crate::path::Step::new("slide").with(crate::path::Predicate::Index(slide)),
            crate::path::Step::new(kind.name())
                .with(crate::path::Predicate::Index(Position::new(ordinal))),
        ]),
    ))
}
