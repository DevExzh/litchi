//! Map a file and its preview to one native edit of the selected OLE frames.
use super::super::{elements::Element, spec::OLE_FRAME};
use super::{
    Anchor, Code, Error, FileFormat, Kind, LimitKind, NativeTarget, Node, Operation, Placement,
    Plan, Position, Ppt, Props, Result, Scalar, SemanticLimits, WriteCommit, admit_shape_props,
    authored_charge, bound, build_plans, finish_commit, invalid_geometry, master_from_emu,
    native_edit_error, stage_structural, text, unsupported_target,
};
use crate::format::embedded::ppt as embedded;
use litchi_ooxml_common::embedded::{PLACEHOLDER, is_prog_id};
use litchi_ppt::{package::edit::Edit, shapes::PictureFrameKind};

#[derive(Default, Debug, Clone)]
pub(super) struct Input {
    source: Option<String>,
    preview: Option<String>,
    program: Option<String>,
    pub(super) targets: Vec<NativeTarget>,
}

fn error(code: Code, message: &'static str, key: &str) -> Error {
    Error::new(code, message)
        .with_property_wire(key)
        .with_format(FileFormat::Ppt)
}

pub(super) fn requested(props: &Props<'_>) -> bool {
    props.iter().any(|(k, _)| {
        OLE_FRAME.lookup(k.as_str()).is_some_and(|(_, e)| {
            matches!(
                e.access,
                crate::registry::Access::SetAndAdd(super::ShapeSetter::Source)
            )
        })
    })
}

type FileData = (String, Vec<u8>);

impl Input {
    fn parse<'a>(props: &'a Props<'_>, op: Operation) -> Result<(Self, Props<'a>)> {
        let mut input = Self::default();
        let mut frame = Props::new();
        for (key, value) in props.iter() {
            let key_name = key.as_str();
            let (_, entry) = OLE_FRAME
                .resolve(key_name)
                .map_err(|e| text::property_error(key_name, e))?;
            let slot = match entry.spec.name {
                "src" => &mut input.source,
                "preview" => &mut input.preview,
                "progId" => &mut input.program,
                _ => {
                    if matches!(op, Operation::Add) && !entry.readable().access.add {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "this property cannot be set on a new object",
                            key_name,
                        ));
                    }
                    frame.push(key.reborrow(), value.reborrow());
                    continue;
                },
            };
            if slot.is_some() {
                return Err(error(
                    Code::InvalidArgument,
                    "a property was assigned twice",
                    key_name,
                ));
            }
            entry
                .prepare(op, value, |_, scalar| {
                    let Some(Scalar::Text(s)) = scalar else {
                        return Err(invalid_geometry("expected text"));
                    };
                    if entry.spec.name == "progId" {
                        if !is_prog_id(s) {
                            return Err(invalid_geometry("invalid OLE ProgID"));
                        }
                    } else if s.starts_with(r"\\")
                        || s.starts_with("//")
                        || !s.starts_with("data:") && s.contains("://")
                    {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "use a local file or a base64 data URI",
                            key_name,
                        ));
                    }
                    *slot = Some(s.to_owned());
                    Ok(())
                })
                .map_err(|e| text::property_error(key_name, e))?;
        }
        Ok((input, frame))
    }

    fn load(
        self,
        deck: &Ppt,
        limits: &SemanticLimits,
        count: usize,
    ) -> Result<(Option<FileData>, Option<Vec<u8>>)> {
        let maximum = limits.max_staged_bytes();
        let preview = if let Some(src) = self.preview {
            let data = match src.strip_prefix("ppt:/") {
                Some(path) => prior(deck, path, "preview", maximum),
                None => super::picture::read(&src, maximum),
            }
            .map_err(|e| e.with_property_wire("preview"))?;
            litchi_ppt::writer::blip::replacement_kind(&data).map_err(|e| {
                native_edit_error(litchi_ppt::slide_order::Error::Refused(e).into())
                    .with_property_wire("preview")
            })?;
            Some(data)
        } else {
            None
        };
        let size = preview.as_ref().map_or(0, Vec::len);
        let file = self
            .source
            .as_deref()
            .map(|source| {
                let left = maximum.saturating_sub(size);
                let hint = self.program.as_deref();
                if let Some(path) = source.strip_prefix("ppt:/") {
                    let bytes = prior(deck, path, "src", left)?;
                    let program = embedded::stored_program(&bytes, hint)?.ok_or_else(|| {
                        invalid_geometry("select an embedded file with a known program")
                    })?;
                    Ok((program.to_owned(), bytes))
                } else {
                    embedded::read(source, hint, left)
                }
            })
            .transpose()
            .map_err(|e: Error| e.with_property_wire("src"))?;
        let bytes = file.as_ref().map_or(0, |(_, data)| data.len());
        bound(
            LimitKind::StagedBytes,
            bytes.saturating_mul(count).saturating_add(size),
            maximum,
        )?;
        Ok((file, preview))
    }

    pub(super) fn stage(
        mut self,
        deck: &Ppt,
        edit: &mut Edit,
        limits: &SemanticLimits,
    ) -> Result<()> {
        let targets = std::mem::take(&mut self.targets);
        let (file, preview) = self.load(deck, limits, targets.len())?;
        let data = file
            .as_ref()
            .map(|(program, data)| (program.as_str(), data.as_slice()));
        for target in targets {
            edit.replace_ole(target, data, preview.as_deref())
                .map_err(|e| {
                    let e = native_edit_error(e);
                    if data.is_none() && e.property_wire() == Some("src") {
                        e.with_property_wire("preview")
                    } else {
                        e
                    }
                })?;
        }
        Ok(())
    }
}

/// A DIB in the picture store lacks the standalone BMP file header.
pub(crate) fn preview(
    kind: litchi_ppt::writer::PictureKind,
    data: &[u8],
) -> Option<std::borrow::Cow<'_, [u8]>> {
    use std::borrow::Cow;
    let bytes = Cow::Borrowed(data);
    #[cfg(feature = "images")]
    let bytes = if kind == litchi_ppt::writer::PictureKind::Dib {
        Cow::Owned(
            litchi_imgconv::dib::Dib::parse(data, Default::default())
                .ok()?
                .to_bmp()
                .ok()?
                .into_bytes(),
        )
    } else {
        bytes
    };
    (litchi_ppt::writer::blip::replacement_kind(&bytes).ok()? == kind).then_some(bytes)
}

/// A repeat in a dump points to an earlier accepted frame, never to the
/// original file's object or image number.
fn prior(file: &Ppt, path: &str, key: &str, limit: usize) -> Result<Vec<u8>> {
    let missing =
        || invalid_geometry("select an embedded PPT object with a stored file or preview");
    let s = format!("/{path}");
    let path = crate::path::raw::path(&s)?;
    let node = crate::path::resolve::get(&super::Nav::new(file), &path)?;
    let picture = node
        .shape()
        .and_then(|s| s.as_picture())
        .ok_or_else(missing)?;
    let reader = file.reader()?;
    if key == "preview" {
        let image = reader
            .image(picture.blip_id().ok_or_else(missing)?)?
            .ok_or_else(missing)?;
        let bytes = image.data().map_err(|_| missing())?;
        bound(LimitKind::StagedBytes, bytes.len(), limit)?;
        return Ok(preview(image.kind(), bytes)
            .ok_or_else(missing)?
            .into_owned());
    }
    let id = picture.external_object_id().ok_or_else(missing)?;
    let list = reader.ole_objects()?.ok_or_else(missing)?;
    let obj = list.get(id).ok_or_else(missing)?;
    let storage = reader.ole_storage(obj.persist_id())?.ok_or_else(missing)?;
    Ok(storage.decompressed_bytes(limit)?)
}

pub(super) fn plans(
    nodes: Vec<Node<'_>>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<Plan>> {
    let (mut input, frame) = Input::parse(props, Operation::Set)?;
    let mut plans = Vec::new();
    let key = if input.source.is_some() {
        "src"
    } else if input.preview.is_some() {
        "preview"
    } else {
        "progId"
    };
    let obstacle = || {
        text::authored_key(
            error(
                Code::UnsupportedProperty,
                "select a direct embedded object or add a new object",
                key,
            ),
            props,
        )
    };
    for node in &nodes {
        let Some(Element::Frame {
            kind: Kind::Ole,
            program,
            linked,
            ..
        }) = node.element_item()
        else {
            return Err(obstacle());
        };
        if input.source.is_none()
            && input
                .program
                .as_deref()
                .is_some_and(|s| program.as_deref() != Some(s))
        {
            return Err(text::authored_key(
                error(
                    Code::UnsupportedProperty,
                    "supply src to change the object's program",
                    "progId",
                ),
                props,
            ));
        }
        if input.source.is_some() || input.preview.is_some() {
            input.targets.push(
                node.native_shape_target()
                    .filter(|_| !*linked)
                    .ok_or_else(obstacle)?,
            );
        }
    }
    if !input.targets.is_empty() {
        plans.push(Plan::Ole(Box::new(input)));
    }
    if !frame.is_empty() {
        plans.extend(build_plans(nodes, &frame, limits)?);
    }
    Ok(plans)
}

pub(super) fn add(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let slide = parent
        .slide()
        .filter(|_| {
            parent.element() == Kind::Slide
                && matches!(node.placement(), None | Some(Placement::End))
        })
        .ok_or_else(|| unsupported_target("append an object directly to a slide"))?;
    let props = node.props();
    authored_charge(props, 1, limits)?;
    super::admit_structural_targets(1, limits)?;
    let (input, frame) = Input::parse(props, Operation::Add)?;
    let values = if frame.is_empty() {
        Default::default()
    } else {
        admit_shape_props(&frame, Kind::Ole, limits)?
    };
    let [x, y, w, h] = values.geometry;
    let x = master_from_emu(x.unwrap_or(0), "x")?;
    let y = master_from_emu(y.unwrap_or(0), "y")?;
    let w = master_from_emu(w.unwrap_or(914400), "width")?;
    let h = master_from_emu(h.unwrap_or(914400), "height")?;
    if w <= 0 || h <= 0 {
        return Err(
            invalid_geometry("use a positive object size").with_property_wire(if w <= 0 {
                "width"
            } else {
                "height"
            }),
        );
    }
    let edge = |n| {
        i16::try_from(n)
            .map_err(|_| invalid_geometry("the object is outside the compact PPT anchor range"))
    };
    let anchor = Anchor::small(edge(x)?, edge(y)?, edge(x + w)?, edge(y + h)?)
        .map_err(super::native_anchor_error)?;
    let (content, preview) = input
        .load(file, limits, 1)
        .map_err(|e| text::authored_key(e, props))?;
    let file_data = content
        .ok_or_else(|| error(Code::MissingProperty, "an embedded object needs src", "src"))?;
    let mut at = 0;
    let native = stage_structural(
        file,
        1 + usize::from(!values.drawing.is_empty()),
        limits,
        |edit| {
            let target = edit.append_ole(
                slide,
                anchor,
                &file_data.0,
                &file_data.1,
                preview.as_deref().unwrap_or(PLACEHOLDER),
            )?;
            at = target.shape().get();
            if !values.drawing.is_empty() {
                edit.set_drawing(target, None, &values.drawing)?;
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
    let shapes = page.shapes()?;
    let ole = |s: &litchi_ppt::shapes::ShapeEnum<'static>| {
        s.as_picture()
            .is_some_and(|p| p.frame_kind() == PictureFrameKind::OleObject)
    };
    if !shapes.get(at).is_some_and(ole) {
        return Err(unsupported_target(
            "the embedded object did not reopen on its slide",
        ));
    }
    let ordinal = shapes[..at].iter().filter(|s| ole(s)).count();
    Ok((
        commit,
        crate::path::Path::from_steps([
            crate::path::Step::new("slide").with(crate::path::Predicate::Index(slide)),
            crate::path::Step::new("ole")
                .with(crate::path::Predicate::Index(Position::new(ordinal))),
        ]),
    ))
}
