//! Picture insertion through the native eager edit.
//!
//! `add(/slide[N], picture, {src, x, y, width, height, name})` reads the
//! image from a `data:` URI (base64) or a local file path, admits it against
//! the caller's staging limit, classifies it by its signature (PNG, JPEG,
//! GIF, BMP, TIFF), and stages the media part, the slide relationship and
//! the `p:pic` through `opened::Edit::add_picture`. Source owners are
//! promoted to an eager package for the edit, since the source-backed slide
//! edit does not stage new parts.
use super::node::Item;
use super::spec::{Kind, PICTURE_WRITE_TABLE, PictureSetter};
use super::structure::{bound, error};
use super::write::{Commit, Proof, native_snapshot_budget, opened_edit_options, validate_text};
use super::{Editable, Nav, Pptx, steps};
use crate::path::PathArg;
use crate::registry::Operation;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, NewNode, Placement, Result};
use litchi_core::Position;
use litchi_core::selector::Path;
use std::sync::Arc;

/// Default picture extent when the caller supplies none: 2in × 1.5in.
const DEFAULT_EXTENT: (i64, i64) = (1_828_800, 1_371_600);

/// The image content type and file extension of `data`, by signature.
pub(super) fn classify(data: &[u8]) -> Option<(&'static str, &'static str)> {
    if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        Some(("image/png", "png"))
    } else if data.starts_with(&[0xFF, 0xD8, 0xFF]) {
        Some(("image/jpeg", "jpeg"))
    } else if data.starts_with(b"GIF87a") || data.starts_with(b"GIF89a") {
        Some(("image/gif", "gif"))
    } else if data.starts_with(b"BM") {
        Some(("image/bmp", "bmp"))
    } else if data.starts_with(b"II*\0") || data.starts_with(b"MM\0*") {
        Some(("image/tiff", "tiff"))
    } else {
        None
    }
}

/// Read a picture source: a base64 `data:` URI or a local file path.
pub(super) fn read_source(src: &str, maximum: usize) -> Result<Vec<u8>> {
    Ok(crate::format::picture_source::read(src, maximum, litchi_core::FileFormat::Pptx)?.0)
}

impl Pptx {
    pub(super) fn add_picture(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let parent = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let owner = super::node::TreeContainer::drawing_parent(parent.item())?;
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "picture insertion currently supports end placement",
            )
            .with_suggestion("omit placement or use Placement::End"));
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let request = super::write::request::Request::for_add(Kind::Picture, node.props(), limits)?;
        let mut src = None;
        let mut name = None;
        let mut alt = None;
        let mut drawing = litchi_pptx::opened::DrawingFormat::default();
        let mut effects = super::style::Assignments::default();
        let mut geometry = [None; 4];
        let mut assigned = 0_u32;
        let mut click = super::links::ClickInput::default();
        for (key, value) in node.props().iter() {
            let (index, entry) = PICTURE_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            let bit = 1_u32 << index;
            if assigned & bit != 0 {
                return Err(error(
                    Code::InvalidArgument,
                    "a picture property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            assigned |= bit;
            let prepared = entry.prepare(Operation::Add, value, |setter, scalar| {
                match (setter, scalar) {
                    (PictureSetter::Click(key), scalar) => click.stage(key, scalar, limits)?,
                    (PictureSetter::Drawing(key), value) => key.stage(&mut drawing, value)?,
                    (PictureSetter::Effect(key), value) => effects.stage(key, value)?,
                    (PictureSetter::Src, Some(Scalar::Text(value))) => {
                        src = Some((key.as_str(), value.to_owned()));
                    },
                    (PictureSetter::Name, Some(Scalar::Text(value))) => {
                        validate_text(value)?;
                        name = Some(value.to_owned());
                    },
                    (PictureSetter::Alt, Some(Scalar::Text(value))) => {
                        validate_text(value).map_err(|e| e.with_property_wire("alt"))?;
                        alt = Some(value.to_owned());
                    },
                    (PictureSetter::Alt, None) => {},
                    (setter, Some(Scalar::Length(value))) => {
                        let index = match setter {
                            PictureSetter::X => 0,
                            PictureSetter::Y => 1,
                            PictureSetter::Width => 2,
                            PictureSetter::Height => 3,
                            PictureSetter::Drawing(_)
                            | PictureSetter::Effect(_)
                            | PictureSetter::Src
                            | PictureSetter::Name
                            | PictureSetter::Alt
                            | PictureSetter::Click(_) => {
                                unreachable!("text picture setters")
                            },
                        };
                        geometry[index] = Some(value.emu());
                    },
                    _ => unreachable!("picture property coercion"),
                }
                Ok(())
            });
            prepared.map_err(|e| super::write::property_error(e, key.as_str()))?;
        }
        let (spelling, src) = src.ok_or_else(|| {
            error(Code::MissingProperty, "pictures require a src").with_property_wire("src")
        })?;
        let balance = request.limits(super::write::request::Owner::Payload, limits);
        let shared = src
            .strip_prefix("cid:")
            .filter(|path| path.starts_with("/slide["));
        let resource = if shared.is_none() {
            let maximum = balance.max_staged_bytes();
            let data = read_source(&src, maximum)
                .map(|bytes| crate::format::picture_source::visible_bitmap(bytes, maximum))
                .map_err(|e| e.with_property_wire(spelling.to_owned()))?;
            let (content_type, extension) = classify(&data).ok_or_else(|| {
                error(
                    Code::UnsupportedCapability,
                    "the picture is not a PNG, JPEG, GIF, BMP or TIFF image",
                )
                .with_property_wire(spelling.to_owned())
            })?;
            Some(litchi_pptx::media_parts::Resource::new(
                format!("/ppt/media/image1.{extension}"),
                content_type,
                data,
            ))
        } else {
            None
        };
        let bounds = (
            geometry[0].unwrap_or(0),
            geometry[1].unwrap_or(0),
            geometry[2].unwrap_or(DEFAULT_EXTENT.0),
            geometry[3].unwrap_or(DEFAULT_EXTENT.1),
        );
        let scene = owner.scene(self)?;
        let ordinal = scene
            .roots()
            .filter(|shape| steps::tree_kind(shape) == Some(Kind::Picture))
            .count();
        let name = name.unwrap_or_else(|| format!("Picture {}", ordinal + 1));
        let source = self.editable_owner()?;
        let base = match &source {
            Editable::Eager(package) => Arc::clone(package),
            Editable::Source(package) => {
                super::eager_package_from_source(package.to_bytes()?, self.0.ooxml_limits)?
            },
        };
        let link = click.for_add(self.slides_in_catalog()?)?;
        let mut edit = base
            .edit_with_options(opened_edit_options(native_snapshot_budget(limits)))
            .map_err(super::write::native_error)?;
        let slide = owner.select(&mut edit)?;
        let id = if let Some(resource) = resource {
            edit.add_picture(slide, &name, &resource, bounds)?
        } else {
            use crate::path::IntoPath;
            let image = shared
                .and_then(|path| {
                    let node =
                        crate::path::resolve::get(&Nav::new(self), &path.into_path().ok()?).ok()?;
                    node.picture_part()
                })
                .ok_or_else(|| {
                    error(
                        Code::InvalidValue,
                        "a picture reference must name an existing embedded picture",
                    )
                    .with_property_wire(spelling.to_owned())
                })?;
            edit.add_picture_from_part(slide, &name, &image, bounds)?
        };
        let (position, ordinal) =
            edit.inserted_shape_location(slide, id, litchi_pptx::opened::InsertedKind::Picture)?;
        set_drawing(&mut edit, slide, position.get(), drawing, &effects.value)
            .map_err(|e| super::write::request::spelled(node.props(), e))?;
        if let Some(alt) = alt.as_deref() {
            edit.set_shape_description(slide, position.get(), Some(alt))?;
        }
        if let Some(link) = &link {
            let _ = edit.set_shape_hyperlink(slide, position.get(), Some(link))?;
        }
        let commit = self.commit_native(source, edit)?;
        let path = owner.drawing("picture", ordinal)?;
        commit
            .after
            .verify_inserted_drawing(&path, Kind::Picture, id, 0)?;
        Ok((commit, path))
    }
}

impl Pptx {
    /// A `set` of a picture's frame (`x`, `y`, `width`, `height`),
    /// alternative text (`alt`) or image (`src`), in one native edit;
    /// `None` for other targets. Click actions are split off
    /// before (`try_set_click`).
    pub(super) fn try_set_picture(
        &self,
        target: &crate::target::TargetArg<'_>,
        props: &crate::Props<'_>,
        limits: &SemanticLimits,
        payload_limit: usize,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path.path().steps().last().is_some_and(|step| {
            ["picture", "image", "img", "pic"]
                .iter()
                .any(|name| step.name().eq_ignore_ascii_case(name))
        }) {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let Item::Tree(tree) = node.item() else {
            return Ok(None);
        };
        if tree.kind != Kind::Picture {
            return Ok(None);
        }
        let Some(slide) = tree.container.slide() else {
            return Err(error(
                Code::UnsupportedCapability,
                "master and layout pictures are not editable",
            ));
        };
        let tree = tree.clone();
        drop(node);
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let mut drawing = litchi_pptx::opened::DrawingFormat::default();
        let mut effects = super::style::Assignments::default();
        let mut geometry = [None; 4];
        let mut alt: Option<Option<String>> = None;
        let mut src = None;
        let mut assigned = 0_u32;
        for (key, value) in props.iter() {
            let (index, entry) = PICTURE_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            let bit = 1_u32 << index;
            if assigned & bit != 0 {
                return Err(error(
                    Code::InvalidArgument,
                    "a picture property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            assigned |= bit;
            let prepared = entry.prepare(Operation::Set, value, |setter, scalar| {
                match (setter, scalar) {
                    (PictureSetter::Drawing(key), value) => key.stage(&mut drawing, value)?,
                    (PictureSetter::Effect(key), value) => effects.stage(key, value)?,
                    (PictureSetter::Src, Some(Scalar::Text(value))) => src = Some(value.to_owned()),
                    (PictureSetter::Alt, Some(Scalar::Text(value))) => {
                        validate_text(value).map_err(|e| e.with_property_wire("alt"))?;
                        alt = Some(Some(value.to_owned()));
                    },
                    (PictureSetter::Alt, None) => alt = Some(None),
                    (setter, Some(Scalar::Length(value))) => {
                        let index = match setter {
                            PictureSetter::X => 0,
                            PictureSetter::Y => 1,
                            PictureSetter::Width => 2,
                            _ => 3,
                        };
                        geometry[index] = Some(value.emu());
                    },
                    _ => {},
                }
                Ok(())
            });
            prepared.map_err(|e| super::write::property_error(e, key.as_str()))?;
        }
        if geometry.iter().all(Option::is_none)
            && drawing == Default::default()
            && effects.value == Default::default()
            && alt.is_none()
            && src.is_none()
        {
            return Err(error(
                Code::InvalidArgument,
                "no picture property was assigned",
            ));
        }
        let bounds = if geometry.iter().any(Option::is_some) {
            let current = tree.handle.view().bounds().ok_or_else(|| {
                error(
                    Code::MissingProperty,
                    "picture geometry requires a complete local transform",
                )
                .with_property_wire("x")
            })?;
            Some(super::node::local_geometry(
                &tree.handle,
                (current.x(), current.y(), current.width(), current.height()),
                &geometry,
            )?)
        } else {
            None
        };
        let resource = match &src {
            Some(src) => {
                let data = crate::format::picture_source::visible_bitmap(
                    read_source(src, payload_limit)?,
                    payload_limit,
                );
                let (content_type, extension) = classify(&data).ok_or_else(|| {
                    error(
                        Code::UnsupportedCapability,
                        "the picture is not a PNG, JPEG, GIF, BMP or TIFF image",
                    )
                    .with_property_wire("src")
                })?;
                Some(litchi_pptx::media_parts::Resource::new(
                    format!("/ppt/media/image1.{extension}"),
                    content_type,
                    data,
                ))
            },
            None => None,
        };
        let slide = slide as usize;
        let shape = tree.handle.position().get();
        let source = self.editable_owner_for_write()?;
        let mut edit = self.native_edit(&source, limits)?;
        let mut operations = set_drawing(&mut edit, slide, shape, drawing, &effects.value)
            .map_err(|e| super::write::request::spelled(props, e))?;
        if let Some(bounds) = bounds {
            operations += edit.set_shape_properties(
                slide,
                &[
                    litchi_pptx::opened::ShapePropertiesReplacement::new(Position::new(shape))
                        .with_bounds(bounds),
                ],
            )?;
        }
        if let Some(alt) = &alt {
            operations += usize::from(edit.set_shape_description(slide, shape, alt.as_deref())?);
        }
        if let Some(resource) = &resource {
            operations += usize::from(edit.set_picture_image(slide, shape, resource)?);
        }
        let (target, patch) = edit.commit()?.into_parts();
        let target = Arc::new(target);
        let after = if patch.is_noop() {
            self.clone()
        } else {
            self.adopt_eager(Arc::clone(&target))
        };
        Ok(Some(Commit::new(
            after,
            source,
            Editable::Eager(target),
            Proof::Eager(patch),
            operations,
        )))
    }
}

fn set_drawing(
    edit: &mut litchi_pptx::opened::Edit,
    slide: usize,
    shape: usize,
    drawing: litchi_pptx::opened::DrawingFormat,
    effects: &litchi_pptx::opened::ShapeStyle,
) -> Result<usize> {
    use litchi_pptx::opened::{TextAssignment, TextProperties, TextTarget};
    let mut properties = TextProperties::default().with_drawing_format(drawing);
    if *effects != Default::default() {
        properties = properties.with_shape_style(effects);
    } else if drawing == Default::default() {
        return Ok(0);
    }
    edit.set_text_properties(
        slide,
        &[TextAssignment::new(
            TextTarget::Shape {
                shape: Position::new(shape),
            },
            properties,
        )],
    )
    .map_err(super::write::shape_error)
}

impl super::Node<'_> {
    fn picture_part(&self) -> Option<litchi_opc::PackURI> {
        use litchi_opc::constants::relationship_type::{IMAGE, STRICT_IMAGE};
        let Item::Tree(tree) = self.item() else {
            return None;
        };
        if tree.kind != Kind::Picture {
            return None;
        }
        let payload = litchi_pptx::shape::raw::payload(tree.handle.view()).ok()??;
        let id = payload.relationship_id().ok()?;
        let rel = self
            .file()
            .picture_relationships(tree.container)?
            .get(&id)?;
        if rel.is_external() || !matches!(rel.reltype(), IMAGE | STRICT_IMAGE) {
            return None;
        }
        rel.target_partname().ok()
    }

    pub(crate) fn picture_source(&self, pictures: &mut Pictures, path: &str) -> Option<String> {
        self.media_source(pictures, self.picture_part()?, Some(path), false)
    }

    pub(super) fn media_source(
        &self,
        pictures: &mut Pictures,
        part: litchi_opc::PackURI,
        path: Option<&str>,
        model: bool,
    ) -> Option<String> {
        use std::collections::hash_map::Entry;
        // As in ODT, an empty reference caches a failed read.
        let slot = match pictures.parts.entry(part.as_str().to_owned()) {
            Entry::Occupied(entry) => {
                let reference = entry.get();
                return (!reference.is_empty()
                    && (path.is_some() || model == reference.ends_with(".glb")))
                .then(|| reference.clone());
            },
            Entry::Vacant(entry) => entry.insert(String::new()),
        };
        let max_bytes = if path.is_some() {
            MAX_IMAGE_BYTES
        } else {
            SemanticLimits::default().max_staged_bytes()
        };
        let data;
        let bytes = match &self.file().0.owner {
            super::PptxOwner::Eager(package) => {
                let part = package.opc().ok()?.get_part(&part).ok()?;
                if part.payload_len().ok()? > max_bytes {
                    return None;
                }
                part.ensure_payload().ok()?;
                part.blob()
            },
            super::PptxOwner::Source(presentation) => {
                let part = presentation.source_backed_package().part(&part).ok()?;
                if part.declared_uncompressed_size().ok()? > max_bytes as u64 {
                    return None;
                }
                data = part.data().ok()?;
                data.as_bytes()
            },
        };
        use base64::{Engine, engine::general_purpose::STANDARD};
        use sha2::{Digest, Sha256};
        let (mime, ext) = if model {
            ("model/gltf.binary", "glb")
        } else {
            classify(bytes)?
        };
        let hash = if path.is_some() {
            STANDARD.encode(Sha256::digest(bytes))
        } else {
            super::model3d::media_id(bytes, ext)
        };
        if path.is_none() {
            // Keep the payload pending until both resources of the frame are
            // known to be usable. No later frame can refer to a skipped one.
            if !pictures.sources.contains_key(&hash) {
                if bytes.len() + pictures.bytes > SemanticLimits::default().max_snapshot_bytes() / 4
                {
                    return None;
                }
                if model {
                    let fit = litchi_pptx::model3d::Fit::read(bytes).ok()?;
                    pictures
                        .fit_index
                        .insert(hash.clone(), pictures.model_fits.len());
                    pictures.model_fits.push(fit);
                }
                pictures.bytes += bytes.len();
                let mut src = format!("data:{mime};base64,");
                STANDARD.encode_string(bytes, &mut src);
                pictures.sources.insert(hash.clone(), src);
            }
            slot.clone_from(&hash);
            return Some(hash);
        }
        let src = if let Some(shared) = pictures.sources.get(&hash) {
            slot.clone_from(shared);
            shared.clone()
        } else {
            if bytes.len() + pictures.bytes > MAX_IMAGE_BYTES {
                return None;
            }
            pictures.bytes += bytes.len();
            let mut src = format!("data:{mime};base64,");
            STANDARD.encode_string(bytes, &mut src);
            let reference = format!("cid:{}", path.unwrap_or(&hash));
            pictures.sources.insert(hash, reference.clone());
            *slot = reference;
            src
        };
        Some(src)
    }
}

// Leave room for frame properties when base64 expands the bytes by a third.
const MAX_IMAGE_BYTES: usize = 3 * 1024 * 1024 - 8192;

/// Resolve each part once, even when several slides share it. Different
/// parts containing the same bytes also share one picture on replay.
#[derive(Default)]
pub(crate) struct Pictures {
    pub(super) fit_index: std::collections::HashMap<String, usize>,
    pub(super) model_fits: Vec<litchi_pptx::model3d::Fit>,
    parts: std::collections::HashMap<String, String>,
    sources: std::collections::HashMap<String, String>,
    bytes: usize,
}

impl Pictures {
    pub(super) fn fits(&self, asset: &str, preview: &str, name: usize) -> bool {
        // The two payloads in one command share its staging allowance.
        let cost = |id: &str| self.sources.get(id).map_or(0, |s| s.len() * 3 / 4);
        cost(asset) + cost(preview) + name + 512 <= SemanticLimits::default().max_staged_bytes()
    }

    pub(super) fn publish(&mut self, id: String) -> String {
        let reference = format!("cid:{id}");
        if let Some(src) = self.sources.get_mut(&id)
            && !src.is_empty()
        {
            return std::mem::take(src);
        }
        reference
    }
}

impl super::Node<'_> {
    pub(crate) fn content(&self) -> Result<Option<crate::extract::Content>> {
        use crate::extract::Content;
        let Item::Tree(tree) = self.item() else {
            return Ok(None);
        };
        let file = self.file();
        file.finish(|| {
            let Some(rels) = file.picture_relationships(tree.container) else {
                return Ok(None);
            };
            let uri = if tree.kind == Kind::Picture {
                litchi_pptx::media_parts::Reference::original_picture(tree.handle.view())
                    .and_then(|image| image.target(rels))
            } else {
                let Some(payload) = litchi_pptx::shape::raw::payload(tree.handle.view())
                    .map_err(crate::extract::damaged)?
                else {
                    return Ok(None);
                };
                let id = payload.relationship_id().map_err(crate::extract::damaged)?;
                litchi_ooxml_common::embedded::target(rels, &id)
            };
            let Some(uri) = uri else { return Ok(None) };
            match &file.0.owner {
                super::PptxOwner::Eager(p) => Content::eager(p.opc()?, &uri),
                super::PptxOwner::Source(p) => Content::source(p.source_backed_package(), &uri),
            }
            .map(Some)
        })
    }
}
