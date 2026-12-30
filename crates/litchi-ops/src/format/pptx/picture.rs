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
use crate::format::picture_source::dump::{MAX_SOURCE, PREVIEW, Parts, SOURCE, encode};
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

pub(super) use crate::format::ooxml_picture::raster_type as classify;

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
            let data = read_source(&src, balance.max_staged_bytes())
                .map_err(|e| e.with_property_wire(spelling.to_owned()))?;
            let (content_type, extension) = crate::format::ooxml_picture::image_type(
                &data,
                litchi_core::FileFormat::Pptx,
                spelling,
            )?;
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
                    (PictureSetter::Src, Some(Scalar::Text(value))) => {
                        src = Some((key.as_str(), value.to_owned()))
                    },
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
            Some((key, src)) => {
                let data =
                    read_source(src, payload_limit).map_err(|e| e.with_property_wire(*key))?;
                let (content_type, extension) = crate::format::ooxml_picture::image_type(
                    &data,
                    litchi_core::FileFormat::Pptx,
                    key,
                )?;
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
        if let (Some(resource), Some((key, _))) = (&resource, src) {
            operations += usize::from(
                edit.set_picture_image(slide, shape, resource)
                    .map_err(|e| {
                        super::write::property_error(super::write::native_error(e), key)
                    })?,
            );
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
        let Item::Tree(tree) = self.item() else {
            return None;
        };
        if tree.kind != Kind::Picture {
            return None;
        }
        litchi_pptx::media_parts::Reference::original_picture(tree.handle.view())?
            .target(self.file().picture_relationships(tree.container)?)
    }

    fn picture_parts(&self) -> Option<Parts<'_>> {
        Some(match &self.file().0.owner {
            super::PptxOwner::Eager(package) => Parts::Eager(package.opc().ok()?),
            super::PptxOwner::Source(presentation) => {
                Parts::Source(presentation.source_backed_package())
            },
        })
    }

    pub(crate) fn picture_source(
        &self,
        pictures: &mut Pictures,
        item: usize,
        path: &str,
        svg: Option<String>,
    ) -> Option<()> {
        let parts = self.picture_parts()?;
        let original = self.picture_part();
        let mut vector = None;
        let preview = if svg.is_some() {
            let Item::Tree(tree) = self.item() else {
                return None;
            };
            litchi_pptx::media_parts::Reference::picture(tree.handle.view())
                .and_then(|image| image.target(self.file().picture_relationships(tree.container)?))
                .filter(|name| Some(name) != original.as_ref())
        } else {
            None
        };
        let image = if let Some(index) = preview
            .as_ref()
            .and_then(|name| pictures.source(&parts, name, None))
        {
            vector = Some(Vector {
                part: original,
                path: svg?,
            });
            index
        } else {
            pictures.source(&parts, original.as_ref()?, None)?
        };
        pictures.images[image].uses += 1;
        pictures.pending.push(Picture {
            item,
            path: path.to_owned(),
            image,
            vector,
        });
        Some(())
    }
}

// A preview shared by two shapes can be dropped for one but still needed
// by the other. Bind cid references only once the source of each is known.
struct Vector {
    part: Option<litchi_opc::PackURI>,
    path: String,
}

struct Picture {
    item: usize,
    path: String,
    image: usize,
    vector: Option<Vector>,
}

struct Image {
    uri: String,
    bytes: usize,
    uses: usize,
    preview: bool,
}

#[derive(Default)]
pub(crate) struct Pictures {
    parts: std::collections::HashMap<String, usize>,
    sources: std::collections::HashMap<String, usize>,
    images: Vec<Image>,
    pending: Vec<Picture>,
    bytes: usize,
    // Images with no usable preview cost space that a raster-only dump never spent.
    unpaired: usize,
    pub(crate) previews_only: bool,
    pub(crate) displaced: bool,
}

impl Pictures {
    fn source(
        &mut self,
        parts: &Parts<'_>,
        part: &litchi_opc::PackURI,
        credit: Option<usize>,
    ) -> Option<usize> {
        use std::collections::hash_map::Entry;
        let slot = match self.parts.entry(part.as_str().to_owned()) {
            // Remember failed reads too, even for an image shared by many slides.
            Entry::Occupied(entry) => return (*entry.get() != usize::MAX).then_some(*entry.get()),
            Entry::Vacant(entry) => entry.insert(usize::MAX),
        };
        let image = parts.image(part, MAX_SOURCE)?;
        let bytes = image.bytes();
        use base64::{Engine, engine::general_purpose::STANDARD};
        use sha2::{Digest, Sha256};
        let raster = classify(bytes);
        if self.previews_only && raster.is_none() && credit.is_none() {
            return None;
        }
        let (mime, _) = raster.or_else(|| litchi_ooxml_common::picture::svg_type(bytes))?;
        let hash = STANDARD.encode(Sha256::digest(bytes));
        let index = if let Some(&shared) = self.sources.get(&hash) {
            shared
        } else {
            let total = self.bytes + bytes.len() - credit.unwrap_or(0);
            if total > MAX_SOURCE {
                if credit.is_none() && raster.is_some() && total - self.unpaired <= MAX_SOURCE {
                    self.displaced = true;
                }
                return None;
            }
            if credit.is_none() && raster.is_none() {
                self.unpaired += bytes.len();
            }
            self.bytes += bytes.len();
            let index = self.images.len();
            self.sources.insert(hash, index);
            self.images.push(Image {
                uri: encode(bytes, mime),
                bytes: bytes.len(),
                uses: 0,
                preview: bytes != litchi_ooxml_common::picture::TRANSPARENT_PNG,
            });
            index
        };
        *slot = index;
        Some(index)
    }

    pub(crate) fn finish(
        &mut self,
        root: &super::Node<'_>,
        emit: &mut dyn FnMut(usize, String, &str, Option<&'static str>),
    ) {
        if self.pending.is_empty() {
            return;
        }
        let parts = root.picture_parts();
        for picture in std::mem::take(&mut self.pending) {
            let mut image = picture.image;
            let mut loss = None;
            let mut path = &picture.path;
            if let Some(vector) = &picture.vector {
                path = &vector.path;
                let old = &self.images[image];
                let credit = if old.uses == 1 { old.bytes } else { 0 };
                if let Some(new) = vector
                    .part
                    .as_ref()
                    .and_then(|name| self.source(parts.as_ref()?, name, Some(credit)))
                    .filter(|&new| new != image)
                {
                    loss = self.images[image].preview.then_some(PREVIEW);
                    self.images[image].uses -= 1;
                    self.bytes -= credit;
                    image = new;
                } else {
                    loss = Some(SOURCE);
                }
            }
            let src = &mut self.images[image].uri;
            let value = if src.starts_with("cid:") {
                src.clone()
            } else {
                std::mem::replace(src, format!("cid:{}", picture.path))
            };
            emit(picture.item, value, path, loss);
        }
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
