//! Typed text-box additions through the native immutable edit.
use super::node::Item;
use super::spec::{Kind, SHAPE_WRITE_TABLE, ShapeSetter};
use super::structure::{bound, error};
use super::write::text::TextValues;
use super::write::{
    Commit, Proof, native_snapshot_budget, opened_edit_options, source_edit_options, validate_text,
};
use super::{Editable, Nav, Pptx};
use crate::path::PathArg;
use crate::registry::Operation;
use crate::transaction::{Error as TxError, LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, NewNode, Placement, Result};
use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};
use std::sync::Arc;

pub(super) struct Addition {
    pub(super) text: Option<String>,
    pub(super) name: Option<String>,
    pub(super) bounds: (i64, i64, i64, i64),
    pub(super) format: TextValues,
    pub(super) click: super::links::ClickInput,
}

impl Addition {
    pub(super) fn parse(node: &NewNode<'_>, limits: &SemanticLimits) -> Result<Self> {
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "text-box insertion currently supports end placement",
            )
            .with_suggestion("omit placement or use Placement::End"));
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        super::write::request::Request::for_add(Kind::Shape, node.props(), limits)?;
        let mut text = None;
        let mut name = None;
        let mut geometry = [None; 4];
        // Run and paragraph formatting of the new body (`size`, `bold`, ...).
        let mut format = TextValues::default();
        // The click action, written in the same native edit.
        let mut click = super::links::ClickInput::default();
        for (key, value) in node.props().iter() {
            let (_, entry) = SHAPE_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            let prepared = entry.prepare(Operation::Add, value, |setter, scalar| {
                match setter {
                    ShapeSetter::Name => {
                        let Some(Scalar::Text(value)) = scalar else {
                            unreachable!("shape name coercion")
                        };
                        name = Some(super::frame::identity(value, limits)?);
                    },
                    ShapeSetter::Text => {
                        if text.is_some() {
                            return Err(error(
                                Code::InvalidArgument,
                                "text was assigned more than once",
                            )
                            .with_property_wire("text"));
                        }
                        let value = match scalar {
                            Some(Scalar::Text(value)) => value,
                            None => "",
                            _ => unreachable!("text coercion"),
                        };
                        for segment in value.split('\u{b}') {
                            validate_text(segment)?;
                        }
                        let mut owned = String::new();
                        owned
                            .try_reserve_exact(value.len())
                            .map_err(|source| crate::Error::from(TxError::Allocation { source }))?;
                        owned.push_str(value);
                        text = Some(owned);
                    },
                    ShapeSetter::Format(setter) => {
                        if format.has(setter) {
                            return Err(error(
                                if matches!(setter, super::spec::TextSetter::Drawing(_)) {
                                    Code::InvalidValue
                                } else {
                                    Code::InvalidArgument
                                },
                                "a text property was assigned more than once",
                            )
                            .with_property_wire(key.as_str().to_owned()));
                        }
                        format.stage(setter, scalar, limits)?;
                    },
                    ShapeSetter::Click(key) => click.stage(key, scalar, limits)?,
                    setter => {
                        let (index, name) = match setter {
                            ShapeSetter::X => (0, "x"),
                            ShapeSetter::Y => (1, "y"),
                            ShapeSetter::Width => (2, "width"),
                            ShapeSetter::Height => (3, "height"),
                            _ => {
                                unreachable!("text, formatting and clicks are matched above")
                            },
                        };
                        if geometry[index].is_some() {
                            return Err(error(
                                Code::InvalidArgument,
                                "geometry was assigned more than once",
                            )
                            .with_property_wire(name));
                        }
                        let Some(Scalar::Length(value)) = scalar else {
                            unreachable!("geometry coercion")
                        };
                        geometry[index] = Some(value.emu());
                    },
                }
                Ok(())
            });
            prepared.map_err(|e| super::write::property_error(e, key.as_str()))?;
        }
        let required = |index: usize, name: &'static str| {
            geometry[index].ok_or_else(|| {
                error(
                    Code::MissingProperty,
                    "text boxes require explicit positive width and height",
                )
                .with_property_wire(name)
            })
        };
        let bounds = (
            geometry[0].unwrap_or(0),
            geometry[1].unwrap_or(0),
            required(2, "width")?,
            required(3, "height")?,
        );
        Ok(Self {
            text,
            name,
            bounds,
            format,
            click,
        })
    }
}

impl Pptx {
    pub(super) fn add_text_box(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        source: Editable,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let parent = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let Item::Slide(slide) = parent.item() else {
            return Err(error(
                Code::UnsupportedType,
                "text boxes require a slide parent",
            ));
        };
        let Addition {
            text,
            name,
            bounds,
            mut format,
            click,
        } = Addition::parse(&node, limits)?;
        let slide = slide.position as usize;
        // Validate the original shape graph, including the cached admission
        // path. Only the native result identifies the drawing we may edit.
        if let Some(revision) = &self.0.revision {
            revision
                .presentation()?
                .slide(slide)?
                .strict_shape_counts()?;
        } else {
            self.slide_scene(slide)?
                .ok_or_else(|| error(Code::PathNotFound, "slide parent is missing"))?;
        }
        let preset = format.take_geometry();
        let assignment = |shape| {
            [litchi_pptx::opened::TextAssignment::new(
                litchi_pptx::opened::TextTarget::Shape { shape },
                format.properties(),
            )]
        };
        let link = click.for_add(self.slides_in_catalog()?)?;
        let text = text.as_deref().unwrap_or("");
        let multiline = text.contains(['\n', '\u{b}']);
        let initial = if multiline { "" } else { text };
        let splice = link.is_none() && name.is_none() && !multiline && !format.edits_images(b"");
        let direct = match &source {
            // Multiline text uses the same paragraph writer as a shape text set.
            Editable::Source(package) if splice => {
                let mut edit = package
                    .edit_with_options(source_edit_options(native_snapshot_budget(limits)))
                    .map_err(super::write::native_error)?;
                let id = if let Some(preset) = preset {
                    edit.add_auto_shape(Position::new(slide), preset, initial, bounds)?
                } else {
                    edit.add_text_box(Position::new(slide), initial, bounds)?
                };
                let (scene_index, ordinal) =
                    edit.inserted_shape_location(Position::new(slide), id)?;
                if !format.is_empty() {
                    edit.set_text_properties(Position::new(slide), &assignment(scene_index))
                        .map_err(|e| {
                            super::write::request::spelled(
                                node.props(),
                                super::write::shape_error(e),
                            )
                        })?;
                }
                // A prior slide insertion can require a topology patch.
                // If the source editor cannot prove the new box's formatting
                // on an existing slide, use the same eager path as a named box.
                match edit.commit() {
                    Ok(commit) => Some((commit, ordinal, id)),
                    Err(e)
                        if self.0.revision.is_some()
                            && e.refusal().is_some_and(|r| {
                                r.kind() == litchi_core::edit::RefusalKind::UnsupportedOperation
                                    && r.operation() == "set_text_properties"
                            }) =>
                    {
                        None
                    },
                    Err(e) => return Err(e.into()),
                }
            },
            _ => None,
        };
        let (target, proof, after, ordinal, id) = if let Some((commit, ordinal, id)) = direct {
            let (target, patch) = commit.into_parts();
            let after = self.adopt_source(target.clone())?;
            (
                Editable::Source(target),
                Proof::Source(patch),
                after,
                ordinal,
                id,
            )
        } else {
            let package = super::smartart::eager(&source, self.0.ooxml_limits)?;
            let mut edit = package
                .edit_with_options(opened_edit_options(native_snapshot_budget(limits)))
                .map_err(super::write::native_error)?;
            let id = if let Some(preset) = preset {
                edit.add_auto_shape(Position::new(slide), preset, initial, bounds)?
            } else {
                edit.add_text_box(Position::new(slide), initial, bounds)?
            };
            let (scene_index, ordinal) = edit.inserted_shape_location(
                Position::new(slide),
                id,
                litchi_pptx::opened::InsertedKind::Shape,
            )?;
            if multiline {
                edit.set_shape_text(slide, scene_index.get(), text)?;
            }
            if !format.is_empty() {
                edit.set_text_properties(Position::new(slide), &assignment(scene_index))
                    .map_err(|e| {
                        super::write::request::spelled(node.props(), super::write::shape_error(e))
                    })?;
            }
            if let Some(name) = &name {
                edit.set_shape_name(slide, scene_index.get(), name)?;
            }
            if let Some(link) = &link {
                let _ = edit.set_shape_hyperlink(slide, scene_index.get(), Some(link))?;
            }
            let (target, patch) = if splice {
                self.commit_splice(edit)
            } else {
                edit.commit()
            }?
            .into_parts();
            let target = Arc::new(target);
            let after = self.adopt_eager(Arc::clone(&target));
            (
                Editable::Eager(target),
                Proof::Eager(patch),
                after,
                ordinal,
                id,
            )
        };
        let path = Path::from_steps([
            Step::new("slide").with(Predicate::Index(Position::new(slide))),
            Step::new("shape").with(Predicate::Index(ordinal)),
        ]);
        after.verify_inserted_drawing(&path, Kind::Shape, id, 0)?;
        Ok((
            Commit::new(
                after,
                source,
                target,
                proof,
                1 + usize::from(multiline)
                    + usize::from(!format.is_empty())
                    + usize::from(link.is_some())
                    + usize::from(name.is_some()),
            ),
            path,
        ))
    }
}
