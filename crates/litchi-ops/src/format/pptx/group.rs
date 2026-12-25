//! `add --type group` puts drawings of a slide into a group, and the
//! `ungroup` property puts the members of a group back.
//!
//! `shapes` takes paths and numbers, separated by commas. A number counts
//! the drawings of the parent from the back, without the placeholders,
//! which cannot be in a group.
use std::borrow::Cow;

use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};

use super::node::{Item, is_content};
use super::spec::Kind;
use super::structure::error;
use super::write::request::Request;
use super::write::{Commit, canonical_noop, native_snapshot_budget, opened_edit_options};
use super::{Nav, Pptx};
use crate::path::PathArg;
use crate::target::{IntoTarget as _, TargetArg};
use crate::transaction::SemanticLimits;
use crate::value::{Scalar, ValueType};
use crate::{Code, NewNode, Placement, PropValue, Props, Result};

fn is_ungroup(key: &str) -> bool {
    key.eq_ignore_ascii_case("ungroup")
}

/// Whether the request dissolves the group.
fn ungroups(props: &Props<'_>) -> Result<Option<bool>> {
    let Some((name, value)) = props.iter().find(|(key, _)| is_ungroup(key.as_str())) else {
        return Ok(None);
    };
    value
        .with_coerced(ValueType::Bool, |value| match value {
            Some(Scalar::Bool(value)) => Ok(Some(value)),
            _ => Err(error(Code::InvalidValue, "ungroup is true or false")),
        })
        .map_err(|e| e.with_property_wire(name.as_str()))
}

/// A dissolved group has no properties left to set.
pub(super) fn admit(props: &Props<'_>) -> Result<()> {
    if ungroups(props)? == Some(true)
        && let Some((name, _)) = props.iter().find(|(key, _)| !is_ungroup(key.as_str()))
    {
        return Err(error(
            Code::UnsupportedProperty,
            "a group that is ungrouped cannot take another property",
        )
        .with_property_wire(name.as_str()));
    }
    Ok(())
}

fn invalid(message: &'static str) -> crate::Error {
    error(Code::InvalidValue, message).with_property_wire("shapes")
}

/// The references of a `shapes` value.
fn references<'v>(value: &'v PropValue<'_>) -> Vec<Cow<'v, str>> {
    match value {
        PropValue::List(items) => items.iter().map(|item| item.to_string().into()).collect(),
        PropValue::Text(text) => {
            // A name in a predicate can hold a comma.
            let mut depth = 0_usize;
            text.split(|c: char| {
                match c {
                    '[' => depth += 1,
                    ']' => depth = depth.saturating_sub(1),
                    _ => {},
                }
                c == ',' && depth == 0
            })
            .map(|item| item.trim().into())
            .filter(|item: &Cow<'_, str>| !item.is_empty())
            .collect()
        },
        other => vec![other.to_string().into()],
    }
}

impl Pptx {
    pub(super) fn add_group(
        &self,
        parent: PathArg<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let nav = Nav::new(self);
        let found = crate::path::resolve::get(&nav, &parent)?;
        let (slide, within) = match found.item() {
            Item::Slide(slide) => (slide.position, None),
            Item::Tree(tree) if tree.kind == Kind::Group => {
                let slide = tree.container.slide().ok_or_else(|| {
                    error(
                        Code::UnsupportedType,
                        "groups require a slide or a group of a slide as parent",
                    )
                })?;
                (slide, Some(tree.handle.clone()))
            },
            _ => {
                return Err(error(
                    Code::UnsupportedType,
                    "groups require a slide or a group of a slide as parent",
                ));
            },
        };
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "a group takes the place of its topmost member; use zorder to move it",
            ));
        }
        Request::for_add(Kind::Group, node.props(), limits)?;
        let mut frame = Props::new();
        let mut click = Props::new();
        let mut shapes = Vec::new();
        let mut title = None;
        for (key, value) in node.props().iter() {
            let name = key.as_str();
            if name.eq_ignore_ascii_case("shapes") {
                shapes = references(value);
            } else if name.eq_ignore_ascii_case("name") {
                let text = value
                    .with_coerced(ValueType::Text, |value| match value {
                        Some(Scalar::Text(text)) if !text.is_empty() => {
                            super::frame::identity(text, limits)
                        },
                        _ => Err(error(Code::InvalidValue, "a group name is not empty")),
                    })
                    .map_err(|e| e.with_property_wire(name))?;
                title = Some(text);
            } else if is_ungroup(name) {
                return Err(error(
                    Code::UnsupportedProperty,
                    "ungroup is for an existing group",
                )
                .with_property_wire(name));
            } else if super::links::is_click_key(name) {
                click.push(key.reborrow(), value.reborrow());
            } else if super::frame::owns(Kind::Group, name) {
                frame.push(key.reborrow(), value.reborrow());
            } else {
                return Err(
                    error(Code::UnsupportedProperty, "unsupported group property")
                        .with_property_wire(name),
                );
            }
        }
        let scene = self
            .slide_scene(slide as usize)?
            .ok_or_else(|| error(Code::PathNotFound, "the slide is missing"))?;
        let mut members = Vec::with_capacity(shapes.len());
        for reference in &shapes {
            let position = if let Ok(number) = reference.parse::<usize>() {
                let siblings = match &within {
                    Some(group) => group.children(),
                    None => scene.roots(),
                };
                number
                    .checked_sub(1)
                    .and_then(|at| {
                        siblings
                            .filter(|h| is_content(h) && h.view().placeholder().is_none())
                            .nth(at)
                    })
                    .ok_or_else(|| invalid("the parent has no drawing with this number"))?
                    .position()
            } else {
                let named = |e: crate::Error| e.with_property_wire("shapes");
                let path = crate::path::raw::path(&**reference).map_err(named)?;
                let member = crate::path::resolve::get(&nav, &path).map_err(named)?;
                match member.item() {
                    Item::Tree(tree)
                        if tree.container.slide() == Some(slide)
                            && tree.handle.parent().map(|h| h.position())
                                == within.as_ref().map(|h| h.position()) =>
                    {
                        tree.handle.position()
                    },
                    _ => return Err(invalid("a member must be a drawing of the parent")),
                }
            };
            if !members.contains(&position) {
                members.push(position);
            }
        }
        if members.len() < 2 {
            return Err(invalid(
                "shapes needs at least two different drawings, as numbers or paths",
            ));
        }
        let source = self.editable_owner_for_write()?;
        let base = super::smartart::eager(&source, self.0.ooxml_limits)?;
        let mut native =
            base.edit_with_options(opened_edit_options(native_snapshot_budget(limits)))?;
        let (id, position) = native
            .group_drawings(slide as usize, &members, title.as_deref())
            .map_err(|e| match e.refusal() {
                Some(reason) => {
                    error(Code::UnsupportedCapability, reason.reason()).with_property_wire("shapes")
                },
                None => crate::Error::from(e),
            })?;
        let mut commit = self.commit_native(source, native)?;
        let group = commit
            .after
            .slide_scene(slide as usize)?
            .and_then(|scene| scene.shape(position).ok().flatten())
            .filter(|h| h.view().id() == Some(id))
            .ok_or_else(|| error(Code::InternalError, "expected a new group"))?;
        let mut path = match &within {
            Some(_) => parent.path().clone().into_owned(),
            None => Path::from_steps([
                Step::new("slide").with(Predicate::Index(Position::new(slide as usize)))
            ]),
        };
        let ordinal = super::steps::ordinal(&group, Kind::Group) as usize;
        path.push(Step::new("group").with(Predicate::Index(Position::new(ordinal))))
            .map_err(|_| error(Code::OutOfRange, "the group path is too deep"))?;
        // A click and a frame of a group are separate requests.
        for props in [frame, click] {
            if !props.is_empty() {
                let next = commit
                    .after
                    .set_inner((&path).into_target()?, props, limits)?;
                commit = commit.then(next);
            }
        }
        Ok((commit, path))
    }

    /// Handle a request with `ungroup`, which [`admit`] has checked.
    pub(super) fn try_ungroup(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
        request: &Request,
    ) -> Result<Option<Commit>> {
        let Some((name, _)) = props.iter().find(|(key, _)| is_ungroup(key.as_str())) else {
            return Ok(None);
        };
        if super::write::request::target_kind(target) != Some(Kind::Group) {
            return Ok(None);
        }
        let named = |e: crate::Error| e.with_property_wire(name.as_str());
        if ungroups(props)? != Some(true) {
            let rest: Props<'_> = props
                .iter()
                .filter(|(key, _)| !is_ungroup(key.as_str()))
                .map(|(key, value)| (key.reborrow(), value.reborrow()))
                .collect();
            return if rest.is_empty() {
                canonical_noop(self, 1, native_snapshot_budget(limits))
            } else {
                self.set_admitted(target.clone(), rest, limits, request)
            }
            .map(Some);
        }
        let Some(path) = target.path() else {
            return Err(named(error(
                Code::UnsupportedProperty,
                "ungroup requires the path of one group",
            )));
        };
        let nav = Nav::new(self);
        let node = crate::path::resolve::get(&nav, path)?;
        let Item::Tree(tree) = node.item() else {
            return Ok(None);
        };
        let slide = tree.container.slide().ok_or_else(|| {
            named(error(
                Code::UnsupportedProperty,
                "only a group of a slide can be ungrouped",
            ))
        })?;
        let source = self.editable_owner_for_write()?;
        let base = super::smartart::eager(&source, self.0.ooxml_limits)?;
        let mut native =
            base.edit_with_options(opened_edit_options(native_snapshot_budget(limits)))?;
        native
            .ungroup_drawing(slide as usize, tree.handle.position())
            .map_err(|e| match e.refusal() {
                Some(reason) => named(error(Code::UnsupportedProperty, reason.reason())),
                None => crate::Error::from(e),
            })?;
        self.commit_native(source, native).map(Some)
    }
}
