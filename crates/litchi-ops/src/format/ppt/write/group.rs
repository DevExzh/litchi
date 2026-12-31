//! Group and ungroup direct slide drawings, using the same member
//! references and stacking convention as PPTX.
use super::{
    Code, Error, FileFormat, Kind, Nav, Node, Placement, Position, Ppt, Props, Result, Scalar,
    SemanticLimits, WriteCommit, add_shape, admit_structural_targets, authored_charge,
    finish_commit, identity_commit, invalid_geometry, stage_structural, unsupported_target,
};
use crate::{NewNode, value::ValueType};
use std::error::Error as _;

fn unsupported(key: &str, reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason)
        .with_property_wire(key)
        .with_format(FileFormat::Ppt)
}

fn named(key: &str, error: Error) -> Error {
    if error.code() == Code::UnsupportedCapability
        && error.source().is_some_and(|s| {
            matches!(
                s.downcast_ref::<litchi_ppt::package::edit::Error>(),
                Some(litchi_ppt::package::edit::Error::Native(
                    litchi_ppt::slide_order::Error::Refused(
                        litchi_ppt::slide_order::Refusal::UnsupportedElement { .. }
                            | litchi_ppt::slide_order::Refusal::GroupAdjustment { .. }
                            | litchi_ppt::slide_order::Refusal::NewerPreset { .. }
                    )
                ))
            )
        })
    {
        Error::new(Code::UnsupportedProperty, error.message().to_owned())
            .with_format(FileFormat::Ppt)
            .with_property_wire(key)
    } else {
        error.with_property_wire(key)
    }
}

pub(super) fn add(
    file: &Ppt,
    parent: &Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let slide = parent
        .slide()
        .filter(|_| parent.element() == Kind::Slide)
        .ok_or_else(|| unsupported_target("group drawings directly on a PPT slide"))?;
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(unsupported_target(
            "a group takes the place of its frontmost drawing. Use zorder to move it",
        ));
    }
    authored_charge(node.props(), 1, limits)?;
    let mut shapes = None;
    let mut name = None;
    for (key, value) in node.props().iter() {
        let key = key.as_str();
        if key.eq_ignore_ascii_case("shapes") {
            if shapes.replace((key, value)).is_some() {
                return Err(invalid_geometry("specify shapes once").with_property_wire(key));
            }
        } else if key.eq_ignore_ascii_case("name") {
            let text = value.to_string();
            if name.is_some()
                || text.is_empty()
                || text.contains('\0')
                || text.encode_utf16().count() > 32767
            {
                return Err(invalid_geometry(
                    "use one nonempty group name of at most 32767 UTF-16 units without NUL",
                )
                .with_property_wire(key));
            }
            name = Some(text);
        } else {
            return Err(unsupported(
                key,
                "create the group with shapes and an optional name",
            ));
        }
    }
    let (key, value) = shapes
        .ok_or_else(|| invalid_geometry("specify shapes to group").with_property_wire("shapes"))?;
    let refs = crate::format::group_space::references(value);
    admit_structural_targets(refs.len(), limits)?;
    let page = file
        .reader()?
        .slide_at(slide.get())?
        .ok_or_else(|| unsupported_target("missing PPT slide"))?;
    let drawings = page.shapes()?;
    let numbers: Vec<_> = drawings
        .iter()
        .enumerate()
        .filter_map(|(i, s)| s.as_placeholder().is_none().then_some(Position::new(i)))
        .collect();
    let mut positions = Vec::with_capacity(refs.len());
    let invalid = || {
        invalid_geometry("shapes needs at least two different direct drawings of this slide, as paths or numbers").with_property_wire(key)
    };
    for item in refs {
        let position = if let Ok(n) = item.parse::<usize>() {
            n.checked_sub(1)
                .and_then(|i| numbers.get(i).copied())
                .ok_or_else(|| {
                    invalid_geometry("the parent has no drawing with this number")
                        .with_property_wire(key)
                })?
        } else {
            let path = crate::path::raw::path(&*item).map_err(|e| e.with_property_wire(key))?;
            let member = crate::path::resolve::get(&Nav::new(file), &path)
                .map_err(|e| e.with_property_wire(key))?;
            if !matches!(
                member.element(),
                Kind::Shape
                    | Kind::Connector
                    | Kind::Picture
                    | Kind::Group
                    | Kind::Table
                    | Kind::Chart
                    | Kind::Ole
                    | Kind::Audio
                    | Kind::Video
                    | Kind::Media
                    | Kind::Placeholder
            ) {
                return Err(invalid());
            }
            member
                .native_shape_target()
                .filter(|t| t.slide() == slide)
                .ok_or_else(invalid)?
                .shape()
        };
        positions.push(position);
    }
    positions.sort_unstable();
    if positions.len() < 2 || positions.windows(2).any(|p| p[0] == p[1]) {
        return Err(invalid());
    }
    let mut id = 0;
    let native = stage_structural(file, 1, limits, |edit| {
        id = edit.group_drawings(slide, &positions, name)?;
        Ok(())
    })
    .map_err(|e| named(key, e))?;
    let commit = finish_commit(file, native, limits)?;
    let page = commit
        .after
        .reader()?
        .slide_at(slide.get())?
        .ok_or_else(invalid)?;
    let ordinal = page
        .shapes()?
        .iter()
        .filter_map(|s| s.as_group())
        .position(|g| g.id() == id && g.children().len() == positions.len())
        .ok_or_else(|| {
            unsupported_target("the PPT group did not reopen with every selected member")
        })?;
    Ok((commit, add_shape::path(slide, Kind::Group, ordinal)))
}

pub(super) fn ungroup(
    file: &Ppt,
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
    budget: usize,
) -> Result<WriteCommit> {
    let mut keys = props
        .iter()
        .filter(|(k, _)| k.eq_ignore_ascii_case("ungroup"));
    let Some((key, value)) = keys.next() else {
        return Err(invalid_geometry("missing ungroup value"));
    };
    let key = key.as_str();
    if keys.next().is_some() {
        return Err(invalid_geometry("specify ungroup once").with_property_wire(key));
    }
    let requested = value
        .with_coerced(ValueType::Bool, |v| match v {
            Some(Scalar::Bool(b)) => Ok(b),
            _ => Err(invalid_geometry("ungroup is true or false")),
        })
        .map_err(|e| e.with_property_wire(key))?;
    let [node] = nodes else {
        return Err(unsupported(key, "ungroup one PPT group at a time"));
    };
    let Some(target) = node
        .native_shape_target()
        .filter(|_| node.element() == Kind::Group)
    else {
        return Err(unsupported(key, "ungroup a group directly on the slide"));
    };
    if props.len() > 1 {
        return Err(unsupported(
            key,
            "set ungroup separately from changes to the group",
        ));
    }
    if !requested {
        return identity_commit(file, limits, budget);
    }
    let id = node
        .shape()
        .ok_or_else(|| unsupported_target("missing PPT group"))?
        .id();
    let native = stage_structural(file, 1, limits, |edit| edit.ungroup(target.slide(), id))
        .map_err(|e| named(key, e))?;
    finish_commit(file, native, limits)
}
