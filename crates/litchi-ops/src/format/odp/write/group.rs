//! Resolve a group's members before changing any of their positions.
use super::{
    Change, Kind, Node, Odp, Placement, SemanticLimits, WriteCommit, admit, commit_changes,
    connector, drawing_path, unsupported_target,
};
use crate::{Code, Error, NewNode, Result};
use litchi_odp::scene::ObjectKind;

pub(super) fn addition(
    file: &Odp,
    page: usize,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<Change> {
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(unsupported_target(
            "a group replaces its last member in drawing order",
        ));
    }
    let values = admit(file, None, Kind::Group, node.props(), limits)?;
    let text = values.members.ok_or_else(|| {
        Error::new(Code::MissingProperty, "a group needs shapes").with_property_wire("shapes")
    })?;
    let drawings = file.scene()?.pages()[page].objects();
    let wire = node
        .props()
        .iter()
        .find(|(key, _)| key.eq_ignore_ascii_case("shapes"))
        .map_or("shapes", |(key, _)| key.as_str());
    let invalid = || {
        Error::new(
            Code::InvalidValue,
            "supply at least two distinct drawing positions or paths on this slide",
        )
        .with_property_wire(wire)
    };
    let mut members = Vec::new();
    // A predicate in a path can contain a comma.
    let mut depth = 0usize;
    for item in text.split(|c| {
        match c {
            '[' => depth += 1,
            ']' => depth = depth.saturating_sub(1),
            _ => {},
        }
        c == ',' && depth == 0
    }) {
        if members.len() >= drawings.len() {
            return Err(invalid());
        }
        members.push(connector::resolve(file, drawings, page, item.trim()).ok_or_else(invalid)?);
    }
    members.sort_unstable();
    if members.len() < 2 || members.windows(2).any(|pair| pair[0] == pair[1]) {
        return Err(invalid());
    }
    if !file.scene()?.can_reparent(
        file.content_xml()?,
        &mut members.iter().map(|&i| &drawings[i]),
    ) {
        return Err(super::add_property(
            wire,
            "grouping would change a drawing hyperlink or animation",
        ));
    }
    Ok(Change::Group {
        page,
        members,
        name: values.name,
    })
}

pub(super) fn add(
    file: &Odp,
    parent: &Node<'_>,
    page: usize,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let change = addition(file, page, node, limits)?;
    let Change::Group { members, .. } = &change else {
        unreachable!("group addition")
    };
    let ordinal = file.scene()?.pages()[page]
        .objects()
        .iter()
        .enumerate()
        .take(members[members.len() - 1])
        .filter(|(i, o)| o.kind() == ObjectKind::Group && members.binary_search(i).is_err())
        .count();
    let edit = commit_changes(file, &[change], limits)?;
    Ok((edit, drawing_path(parent, Kind::Group, ordinal)))
}
