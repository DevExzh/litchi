//! Resolve a group's members before changing any of their positions.
use super::{
    Change, Kind, Node, Odp, Placement, SemanticLimits, WriteCommit, admit, connector,
    drawing_path, stack,
};
use crate::{Code, Error, NewNode, Result};
use litchi_odp::scene::ObjectKind;

pub(super) fn addition(
    file: &Odp,
    page: usize,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<Change> {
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
    let mut change = addition(file, page, node, limits)?;
    let Change::Group { members, .. } = &mut change else {
        unreachable!("group addition")
    };
    let objects = file.scene()?.pages()[page].objects();
    let placement = node.placement().filter(|p| !matches!(p, Placement::End));
    let shared = objects.iter().any(|o| o.shared_link_members().is_some());
    let normalize =
        shared || placement.is_some() || parent.scene().can_reorder(file.content_xml()?, objects);
    let mut order = if normalize {
        stack::effective(&mut objects.iter(), &[])
    } else {
        (0..objects.len()).collect()
    };
    let mut before = Vec::new();
    let mut positions = vec![0; objects.len()];
    for (rank, &i) in order.iter().enumerate() {
        positions[i] = rank;
        if normalize && objects[i].z_index().is_some() {
            // Explicit positions belong to the old list. Both the new group
            // and its members will now use their own XML order.
            before.push(stack::index(page, i, None));
        }
    }
    for i in members.iter_mut() {
        *i = positions[*i];
    }
    members.sort_unstable();
    // The group normally replaces the last member. Keep that splice when
    // the requested gap agrees, including across opaque drawing links.
    let natural = members[members.len() - 1] + 1 - members.len();
    let at = placement
        .map(|p| stack::slot(file, page, p, &order, members))
        .transpose()?
        .unwrap_or(natural);
    if at != natural || shared {
        // Bring the members together at the requested gap before the
        // native group splice replaces them with a single drawing.
        let mut block = Vec::with_capacity(members.len());
        order.retain(|&i| {
            if members.get(block.len()) == Some(&positions[i]) {
                block.push(i);
                false
            } else {
                true
            }
        });
        order.splice(at..at, block);
        for (rank, member) in members.iter_mut().enumerate() {
            *member = at + rank;
        }
    }
    if shared && let Some(ranks) = stack::keep_links(objects, &mut order, at..at + members.len())? {
        // The unindexed new group fills the gap between its siblings.
        before.clear();
        for (slot, &i) in order.iter().enumerate() {
            if slot < at {
                before.push(stack::index(page, i, Some(ranks[i] as u32)));
            } else if slot >= at + members.len() {
                before.push(stack::index(
                    page,
                    i,
                    Some((ranks[i] + 1 - members.len()) as u32),
                ));
            } else if objects[i].z_index().is_some() {
                before.push(stack::index(page, i, None));
            }
        }
    }
    let ordinal = order[..members[members.len() - 1]]
        .iter()
        .enumerate()
        .filter(|(rank, i)| {
            objects[**i].kind() == ObjectKind::Group && members.binary_search(rank).is_err()
        })
        .count();
    let commit = stack::write(file, page, order, &before, vec![change], limits)?;
    Ok((commit, drawing_path(parent, Kind::Group, ordinal)))
}
