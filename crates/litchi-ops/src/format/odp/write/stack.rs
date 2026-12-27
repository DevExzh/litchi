//! Placement of slides and drawing objects.
use super::{
    Change, Code, Error, FileFormat, Item, Nav, Odp, PathArg, Placement, Position, Result, Scope,
    SemanticLimits, WriteCommit, commit_changes, out_of_range, unsupported_target,
};

use litchi_odp::scene::{Object, ObjectRef};

/// Back to front among the direct children of one slide or group.
/// Impress treats missing and negative indices alike. It keeps XML order
/// when the explicit indices are nondecreasing and start at or above the
/// number of unindexed children (even if the two kinds are interleaved).
/// Otherwise it fills gaps before each sorted index from the unindexed
/// children in XML order. Ties keep their original order.
pub(crate) fn effective(objects: &[Object], added: Option<u32>) -> Vec<usize> {
    let len = objects.len() + usize::from(added.is_some());
    let mut free = Vec::new();
    let mut indexed = Vec::new();
    for i in 0..len {
        let z = match objects.get(i) {
            Some(o) => o.z_index().and_then(|v| v.trim().parse::<u32>().ok()),
            None => added,
        };
        if let Some(z) = z {
            indexed.push((z as usize, i));
        } else {
            free.push(i);
        }
    }
    if indexed.is_empty() {
        return free;
    }
    if indexed[0].0 >= free.len() && indexed.is_sorted() {
        return (0..len).collect();
    }
    indexed.sort_unstable();
    let mut order = Vec::with_capacity(len);
    let mut free = free.into_iter();
    for (z, i) in indexed {
        order.extend(free.by_ref().take(z.saturating_sub(order.len())));
        order.push(i);
    }
    order.extend(free);
    order
}

pub(super) fn index(page: usize, position: usize, z: Option<u32>) -> Change {
    Change::SetAttribute {
        object: ObjectRef::new(page, position),
        attribute: super::Attribute::ZIndex,
        value: z.map(|v| v.to_string()),
    }
}

// Reorder whole source ranges independently from start-tag edits. Group
// membership changes the number of slots, so use XML order alone there.
pub(super) fn write(
    file: &Odp,
    page: usize,
    order: Vec<usize>,
    insert: &[Change],
    mut edits: Vec<Change>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let mut changes = Vec::new();
    reorder(page, order, &mut changes);
    changes.append(&mut edits);
    super::commit_scene(file, insert, &changes, limits)
}

fn reorder(page: usize, order: Vec<usize>, changes: &mut Vec<Change>) {
    if !order.iter().copied().eq(0..order.len()) {
        changes.push(Change::Reorder { page, order });
    }
}

/// Put both the containing list and each group's members in XML order
/// before removing wrappers. An inner list must be rewritten before its
/// outer group moves. Lists at the same depth can share a splice.
pub(super) fn promote(scene: &super::Scene, plan: &mut super::Plan) {
    use std::collections::HashMap;
    let mut requested = std::mem::take(&mut plan.cell_text);
    let mut positions = HashMap::new();
    let mut levels = std::collections::BTreeMap::new();
    for change in &requested {
        let Change::Ungroup { object } = change else {
            continue;
        };
        let mut parent = object.clone();
        parent.path.pop();
        for list in [object, &parent] {
            if positions.contains_key(list) {
                continue;
            }
            let objects = siblings(scene, list);
            let mut inverse = Vec::new();
            if objects.iter().any(|o| o.z_index().is_some()) {
                let order = effective(objects, None);
                inverse.resize(objects.len(), 0);
                for (slot, &i) in order.iter().enumerate() {
                    inverse[i] = slot;
                    if objects[i].z_index().is_some() {
                        let mut child = list.clone();
                        child.path.push(i);
                        plan.cell_text.push(Change::SetAttribute {
                            object: child,
                            attribute: super::Attribute::ZIndex,
                            value: None,
                        });
                    }
                }
                if !order.iter().copied().eq(0..order.len()) {
                    levels
                        .entry(list.path.len())
                        .or_insert_with(Vec::new)
                        .push((list.clone(), order));
                }
            }
            positions.insert(list.clone(), inverse);
        }
    }
    for change in &mut requested {
        if let Change::Ungroup { object } = change {
            let mut list = object.clone();
            while let Some(i) = list.path.pop() {
                if let Some(&slot) = positions.get(&list).and_then(|p| p.get(i)) {
                    object.path[list.path.len()] = slot;
                }
            }
        }
    }
    for lists in levels.into_values().rev() {
        plan.changes.push(Change::ReorderLists(lists));
    }
    plan.changes.extend(requested);
}

fn siblings<'a>(scene: &'a super::Scene, parent: &ObjectRef) -> &'a [Object] {
    if parent.path.is_empty() {
        scene.pages()[parent.page].objects()
    } else {
        scene.object(parent).expect("resolved parent").children()
    }
}

fn move_drawings(
    file: &Odp,
    page: usize,
    order: Vec<usize>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let edits = (0..order.len())
        .map(|slot| index(page, slot, Some(slot as u32)))
        .collect();
    write(file, page, order, &[], edits, limits)
}

pub(super) fn swap(
    file: &Odp,
    first: &ObjectRef,
    second: &ObjectRef,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let objects = file.scene()?.pages()[first.page].objects();
    if first.path.len() == 1 && objects.iter().any(|o| o.z_index().is_some()) {
        let mut order = effective(objects, None);
        let locate = |i| {
            order
                .iter()
                .position(|&n| n == i)
                .expect("resolved drawing")
        };
        let (a, b) = (locate(first.path[0]), locate(second.path[0]));
        order.swap(a, b);
        return move_drawings(file, first.page, order, limits);
    }
    commit_changes(
        file,
        &[Change::SwapObjects {
            first: first.clone(),
            second: second.clone(),
        }],
        limits,
    )
}

/// Move a slide, or a top-level object within its slide's z-order.
pub(crate) fn move_to_with_limits<'p, 'q>(
    file: &Odp,
    path: PathArg<'p>,
    placement: Placement<'q>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.package()?;
    let nav = Nav::new(file);
    let node = crate::path::resolve::get(&nav, &path)?;
    let scene = file.scene()?;
    let change = match node.item() {
        Item::Slide(page) => {
            let count = scene.pages().len();
            let to = destination(file, *page, count, &placement, None, &[])?;
            Change::MovePage { page: *page, to }
        },
        Item::Object(object, _) if object.scope == Scope::Page && object.path.len() == 1 => {
            let objects = scene.pages()[object.page].objects();
            if objects.iter().any(|o| o.z_index().is_some()) {
                let mut order = effective(objects, None);
                let from = order
                    .iter()
                    .position(|&i| i == object.path[0])
                    .expect("resolved drawing");
                let to = destination(
                    file,
                    from,
                    order.len(),
                    &placement,
                    Some(object.page),
                    &order,
                )?;
                let moved = order.remove(from);
                order.insert(to, moved);
                return move_drawings(file, object.page, order, limits);
            }
            let to = destination(
                file,
                object.path[0],
                objects.len(),
                &placement,
                Some(object.page),
                &[],
            )?;
            Change::MoveObject {
                object: object.clone(),
                to,
            }
        },
        _ => {
            return Err(unsupported_target(
                "ODP move supports slides and top-level slide objects",
            ));
        },
    };
    commit_changes(file, &[change], limits)
}

fn destination(
    file: &Odp,
    from: usize,
    count: usize,
    placement: &Placement<'_>,
    page: Option<usize>,
    order: &[usize],
) -> Result<usize> {
    let last = count.saturating_sub(1);
    let anchor = |path: &PathArg<'_>| -> Result<usize> {
        let node = crate::path::resolve::get(&Nav::new(file), path)?;
        match (node.item(), page) {
            (Item::Slide(page), None) => Ok(*page),
            (Item::Object(object, _), Some(page))
                if object.page == page && object.scope == Scope::Page && object.path.len() == 1 =>
            {
                Ok(order
                    .iter()
                    .position(|&i| i == object.path[0])
                    .unwrap_or(object.path[0]))
            },
            _ => Err(Error::new(
                Code::UnsupportedType,
                "the ODP move anchor is not a sibling of the moved element",
            )
            .with_format(FileFormat::Odp)),
        }
    };
    let to = match placement {
        Placement::Start => 0,
        Placement::End => last,
        Placement::Position(position) => position.get(),
        Placement::Before(path) => {
            let anchor = anchor(path)?;
            if from < anchor { anchor - 1 } else { anchor }
        },
        Placement::After(path) => {
            let anchor = anchor(path)?;
            if from <= anchor { anchor } else { anchor + 1 }
        },
        Placement::Into(_, position) => position.map_or(last, Position::get),
    };
    if to >= count {
        return Err(out_of_range("the ODP move position is outside its parent"));
    }
    Ok(to)
}

/// A dump appends all attachment targets before its connectors. Retain
/// their positional references until the replay has resolved the endpoints.
pub(super) fn add(
    parent: &super::Node<'_>,
    page: usize,
    kind: super::Kind,
    insert: &[Change],
    z: Option<u32>,
    link: Option<&str>,
    replay: bool,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let file = parent.file();
    let objects = parent.scene().pages()[page].objects();
    let n = objects.len();
    let mut edits = Vec::new();
    let mut order = Vec::new();
    let mut position = n;
    let mut ordinal = objects
        .iter()
        .filter(|o| super::object_kind(o) == kind)
        .count();
    if !replay && (z.is_some() || objects.iter().any(|o| o.z_index().is_some())) {
        order = effective(objects, z);
        if z.is_none() {
            order.push(n);
        }
        position = order
            .iter()
            .position(|i| *i == n)
            .expect("inserted drawing");
        ordinal = order[..position]
            .iter()
            .filter(|&&i| super::object_kind(&objects[i]) == kind)
            .count();
        for (slot, &i) in order.iter().enumerate() {
            if i == n {
                if z.is_none() {
                    let top = objects
                        .iter()
                        .filter_map(|o| o.z_index()?.trim().parse::<u32>().ok())
                        .max()
                        .unwrap_or_default();
                    edits.push(index(page, slot, Some(top.saturating_add(1).max(n as u32))));
                }
            } else if objects[i].z_index().is_none() && slot != i {
                edits.push(index(page, slot, Some(i as u32)));
            }
        }
    }
    if kind == super::Kind::Connector
        && let Some(z) = z
    {
        edits.push(index(page, position, Some(z)));
    }
    if let Some(link) = link {
        let mut click = super::shape_click_change(file, &ObjectRef::new(page, n), link)?;
        if let Change::SetShapeClick { object, .. } = &mut click {
            object.path[0] = position;
        }
        edits.push(click);
    }
    let commit = write(file, page, order, insert, edits, limits)?;
    Ok((commit, super::drawing_path(parent, kind, ordinal)))
}
