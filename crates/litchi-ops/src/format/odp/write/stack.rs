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
pub(crate) fn effective(
    objects: &mut dyn Iterator<Item = &Object>,
    added: &[Option<u32>],
) -> Vec<usize> {
    let mut free = Vec::new();
    let mut indexed = Vec::new();
    let indices = objects.map(|o| o.z_index().and_then(|v| v.trim().parse::<u32>().ok()));
    for (i, z) in indices.chain(added.iter().copied()).enumerate() {
        if let Some(z) = z {
            indexed.push((z as usize, i));
        } else {
            free.push(i);
        }
    }
    let len = indexed.len() + free.len();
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

pub(super) fn reorder(page: usize, order: Vec<usize>, changes: &mut Vec<Change>) {
    if !order.iter().copied().eq(0..order.len()) {
        changes.push(Change::Reorder { page, order });
    }
}

/// Put both the containing list and each group's members in XML order
/// before removing wrappers. An inner list must be rewritten before its
/// outer group moves. Lists at the same depth can share a splice.
pub(super) fn normalize(scene: &super::Scene, xml: &str, plan: &mut super::Plan) {
    use std::collections::HashMap;
    let mut requested = std::mem::take(&mut plan.cell_text);
    let mut positions = HashMap::new();
    let mut levels = Vec::new();
    for change in &requested {
        let object = match change {
            Change::Ungroup { object } | Change::RemoveObject { object } => object,
            Change::SwapObjects { first, .. } => first,
            _ => continue,
        };
        let mut parent = object.clone();
        parent.path.pop();
        let inner = matches!(change, Change::Ungroup { .. }).then_some(object);
        for list in std::iter::once(&parent).chain(inner) {
            if positions.contains_key(list) {
                continue;
            }
            let objects = siblings(scene, list);
            let mut inverse = Vec::new();
            if objects.iter().any(|o| o.z_index().is_some())
                && (inner.is_some() || scene.can_reorder(xml, objects))
            {
                let order = effective(&mut objects.iter(), &[]);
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
                    let depth = list.path.len();
                    if levels.len() <= depth {
                        levels.resize_with(depth + 1, Vec::new);
                    }
                    levels[depth].push((list.clone(), order));
                }
            }
            positions.insert(list.clone(), inverse);
        }
    }
    let remap = |object: &mut ObjectRef| {
        let mut list = object.clone();
        while let Some(i) = list.path.pop() {
            if let Some(&slot) = positions.get(&list).and_then(|p| p.get(i)) {
                object.path[list.path.len()] = slot;
            }
        }
    };
    for change in &mut requested {
        match change {
            Change::Ungroup { object } | Change::RemoveObject { object } => remap(object),
            Change::SwapObjects { first, second } => {
                remap(first);
                remap(second);
            },
            _ => {},
        }
    }
    for lists in levels.into_iter().rev() {
        if !lists.is_empty() {
            plan.changes.push(Change::ReorderLists(lists));
        }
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
    let objects = file.scene()?.pages()[page].objects();
    let mut edits = Vec::new();
    for (slot, &i) in order.iter().enumerate() {
        // A plain group can occupy the gap between its indexed neighbors.
        // Giving it an index needlessly rewrites its producer's opening tag.
        let o = &objects[i];
        if o.z_index().is_some() || !matches!(o.kind(), litchi_odp::scene::ObjectKind::Group) {
            edits.push(index(page, slot, Some(slot as u32)));
        }
    }
    write(file, page, order, &[], edits, limits)
}

pub(super) fn swap(
    file: &Odp,
    first: &ObjectRef,
    second: &ObjectRef,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let mut plan = super::Plan {
        cell_text: vec![Change::SwapObjects {
            first: first.clone(),
            second: second.clone(),
        }],
        ..Default::default()
    };
    if first != second {
        normalize(file.scene()?, file.content_xml()?, &mut plan);
    }
    super::commit_scene(file, &plan.cell_text, &plan.changes, limits)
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
            if objects.iter().any(|o| o.z_index().is_some())
                && scene.can_reorder(file.content_xml()?, objects)
            {
                let mut order = effective(&mut objects.iter(), &[]);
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

/// Inserting a drawing must not change the relative order of the old
/// siblings. Resolve the new slot separately because adding a missing
/// index can change how Impress interprets every gap in the old list.
pub(super) fn insertion(
    scene: &super::Scene,
    xml: &str,
    page: usize,
    objects: &[Object],
    z: Option<u32>,
) -> (Vec<usize>, Vec<Change>, usize) {
    let n = objects.len();
    if z.is_none() && !objects.iter().any(|o| o.z_index().is_some())
        || !scene.can_reorder(xml, objects)
    {
        let mut edits = Vec::new();
        if z.is_some() {
            edits.push(index(page, n, z));
        }
        return (Vec::new(), edits, n);
    }
    let mut order = effective(&mut objects.iter(), &[]);
    let after = effective(&mut objects.iter(), &[z]);
    if z.is_none() && order.iter().copied().eq(0..n) && after.iter().copied().eq(0..=n) {
        return (Vec::new(), Vec::new(), n);
    }
    let position = if z.is_some() {
        after
            .iter()
            .position(|&i| i == n)
            .expect("inserted drawing")
    } else {
        n
    };
    order.insert(position, n);
    let mut edits = Vec::new();
    for (slot, &i) in order.iter().enumerate() {
        if let Some(pivot) = z {
            let rank = if slot < position {
                (slot as u32).min(pivot)
            } else {
                pivot.saturating_add((slot - position) as u32)
            };
            edits.push(index(page, slot, Some(rank)));
        } else if i != n && objects[i].z_index().is_some() {
            edits.push(index(page, slot, None));
        }
    }
    (order, edits, position)
}

pub(super) fn add(
    parent: &super::Node<'_>,
    page: usize,
    kind: super::Kind,
    insert: &[Change],
    z: Option<u32>,
    link: Option<&str>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let file = parent.file();
    let objects = parent.scene().pages()[page].objects();
    let n = objects.len();
    let (order, mut edits, position) =
        insertion(parent.scene(), file.content_xml()?, page, objects, z);
    let ordinal = if order.is_empty() {
        objects
            .iter()
            .filter(|o| super::object_kind(o) == kind)
            .count()
    } else {
        order[..position]
            .iter()
            .filter(|&&i| super::object_kind(&objects[i]) == kind)
            .count()
    };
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
