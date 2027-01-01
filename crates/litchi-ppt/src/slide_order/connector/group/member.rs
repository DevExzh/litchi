//! A member's box is in the child space of its immediate group. Refit
//! each ancestor from the inside out, keeping its transform on the other
//! members fixed, including when the centre moves under a turn or mirror.
use super::{ROOT, ambiguous, blank, fixed, identity, records, wire};
use crate::odraw::{self, ShapeExt as _, prop::Id};
use crate::shapes::{
    GroupTransform, ShapeEnum,
    shape_enum::{GroupShape, TableShape},
};
use crate::slide_order::{DrawingChange, Result, Transaction, objects, stacking};
use crate::{Anchor, client_anchor::Data, text_edit::Target};
use std::collections::BTreeSet;

fn header(record: &[u8]) -> Result<&[u8]> {
    if wire::record_type(record)? == 0xf003 {
        return wire::children(record)?
            .next()
            .transpose()?
            .ok_or_else(ambiguous);
    }
    Ok(record)
}

fn anchor_field(record: &[u8]) -> Result<&[u8]> {
    let header = header(record)?;
    let a = blank::find_nested(header, &[0xf00f])?;
    let b = blank::find_nested(header, &[0xf010])?;
    a.xor(b).ok_or_else(ambiguous)
}

fn anchor(record: &[u8]) -> Result<Anchor> {
    Ok(Anchor::new(Data::parse(
        wire::payload(anchor_field(record)?)?,
        &Default::default(),
    )?))
}

fn rect(a: Anchor) -> [f64; 4] {
    [
        f64::from(a.left()),
        f64::from(a.top()),
        a.width() as f64,
        a.height() as f64,
    ]
}

pub(super) fn stored([x, y, w, h]: [f64; 4], angle: i32) -> Result<Anchor> {
    let edges = if Anchor::is_transposed(angle) {
        let offset = (w - h) / 2.;
        let [[l, r], [t, b]] = super::super::geometry::transposable([
            [x + offset, x + w - offset],
            [y - offset, y + h + offset],
        ]);
        [l, t, r, b]
    } else {
        [x, y, x + w, y + h].map(f64::round)
    };
    if edges
        .iter()
        .any(|v| !(i32::MIN as f64..=i32::MAX as f64).contains(v))
    {
        return Err(fixed(
            "the requested group frame exceeds the PPT coordinate range",
        ));
    }
    let [l, t, r, b] = edges.map(|v| v as i32);
    Ok(Anchor::full(l, t, r, b)?)
}

fn patch(record: &[u8], a: Anchor, space: Option<Anchor>) -> Result<Vec<u8>> {
    let before = header(record)?;
    let field = anchor_field(before)?;
    // A child anchor has a fixed-width payload. Changing just those
    // coordinates keeps PowerPoint's alternate preset and its handles.
    if space.is_none() && wire::record_type(field)? == 0xf00f {
        let payload = wire::payload(field)?;
        if payload.len() != 16 {
            return Err(ambiguous());
        }
        let start = payload.as_ptr() as usize - record.as_ptr() as usize;
        let mut out = record.to_vec();
        out[start..start + 16].copy_from_slice(&a.data().to_bytes());
        return Ok(out);
    }
    let mut updated = objects::filter(before, &mut |r| {
        let ty = wire::record_type(r)?;
        let mut rect = match ty {
            0xf009 if space.is_some() => space.ok_or_else(ambiguous)?,
            0xf00f | 0xf010 => a,
            _ => return Ok(None),
        };
        if ty == 0xf010
            && r.len() == 16
            && let [Ok(l), Ok(t), Ok(r), Ok(b)] =
                [a.left(), a.top(), a.right(), a.bottom()].map(i16::try_from)
        {
            rect = Anchor::small(l, t, r, b)?;
        }
        Ok(Some(wire::rebuild(r, &rect.data().to_bytes())?))
    })?
    .ok_or_else(ambiguous)?;
    if before.len() != record.len() {
        updated.extend_from_slice(&wire::payload(record)?[before.len()..]);
        updated = wire::rebuild(record, &updated)?;
    }
    Ok(updated)
}

fn refit(
    record: &[u8],
    group: &GroupShape<'_>,
    parent: GroupTransform,
    children: &[&[u8]],
) -> Result<Vec<u8>> {
    let mut l = i32::MAX;
    let mut t = i32::MAX;
    let mut r = i32::MIN;
    let mut b = i32::MIN;
    for child in children {
        let a = anchor(child)?;
        l = l.min(a.left());
        t = t.min(a.top());
        r = r.max(a.right());
        b = b.max(a.bottom());
    }
    if r == l {
        r = r.checked_add(1).ok_or_else(ambiguous)?;
    }
    if b == t {
        b = b.checked_add(1).ok_or_else(ambiguous)?;
    }
    let local = Anchor::full(l, t, r, b)?;
    // Unequal scales outside do not commute with this group's turn. Place
    // the new frame on the slide, then return to the parent's coordinates.
    let angle = group.orientation.0;
    let slide = parent
        .enter(group)
        .ok_or_else(ambiguous)?
        .project(rect(local), 0);
    let outer = stored(parent.local(slide, angle), angle)?;
    let mut data = patch(header(record)?, outer, Some(local))?;
    for child in children {
        data.extend_from_slice(child);
    }
    Ok(wire::rebuild(record, &data)?)
}

fn index(children: &[&[u8]], id: u32) -> Result<usize> {
    let mut found = None;
    for (i, child) in children.iter().enumerate() {
        if identity(child)?.0 == id && found.replace(i).is_some() {
            return Err(ambiguous());
        }
    }
    found.ok_or_else(ambiguous)
}

fn enclosing<'a>(
    shapes: &'a [ShapeEnum<'static>],
    path: &[usize],
) -> Result<(GroupTransform, Vec<&'a GroupShape<'static>>)> {
    let mut parents = Vec::with_capacity(path.len());
    let map = GroupTransform::walk(shapes, path, Some(&mut parents)).ok_or_else(ambiguous)?;
    Ok((map, parents))
}

pub(in crate::slide_order::connector) fn find<'a>(
    shapes: &'a [ShapeEnum<'static>],
    id: u32,
    parents: &mut Vec<&'a GroupShape<'static>>,
) -> Option<&'a ShapeEnum<'static>> {
    for shape in shapes {
        if shape.id() == id {
            return Some(shape);
        }
        if let Some(g) = shape.as_group() {
            parents.push(g);
            if let Some(target) = find(g.children(), id, parents) {
                return Some(target);
            }
            parents.pop();
        }
    }
    None
}

fn native<'a, 'b>(
    mut shapes: &'a [odraw::Shape<'b>],
    groups: &[&GroupShape<'_>],
) -> Result<&'a odraw::Shape<'b>> {
    let mut last = None;
    for group in groups {
        let parent = shapes
            .iter()
            .find(|s| s.id() == group.id())
            .ok_or_else(ambiguous)?;
        last = Some(parent);
        shapes = parent.children();
    }
    last.ok_or_else(ambiguous)
}

pub(in crate::slide_order::connector) fn remove(
    page: &crate::Slide<'_>,
    slide: &[u8],
    parents: &[&GroupShape<'static>],
    id: u32,
    removed: &mut BTreeSet<u32>,
    limits: crate::SourceLimits,
) -> Result<Vec<u8>> {
    let art = page.officeart_drawing()?.ok_or_else(ambiguous)?;
    let owner = native(art.shapes(), parents)?;
    splice(slide, parents, Change::Remove(id, owner, removed, limits))
}

pub(in crate::slide_order) fn replace_table(
    slide: &[u8],
    parents: &[&GroupShape<'static>],
    table: &[u8],
) -> Result<Vec<u8>> {
    splice(slide, parents, Change::Table(table))
}

enum Change<'a> {
    Table(&'a [u8]),
    Place(u32, Anchor, Option<&'a TableShape>),
    Add(&'a odraw::Shape<'a>, Anchor, usize),
    Remove(
        u32,
        &'a odraw::Shape<'a>,
        &'a mut BTreeSet<u32>,
        crate::SourceLimits,
    ),
}

fn splice(slide: &[u8], parents: &[&GroupShape<'static>], change: Change<'_>) -> Result<Vec<u8>> {
    let root = blank::find_nested(slide, ROOT)?.ok_or_else(ambiguous)?;
    let mut record = root;
    let mut stack = Vec::with_capacity(parents.len());
    let mut added = None;
    // The transforms outside each parent, then the one inside the last.
    let mut maps = vec![GroupTransform::IDENTITY];
    for g in parents {
        maps.push(maps[stack.len()].enter(g).ok_or_else(ambiguous)?);
        let mut children = wire::child_list(record)?;
        if stack.is_empty()
            && let Change::Add(shape, ..) = change
        {
            let last = children.pop().ok_or_else(ambiguous)?;
            if identity(last)?.0 != shape.id() {
                return Err(ambiguous());
            }
            added = Some(last);
        }
        let i = index(&children, g.id())?;
        let child = children[i];
        if wire::record_type(child)? != 0xf003 {
            return Err(ambiguous());
        }
        stack.push((record, children, i));
        record = child;
    }
    let (inner, ancestors) = parents.split_last().ok_or_else(ambiguous)?;
    let mut children = wire::child_list(record)?;
    let changed;
    let mut replacement = match change {
        Change::Table(table) => {
            let i = index(&children, identity(table)?.0)?;
            let same = anchor(children[i])? == anchor(table)?;
            children[i] = table;
            if same {
                wire::rebuild(record, &children.concat())?
            } else {
                refit(record, inner, maps[ancestors.len()], &children[1..])?
            }
        },
        Change::Place(id, a, table) => {
            let i = index(&children, id)?;
            let before = anchor(children[i])?;
            let mut placed = patch(children[i], a, None)?;
            if let Some(table) = table
                && (before.width(), before.height()) != (a.width(), a.height())
            {
                let old = header(&placed)?;
                let mut data = crate::slide_order::table::metro::resize_header(
                    old,
                    table,
                    a,
                    crate::slide_order::table::scale(maps[parents.len()]),
                )?;
                data.extend_from_slice(&wire::payload(&placed)?[old.len()..]);
                placed = wire::rebuild(&placed, &data)?;
            }
            changed = placed;
            children[i] = &changed;
            refit(record, inner, maps[ancestors.len()], &children[1..])?
        },
        Change::Add(shape, a, at) => {
            if at >= children.len() || children.len() != inner.children().len() + 1 {
                return Err(ambiguous());
            }
            let anchor = wire::encode(0xf00f, 0, 0, &a.data().to_bytes())?;
            changed = super::relocate(
                added.ok_or_else(ambiguous)?,
                shape,
                &anchor,
                odraw::Flags::empty(),
                None,
                None,
            )?;
            children.insert(at + 1, &changed);
            refit(record, inner, maps[ancestors.len()], &children[1..])?
        },
        Change::Remove(id, owner, removed, limits) => {
            let i = index(&children, id)?;
            super::super::collect_removed(children.remove(i), limits, removed)?;
            if !removed.contains(&id) {
                return Err(ambiguous());
            }
            if children.len() <= 2 {
                // PowerPoint dissolves the group when a single drawing remains.
                removed.insert(owner.id());
                let mut out = Vec::new();
                let lone = super::Lone {
                    removed: id,
                    outer: maps[ancestors.len()],
                    inner: maps[parents.len()],
                };
                super::promote(record, owner, inner, Some(lone), &mut out)?;
                out
            } else {
                refit(record, inner, maps[ancestors.len()], &children[1..])?
            }
        },
    };
    for g in ancestors.iter().rev() {
        let (record, mut children, i) = stack.pop().ok_or_else(ambiguous)?;
        // An unchanged inner frame does not make an outer group's
        // deliberately loose child space tight.
        if replacement.is_empty() {
            children.remove(i);
        } else {
            let unchanged = anchor(children[i])? == anchor(&replacement)?;
            children[i] = &replacement;
            if unchanged {
                replacement = wire::rebuild(record, &children.concat())?;
                continue;
            }
        }
        replacement = refit(record, g, maps[stack.len() - 1], &children[1..])?;
    }
    let (_, mut children, i) = stack.pop().ok_or_else(ambiguous)?;
    children[i] = &replacement;
    blank::replace_nested(slide, ROOT, &children.concat())
}

impl Transaction {
    pub(crate) fn member_frame(
        &mut self,
        group: Target,
        members: &[usize],
        geometry: [Option<i64>; 4],
        changes: &[DrawingChange],
    ) -> Result<()> {
        if changes.iter().any(crate::slide_order::table::is_size) {
            self.size_member_table(group, members, changes)?;
            let rest: Vec<_> = changes
                .iter()
                .filter(|c| !crate::slide_order::table::is_size(c))
                .cloned()
                .collect();
            // Resolve any frame edit against the new grid and refitted parents.
            return self.member_frame(group, members, geometry, &rest);
        }
        let turn = changes.iter().find_map(|c| match c {
            DrawingChange::Scalar(Id::Rotation, angle) => Some(*angle),
            _ => None,
        });
        if turn.is_none() && geometry == [None; 4] {
            return if changes.is_empty() {
                Ok(())
            } else {
                self.set_drawing(group, members, None, changes)
            };
        }
        let (reader, at) = self.located(group.slide())?;
        let slide = reader.slide_at(at)?.ok_or_else(ambiguous)?;
        let shape = stacking::selected(&slide, group, members)?;
        let id = shape.id();
        if slide.is_attached_connector(id)? {
            return Err(fixed("a solver rule controls the connector endpoints"));
        }
        let (_, parents) = members.split_last().ok_or_else(ambiguous)?;
        let mut path = vec![group.shape().get()];
        path.extend_from_slice(parents);
        let shapes = slide.shapes()?;
        let (map, groups) = enclosing(shapes, &path)?;
        let art = slide.officeart_drawing()?.ok_or_else(ambiguous)?;
        let child = native(art.shapes(), &groups)?
            .children()
            .iter()
            .find(|s| s.id() == id)
            .ok_or_else(ambiguous)?;
        let rotation = child.props().get_int(Id::Rotation).unwrap_or_default();
        let old = odraw::logical_anchor(child)?.ok_or_else(ambiguous)?;
        let mut target = map.project(
            [old.left(), old.top(), old.width(), old.height()].map(f64::from),
            rotation,
        );
        for (axis, value) in target.iter_mut().zip(geometry) {
            if let Some(emu) = value {
                *axis = emu as f64 / 1587.5;
            }
        }
        let angle = turn.unwrap_or(rotation);
        let new = stored(map.local(target, angle), angle)?;
        if !changes.is_empty() {
            self.set_drawing(group, members, None, changes)?;
        }
        let table = shape.as_table();
        self.stage_records(Some(group.slide()), false, |view| {
            let original = view.slide.ok_or_else(ambiguous)?.bytes;
            let updated = splice(original, &groups, Change::Place(id, new, table))?;
            Ok(records::Replacement {
                slide: Some(super::super::follow(
                    updated,
                    groups[0].id(),
                    view.snapshot.limits,
                )),
                document: None,
            })
        })
        .map(drop)
    }
}

impl Transaction {
    pub(crate) fn nest_drawing(
        &mut self,
        target: Target,
        path: &[usize],
        at: usize,
    ) -> Result<u32> {
        let (reader, n) = self.located(target.slide())?;
        let page = reader.slide_at(n)?.ok_or_else(ambiguous)?;
        let shapes = page.shapes()?;
        let selected = shapes.get(target.shape().get()).ok_or_else(ambiguous)?;
        let id = selected.id();
        if selected.as_group().is_some()
            || selected.as_table().is_some()
            || selected.as_placeholder().is_some()
            || selected.as_media_frame().is_some()
        {
            return Err(fixed("add a shape, connector or picture to the group"));
        }
        let (map, parents) = enclosing(shapes, path)?;
        let art = page.officeart_drawing()?.ok_or_else(ambiguous)?;
        let shape = art
            .shapes()
            .last()
            .filter(|s| s.id() == id)
            .ok_or_else(ambiguous)?;
        let angle = shape.props().get_int(Id::Rotation).unwrap_or_default();
        let a = odraw::logical_anchor(shape)?.ok_or_else(ambiguous)?;
        let b = [a.left(), a.top(), a.width(), a.height()].map(f64::from);
        let local = stored(map.local(b, angle), angle)?;
        self.stage_records(Some(target.slide()), false, |view| {
            let slide = view.slide.ok_or_else(ambiguous)?.bytes;
            if shape.animation()?.is_some()
                || super::super::targets_timing(slide, &|target| target == id)?
            {
                return Err(fixed("leave animated drawings outside the group"));
            }
            Ok(records::Replacement {
                slide: Some(splice(slide, &parents, Change::Add(shape, local, at))?),
                document: None,
            })
        })?;
        Ok(id)
    }
}
