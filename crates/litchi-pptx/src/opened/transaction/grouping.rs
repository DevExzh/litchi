//! Grouping of sibling drawings on a slide, and the reverse.
//!
//! The animations, connectors and comments that name a member keep naming
//! it: a member has the same identity inside and outside a group.

use std::collections::BTreeSet;
use std::ops::Range;

use litchi_core::Position;
use litchi_core::edit::RefusalKind;
use litchi_opc::PackURI;
use quick_xml::events::Event;

use super::super::text_format::grouping::{Wrapper, dissolve, enclose, reframed};
use super::{
    Edit, conformance_namespaces, invalid, remove_unreferenced_dependencies, shape_id_floor,
    shape_relationship_ids,
};
use crate::shape::{Scene, Shape};
use crate::{Error, Result};

fn refused(message: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedTarget, "group_drawings", message)
}

/// Source ranges of the drawings at `positions`.
fn ranges(scene: &Scene<'_>, xml: &[u8], positions: &[usize]) -> Result<Vec<Range<usize>>> {
    if scene.is_rewritten() {
        let spans = crate::opened::enclosed_removal::source_spans(scene, xml, true)?;
        return positions
            .iter()
            .map(|&at| {
                spans
                    .get(at)
                    .map(|(_, raw)| raw.clone())
                    .ok_or_else(|| invalid("missing drawing source span"))
            })
            .collect();
    }
    positions
        .iter()
        .map(|&at| Ok(scene.at(at)?.span()?.range(xml.len())?))
        .collect()
}

impl Edit {
    /// A comment names its drawing by the groups that hold it, so it would
    /// lose a drawing that enters or leaves a group.
    fn refuse_commented(&self, slide: &PackURI, shapes: &[Shape<'_>]) -> Result<()> {
        for relationship in self.working.get_part(slide)?.rels().iter() {
            if relationship.is_external() || !relationship.reltype().ends_with("/comments") {
                continue;
            }
            let part = self.working.get_part(&relationship.target_partname()?)?;
            let mut reader = quick_xml::Reader::from_reader(part.blob());
            loop {
                let (Event::Start(tag) | Event::Empty(tag)) = (match reader.read_event()? {
                    Event::Eof => break,
                    event => event,
                }) else {
                    continue;
                };
                if tag.local_name().as_ref().ends_with(b"Mk")
                    && let Some(id) = tag
                        .try_get_attribute("id")
                        .map_err(quick_xml::Error::from)?
                    && let Some(id) = std::str::from_utf8(&id.value)
                        .ok()
                        .and_then(|v| v.parse().ok())
                    && shapes.iter().any(|shape| shape.id() == Some(id))
                {
                    return Err(refused("a comment is attached to a drawing of the group"));
                }
            }
        }
        Ok(())
    }

    /// Put sibling drawings into a new group and return its native ID and
    /// scene position.
    ///
    /// The members keep their order and stay where they are; the group stands
    /// where the topmost of them was, and its frame is the box around them.
    /// Without a name the group is called `Group` and its ID.
    ///
    /// # Errors
    /// Refuses fewer than two members, members of different parents,
    /// placeholders, tables, drawings without a position of their own and
    /// drawings that a comment is attached to.
    pub fn group_drawings(
        &mut self,
        slide: usize,
        members: &[Position],
        name: Option<&str>,
    ) -> Result<(u32, Position)> {
        let selected = self.resolve_slide(slide.into())?;
        let xml = self.working.get_part(&selected.part_name)?.blob();
        let limits = self.semantic_limits().shape();
        let scene = Scene::read(xml, limits)?;
        let positions: Vec<usize> = members
            .iter()
            .map(|at| at.get())
            .collect::<BTreeSet<_>>()
            .into_iter()
            .collect();
        if positions.len() < 2 {
            return Err(refused("a group needs at least two different drawings"));
        }
        let shapes = positions
            .iter()
            .map(|&at| Ok(scene.shape(at)?))
            .collect::<Result<Vec<_>>>()?;
        let parent = shapes[0].common().parent_index();
        for shape in &shapes {
            if shape.common().parent_index() != parent {
                return Err(refused("the members of a group must have one parent"));
            }
            if shape.placeholder().is_some() {
                return Err(refused("a placeholder cannot be in a group"));
            }
            if matches!(shape, Shape::Table(_)) {
                return Err(refused("a table cannot be in a group"));
            }
        }
        self.refuse_commented(&selected.part_name, &shapes)?;
        let bounds = crate::opened::group_bounds::around(shapes.iter().copied())
            .ok_or_else(|| refused("a member of the group has no position and size of its own"))?;
        let id = shape_id_floor(&scene, xml)?
            .checked_add(1)
            .ok_or_else(|| invalid("group shape ID overflow"))?;
        let conformance = crate::media_parts::edit_conformance(
            xml,
            self.semantic_limits().media_parts(),
            self.working.read_limits(),
        )?;
        let (presentation, drawing, _) = conformance_namespaces(conformance);
        let default = format!("Group {id}");
        let next = enclose(
            xml,
            &ranges(&scene, xml, &positions)?,
            &Wrapper {
                presentation,
                drawing,
                id,
                name: name.unwrap_or(&default),
                bounds,
            },
        )?;
        let published = Scene::read(&next, limits)?;
        let group = published.iter().find_map(|shape| match shape {
            Shape::Group(group) if shape.id() == Some(id) => Some(group),
            _ => None,
        });
        let expected = shapes.iter().map(|shape| shape.id());
        let Some(group) = group.filter(|group| {
            published.len() == scene.len() + 1
                && group.shapes().map(|shape| shape.id()).eq(expected)
        }) else {
            return Err(invalid(
                "markup compatibility changes the members of a group",
            ));
        };
        let position = Position::new(group.common().index());
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        self.preserve_timing(&selected.part_name);
        Ok((id, position))
    }

    /// Set the position and size of the drawing with a native ID: `x`, `y`,
    /// width and height in the coordinates of its parent, or `None` to keep
    /// one. Every branch of its alternate content takes them, as for the
    /// text box and the picture of an equation.
    ///
    /// # Errors
    /// Refuses a drawing that is not on the slide and one that takes its
    /// position from a layout.
    pub fn place_drawing(&mut self, slide: usize, id: u32, axes: [Option<i64>; 4]) -> Result<bool> {
        let selected = self.resolve_slide(slide.into())?;
        let xml = self.working.get_part(&selected.part_name)?.blob();
        let limits = self.semantic_limits().shape();
        let scene = Scene::read(xml, limits)?;
        let find = |scene: &Scene<'_>| {
            let mut found = scene.iter().filter(|shape| shape.id() == Some(id));
            let index = found.next()?.common().index();
            found.next().is_none().then_some(index)
        };
        let at = find(&scene).ok_or_else(|| refused("no drawing has the ID alone"))?;
        let shape = scene.shape(at)?;
        let bounds = shape
            .bounds()
            .ok_or_else(|| refused("the drawing has no position and size of its own"))?;
        let old = [bounds.x(), bounds.y(), bounds.width(), bounds.height()];
        let to: [i64; 4] = std::array::from_fn(|i| axes[i].unwrap_or(old[i]));
        let span = ranges(&scene, xml, &[at])?.remove(0);
        let element = reframed(&xml[span.clone()], to)?;
        if element == xml[span.clone()] {
            return Ok(false);
        }
        let mut next = Vec::with_capacity(xml.len() + element.len() - span.len());
        next.extend_from_slice(&xml[..span.start]);
        next.extend_from_slice(&element);
        next.extend_from_slice(&xml[span.end..]);
        let published = Scene::read(&next, limits)?;
        if published
            .shape(at)?
            .bounds()
            .is_none_or(|b| [b.x(), b.y(), b.width(), b.height()] != to)
        {
            return Err(invalid("the drawing does not take the new position"));
        }
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        self.preserve_timing(&selected.part_name);
        Ok(true)
    }

    /// Replace a group by its members, which take its place in the stacking
    /// order and look as they did in the group. An animation of the group
    /// itself goes with it; the animations of its members stay.
    ///
    /// # Errors
    /// Refuses a drawing that is not a group, a group that a connector is
    /// or a comment is attached to, and members that cannot take over what
    /// the group does to them.
    pub fn ungroup_drawing(&mut self, slide: usize, group: Position) -> Result<()> {
        let selected = self.resolve_slide(slide.into())?;
        let owner = self.working.get_part(&selected.part_name)?;
        let xml = owner.blob();
        let limits = self.semantic_limits().shape();
        let scene = Scene::read(xml, limits)?;
        let shape = scene.shape(group.get())?;
        if !matches!(shape, Shape::Group(_)) {
            return Err(refused("the drawing is not a group"));
        }
        self.refuse_commented(&selected.part_name, &[shape])?;
        let span = ranges(&scene, xml, &[group.get()])?.remove(0);
        let mut next = dissolve(xml, span.clone())?;
        if let Some(id) = shape.id() {
            next = super::animation::remove_targets(
                xml,
                next,
                &BTreeSet::from([id]),
                limits.output_bytes(),
            )?;
        }
        let published = Scene::read(&next, limits)?;
        let kept = scene
            .iter()
            .filter(|other| other.common().index() != group.get())
            .map(|other| other.id());
        if !published.iter().map(|shape| shape.id()).eq(kept) {
            return Err(invalid(
                "markup compatibility changes the members of the group",
            ));
        }
        let retained = shape_relationship_ids(&next, owner.rels())?;
        let dropped: Vec<_> = shape_relationship_ids(&xml[span], owner.rels())?
            .into_iter()
            .filter(|id| !retained.contains(id))
            .collect();
        let mut candidate = self.working.clone();
        let part = candidate.get_part_mut(&selected.part_name)?;
        part.set_blob(next);
        let mut targets = Vec::new();
        for id in dropped {
            if let Some(relationship) = part.rels_mut().remove(&id)
                && !relationship.is_external()
            {
                targets.push(relationship.target_partname()?);
            }
        }
        remove_unreferenced_dependencies(&mut candidate, targets)?;
        self.working = candidate;
        self.preserve_timing(&selected.part_name);
        Ok(())
    }
}
