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

fn unplaced(message: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedTarget, "place_drawing", message)
}

/// The native IDs of `shapes`.
fn ids<'a>(shapes: &mut dyn Iterator<Item = Shape<'a>>) -> Vec<Option<u32>> {
    shapes.map(|shape| shape.id()).collect()
}

/// The position of the one drawing with a native ID.
fn position(scene: &Scene<'_>, id: u32) -> Option<usize> {
    let ids = ids(&mut scene.iter());
    let mut found = (0..ids.len()).filter(|&at| ids[at] == Some(id));
    let at = found.next()?;
    found.next().is_none().then_some(at)
}

/// Source ranges of the drawings at `positions`.
pub(super) fn ranges(
    scene: &Scene<'_>,
    xml: &[u8],
    positions: &[usize],
) -> Result<Vec<Range<usize>>> {
    if scene.is_rewritten() {
        let spans = match crate::opened::enclosed_removal::source_spans(scene, xml, true) {
            Ok(spans) => spans,
            Err(Error::Refused(_)) => {
                // A zoom can project a whole group from a single tree
                // child. Its ordinary siblings still have source IDs.
                let targets = crate::opened::mixed::Targets::new(scene, xml)?;
                return positions
                    .iter()
                    .map(|&at| {
                        targets
                            .direct(scene.at(at)?, "group_drawings")?
                            .span()?
                            .range(xml.len())
                    })
                    .collect();
            },
            Err(e) => return Err(e),
        };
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
        .map(|&at| scene.at(at)?.span()?.range(xml.len()))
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
        let mut positions: Vec<usize> = members.iter().map(|at| at.get()).collect();
        positions.sort_unstable();
        positions.dedup();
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
        let bounds = crate::opened::group_bounds::around(&mut shapes.iter().copied())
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
        let at = position(&published, id).filter(|_| published.len() == scene.len() + 1);
        let grouped = match at.map(|at| published.shape(at)).transpose()? {
            Some(Shape::Group(group)) => ids(&mut group.shapes()),
            _ => Vec::new(),
        };
        let Some(at) = at.filter(|_| grouped == ids(&mut shapes.iter().copied())) else {
            return Err(invalid(
                "markup compatibility changes the members of a group",
            ));
        };
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        self.preserve_timing(&selected.part_name);
        Ok((id, Position::new(at)))
    }

    /// Put the newly appended drawing into a group at a zero-based child
    /// position. Its bounds are in the group's child coordinates.
    ///
    /// # Errors
    /// Refuses an ambiguous source span, an invalid position or a group
    /// whose transform cannot be refitted without moving the other members.
    #[doc(hidden)]
    pub fn nest_drawing(
        &mut self,
        slide: usize,
        group: Position,
        id: u32,
        index: usize,
    ) -> Result<()> {
        let part = self.resolve_slide(slide.into())?.part_name;
        let xml = self.working.get_part(&part)?.blob();
        let limits = self.semantic_limits().shape();
        let scene = Scene::read(xml, limits)?;
        let Some(Shape::Group(parent)) = scene.iter().nth(group.get()) else {
            return Err(invalid("the parent drawing is not a group"));
        };
        let child = scene
            .iter()
            .last()
            .filter(|s| {
                s.id() == Some(id)
                    && s.common().parent_index().is_none()
                    && s.placeholder().is_none()
                    && !matches!(s, Shape::Group(_))
            })
            .ok_or_else(|| invalid("expected the appended drawing at the end of the slide"))?;
        let mut children = parent.shapes();
        let (anchor, before) = match children.nth(index) {
            Some(shape) => (shape, true),
            None if index == parent.shapes().count() => (
                parent
                    .shapes()
                    .last()
                    .ok_or_else(|| refused("the group has no child to place the drawing beside"))?,
                false,
            ),
            None => return Err(invalid("child position is outside the group")),
        };
        let spans = ranges(
            &scene,
            xml,
            &[anchor.common().index(), child.common().index()],
        )?;
        let at = if before { spans[0].start } else { spans[0].end };
        let from = &spans[1];
        if at > from.start {
            return Err(refused(
                "the group and drawing share an alternate representation",
            ));
        }
        let mut placed = xml.to_vec();
        placed[at..from.end].rotate_right(from.len());
        let scene = Scene::read(&placed, limits)?;
        let Shape::Group(parent) = scene.shape(group.get())? else {
            return Err(invalid("the inserted drawing changed its group"));
        };
        if parent.shapes().nth(index).and_then(|s| s.id()) != Some(id) {
            return Err(refused(
                "alternate content changed the group insertion position",
            ));
        }
        let next = crate::opened::group_bounds::refit(
            &placed,
            &scene,
            &[],
            &BTreeSet::new(),
            limits.output_bytes(),
            None,
            Some(group.get()),
        )?;
        Scene::read(&next, limits)?;
        self.working.get_part_mut(&part)?.set_blob(next);
        self.preserve_timing(&part);
        Ok(())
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
        let at = position(&scene, id)
            .ok_or_else(|| unplaced("the ID does not name exactly one drawing of the slide"))?;
        let shape = scene.shape(at)?;
        let bounds = shape
            .bounds()
            .ok_or_else(|| unplaced("the drawing has no position and size of its own"))?;
        let old = [bounds.x(), bounds.y(), bounds.width(), bounds.height()];
        let to: [i64; 4] = std::array::from_fn(|i| axes[i].unwrap_or(old[i]));
        let span = ranges(&scene, xml, &[at])?.remove(0);
        let element = reframed(&xml[span.clone()], id, to).map_err(|e| match e.refusal() {
            Some(reason) => unplaced(reason.reason()),
            None => e,
        })?;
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
        let mut kept = ids(&mut scene.iter());
        kept.remove(group.get());
        if ids(&mut published.iter()) != kept {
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
