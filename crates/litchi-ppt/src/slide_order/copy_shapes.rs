//! Copy finished shapes from the first slides of other presentations to
//! slides of this one, and attach copied connectors. One edit takes all of them, so that its cost follows
//! the presentation and not the presentation for each shape.
use super::{
    Error, Position, Refusal, Result, Snapshot, Transaction,
    add_shape::{Host, next_id, unsupported},
    blank,
    connector::{self, ConnectionSite},
    persisted_record,
    records::{Owner, Rewrite},
    stacking::identity,
};
use crate::record_wire as wire;
use std::collections::BTreeMap;

/// Where a copy goes.
#[derive(Clone, Copy, Debug)]
pub struct ShapeCopy {
    /// The slide that takes the shape.
    pub slide: Position,
    /// The final stacking position. Without one, the shape is in front.
    pub order: Option<Position>,
    /// The ends of a connector that is attached to other shapes.
    pub attachment: Option<Attachment>,
}

/// A shape on the slide that takes a copy.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ShapeRef {
    /// The shape with this identifier.
    Id(u32),
    /// The copy with this index, which may not be attached itself.
    Copy(usize),
}

/// How a copied connector is attached. See [`crate::package::edit::Edit::set_connector`].
#[derive(Clone, Copy, Debug)]
pub struct Attachment {
    /// The shapes at the two ends. A missing one is free.
    pub ends: [Option<(ShapeRef, ConnectionSite)>; 2],
    /// Values for x, y, width and height that replace the calculated ones.
    pub axes: [Option<i32>; 4],
    /// Mirror flags that replace the calculated ones.
    pub flips: [Option<bool>; 2],
}

impl Transaction {
    /// Copy the direct shapes on the first slides of `donors`, one for each
    /// entry of `copies`, and return their stacking positions.
    ///
    /// The shapes may not refer to other records, such as pictures, fonts
    /// that this presentation does not have, or other shapes.
    pub(crate) fn copy_shapes(
        &mut self,
        donors: &[Snapshot],
        copies: &[ShapeCopy],
    ) -> Result<Vec<Position>> {
        self.require_change_allowed()?;
        let mut firsts = Vec::with_capacity(donors.len());
        for donor in donors {
            let first = donor.document.slides().first().ok_or_else(unsupported)?;
            firsts.push((persisted_record(donor, first.persist_id())?, donor.limits));
        }
        let mut shapes = Vec::with_capacity(copies.len());
        for (first, limits) in &firsts {
            let mut children = wire::children(Host::read(first, *limits)?.group())?;
            // The first child is the group itself.
            children.next().transpose()?.ok_or_else(unsupported)?;
            for shape in children {
                shapes.push(shape?);
            }
        }
        if shapes.len() != copies.len() {
            return Err(unsupported());
        }
        let listed = self.document.slides()?;
        let mut slides: BTreeMap<usize, Vec<usize>> = BTreeMap::new();
        for (index, copy) in copies.iter().enumerate() {
            if copy.slide.get() >= listed.len() {
                return Err(Error::Refused(Refusal::SlideNotFound {
                    position: copy.slide,
                }));
            }
            slides.entry(copy.slide.get()).or_default().push(index);
        }
        let editor = crate::embedded::object::Editor::open_records_arc_with_limit(
            self.working.shared_bytes(),
            self.working.limits.max_package_bytes,
            self.working.limits,
        )?;
        let before = self.working.document.bytes().to_vec();
        let mut document = before.clone();
        let mut positions = vec![Position::new(0); copies.len()];
        let mut ids = vec![0; copies.len()];
        let mut rewrites = Vec::with_capacity(slides.len() + 1);
        let mut drawings = Vec::with_capacity(slides.len());
        for (&slide, indices) in &slides {
            let persist = listed[slide].persist_id();
            let position = self
                .source
                .document
                .slides()
                .iter()
                .position(|s| s.persist_id() == persist)
                .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
            let source = editor.persisted_record(persist)?;
            let host = Host::read(&source, self.working.limits)?;
            drawings.push((persist, host.drawing));
            let siblings = wire::children(host.group())?.count() - 1;
            let ordered = indices.iter().any(|&index| copies[index].order.is_some());
            if ordered && !self.stackable(position, siblings)? {
                return Err(unsupported());
            }
            let mut added = Vec::new();
            let mut last = 0;
            // The final order, by position in the enlarged slide.
            let mut order: Vec<usize> = (0..siblings).collect();
            for (at, &index) in (siblings..).zip(indices) {
                let id;
                (document, id) = next_id(&document, host.drawing)?;
                last = id;
                ids[index] = id;
                let shape = shapes[index];
                identity(shape)?;
                let start = added.len();
                added.extend_from_slice(shape);
                // The shape atom leads its container: the ID follows both
                // headers.
                if wire::record_type(shape)? != 0xf004
                    || wire::record_type(wire::payload(shape)?)? != 0xf00a
                {
                    return Err(unsupported());
                }
                let field = start + 2 * wire::HEADER_LEN;
                added[field..field + 4].copy_from_slice(&id.to_le_bytes());
                let to = copies[index].order.map_or(order.len(), Position::get);
                if to > order.len() {
                    return Err(Error::Refused(Refusal::InvalidElementValue {
                        element: "shape order",
                        reason: "the destination must be within the slide's top-level shape list",
                    }));
                }
                order.insert(to, at);
                positions[index] = Position::new(to);
            }
            let count = u32::try_from(indices.len()).map_err(|_| unsupported())?;
            let mut after = host.append(&source, &added, count, last)?;
            let mut lines = Vec::new();
            for &index in indices {
                let Some(line) = copies[index].attachment else {
                    continue;
                };
                let mut ends = [None; 2];
                for (end, target) in ends.iter_mut().zip(line.ends) {
                    let Some((shape, site)) = target else {
                        continue;
                    };
                    let id = match shape {
                        ShapeRef::Id(id) => id,
                        ShapeRef::Copy(at) => copies
                            .get(at)
                            .filter(|copy| copy.slide.get() == slide && copy.attachment.is_none())
                            .map(|_| ids[at])
                            .ok_or_else(unsupported)?,
                    };
                    *end = Some((id, site));
                }
                lines.push(connector::Line {
                    id: ids[index],
                    ends,
                    axes: line.axes,
                    flips: line.flips,
                });
            }
            if !lines.is_empty() {
                after = connector::attach(&after, &mut lines, self.working.limits)?;
            }
            if !order.is_sorted() {
                const PATH: &[u16] = &[crate::RecordType::PPDrawing as u16, 0xf002, 0xf003];
                let group = blank::find_nested(&after, PATH)?.ok_or_else(unsupported)?;
                let children =
                    wire::children(group)?.collect::<std::result::Result<Vec<_>, _>>()?;
                let mut payload = children[0].to_vec();
                for at in order {
                    payload.extend_from_slice(children[at + 1]);
                }
                after = blank::replace_nested(&after, PATH, &payload)?;
            }
            rewrites.push(Rewrite {
                owner: Owner::Slide(Position::new(position)),
                before: source.into(),
                after: after.into(),
            });
        }
        blank::validate_shapes(&self.working, &drawings)?;
        rewrites.push(Rewrite {
            owner: Owner::Document,
            before: before.into(),
            after: document.into(),
        });
        self.publish_element(rewrites)?;
        self.live_document_changed = true;
        self.set_slides_non_outline_data(&slides.into_keys().collect::<Vec<_>>(), true)?;
        blank::validate_shapes(&self.working, &drawings)?;
        Ok(positions)
    }

    /// Whether the records and the visible shapes of a slide of the source
    /// have the same order. See [`Self::set_shape_order`].
    fn stackable(&self, slide: usize, siblings: usize) -> Result<bool> {
        let presentation = self.working_presentation()?;
        let page = presentation.slide_at(slide)?.ok_or_else(unsupported)?;
        let shapes = page.shapes()?;
        Ok(shapes.len() == siblings
            && shapes.iter().enumerate().all(|(at, shape)| {
                shape.source_index() == Some(at)
                    && shape
                        .as_picture()
                        .is_none_or(|picture| picture.blip_id().is_some())
            }))
    }
}
