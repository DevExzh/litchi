//! Copy finished shapes from the first slide of another presentation to
//! slides of this one. One edit takes all of them, so that its cost follows
//! the presentation and not the presentation for each shape.
use super::{
    Error, Position, Refusal, Result, Snapshot, Transaction,
    add_shape::{Host, next_id, unsupported},
    blank, persisted_record,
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
}

impl Transaction {
    /// Copy the direct shapes on the first slide of `donor`, one for each
    /// entry of `copies`, and return their stacking positions.
    ///
    /// The shapes may not refer to other records, such as pictures, fonts
    /// that this presentation does not have, or other shapes.
    pub(crate) fn copy_shapes(
        &mut self,
        donor: &Snapshot,
        copies: &[ShapeCopy],
    ) -> Result<Vec<Position>> {
        self.require_change_allowed()?;
        let first = donor.document.slides().first().ok_or_else(unsupported)?;
        let first = persisted_record(donor, first.persist_id())?;
        let mut shapes = wire::children(Host::read(&first, donor.limits)?.group())?;
        shapes.next().transpose()?.ok_or_else(unsupported)?;
        let shapes = shapes.collect::<std::result::Result<Vec<_>, _>>()?;
        if shapes.len() != copies.len() {
            return Err(unsupported());
        }
        let mut slides: BTreeMap<usize, Vec<usize>> = BTreeMap::new();
        for (index, copy) in copies.iter().enumerate() {
            self.require_position(copy.slide)?;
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
        let mut rewrites = Vec::with_capacity(slides.len() + 1);
        let mut drawings = Vec::with_capacity(slides.len());
        for (&slide, indices) in &slides {
            let persist = self.document.slides()?[slide].persist_id();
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
        for &slide in slides.keys() {
            self.set_slide_non_outline_data(Position::new(slide), true)?;
        }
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
