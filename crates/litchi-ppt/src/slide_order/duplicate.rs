//! Same-presentation duplication with a fresh drawing and shape cluster.
//! Unlike cross-file transfer, all inherited master links remain local.
use super::{Error, Position, Refusal, Result, Transaction, blank};
use crate::{RecordType, record_wire as wire};
use std::collections::BTreeMap;

mod resources;
mod timing;
use resources::Resources;

fn unsupported() -> Error {
    problem(
        "the slide's drawing or record references are ambiguous. Duplicate the slide in PowerPoint",
    )
}

fn problem(reason: &'static str) -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "slide",
        reason,
    })
}

impl Transaction {
    pub(crate) fn duplicate_slide(&mut self, from: Position, destination: Position) -> Result<()> {
        self.duplicate_slide_with(from, destination, None, None, None)
    }

    pub(crate) fn duplicate_slide_with(
        &mut self,
        from: Position,
        destination: Position,
        layout: Option<crate::writer::spec::SlideLayoutType>,
        title: Option<&str>,
        body: Option<&str>,
    ) -> Result<()> {
        self.require_change_allowed()?;
        self.require_position(from)?;
        if destination.get() > self.slide_count() {
            return Err(Error::Refused(Refusal::SlideNotFound {
                position: destination,
            }));
        }
        let selected = self.document.slides()?[from.get()];
        let pid = selected.persist_id();
        let index = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == pid)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        // A layout or title override must not hide a refusal of the copy itself.
        let stored;
        let source = if let Some(view) = self.opened_source() {
            view.record_bytes_in_snapshot(pid)?
        } else {
            stored = super::persisted_record(&self.working, pid)?;
            &stored
        };
        let atom = blank::find_nested(source, &[RecordType::SlideAtom.as_u16()])?
            .ok_or_else(unsupported)?;
        if atom.len() != 32 || atom[..2] != [2, 0] || source.get(8..40) != Some(atom) {
            return Err(unsupported());
        }
        if super::read_payload_u32(atom, 24)? != 0 {
            return Err(problem("duplicate slides with speaker notes in PowerPoint"));
        }
        let timed = timing::check(source)?;
        let master_id = super::read_payload_u32(atom, 20)?;
        super::require_master(&self.document, master_id)?;
        // Resolve the text against its original drawing and outline. Only the
        // finished slide payload gets new IDs and enters the destination edit.
        let mut draft;
        let edited;
        let (owner, bytes) = if layout.is_none() && title.is_none() && body.is_none() {
            (&*self, source)
        } else {
            draft = self.clone();
            if let Some(geometry) = layout {
                draft
                    .set_slide_layout(from, Some(geometry), None)
                    .map_err(|e| field(e, "layout"))?;
            }
            if let Some(title) = title {
                draft
                    .set_slide_title(from, title)
                    .map_err(|e| field(e, "title"))?;
            }
            if let Some(text) = body {
                draft
                    .set_copy_body(from, text)
                    .map_err(|e| field(e, "text"))?;
            }
            edited = super::persisted_record(&draft.working, pid)?;
            (&draft, edited.as_slice())
        };
        super::order::outline(&owner.working, index)?;
        let mut resources = Resources::default();
        let allocation = blank::allocate(&self.working, &self.inserted_records)?;
        let record = self.copy_page(bytes, allocation, timed, &mut resources)?;
        let group = owner.working.document.edit().slide_group(index)?;
        let payload = super::SlidePayload {
            record,
            group,
            master_id,
            pictures: Vec::new(),
        };
        self.insert_payloads(destination, vec![payload])?;
        resources.publish(self)
    }

    fn copy_page(
        &self,
        source: &[u8],
        allocation: blank::Allocation,
        timed: bool,
        resources: &mut Resources,
    ) -> Result<Vec<u8>> {
        let (root, consumed) = crate::Record::parse(source, 0, &self.working.limits)?;
        if consumed != source.len() || root.record_type != RecordType::Slide {
            return Err(unsupported());
        }

        for record in &root.children {
            match record.record_type {
                RecordType::SlideAtom
                | RecordType::SSSlideInfoAtom
                | RecordType::PPDrawing
                | RecordType::HeadersFooters => {},
                _ if record.record_type_raw == 0x07f0 => {},
                RecordType::CString if record.instance == 3 && record.version == 0 => {},
                RecordType::RoundTripContentMasterId12Atom if record.data.len() == 8 => {},
                RecordType::RoundTripCompositeMasterId12Atom if record.data.len() == 4 => {},
                RecordType::RoundTripShapeCheckSumForCustomLayouts12Atom
                | RecordType::RoundTripAnimation12Atom
                | RecordType::RoundTripAnimationHash12Atom => {},
                RecordType::ProgTags => {},
                _ => {
                    return Err(problem(
                        "the slide contains an unknown page record. Duplicate it in PowerPoint",
                    ));
                },
            }
        }
        let drawing = blank::find_nested(source, &[RecordType::PPDrawing.as_u16()])?
            .ok_or_else(unsupported)?;
        super::order::copied_drawing(drawing)?;
        let fdg = blank::find_nested(drawing, &[0xf002, 0xf008])?.ok_or_else(unsupported)?;
        let actual = super::records::check_drawing(wire::payload(drawing)?, self.working.limits)?;
        let mut refs = super::scan_slide_relationships(&root)?;
        // A local copy shares the document's hyperlink definitions. The
        // original ID remains valid even when the target changes position.
        if !refs.hyperlink_ids.is_empty() {
            let links = self.working_presentation()?.hyperlinks()?;
            for link in links.hyperlinks {
                refs.hyperlink_ids.remove(&link.id);
            }
        }
        let count = super::read_payload_u32(fdg, 8)? as usize;
        // Some producers exclude the separate background shape from csp.
        // Count the actual FSPs and reject duplicate physical identities.

        let has_background = blank::find_nested(drawing, &[0xf002, 0xf004, 0xf00a])?
            .is_some_and(|shape| shape.len() == 16 && shape[13] & 4 != 0);
        if refs.active_action && refs.external_object_ids.is_empty() {
            return Err(problem(
                "the slide has a macro or program action. Duplicate it in PowerPoint",
            ));
        }
        if refs.shape_ids.is_empty()
            || refs.shape_ids.len() >= 1024
            || fdg.len() != 16
            || actual != refs.shape_ids.len()
            || !(count == actual || (has_background && count + 1 == actual))
            || !refs.connector_shape_ids.is_subset(&refs.shape_ids)
            || !refs.other_shape_reference_ids.is_subset(&refs.shape_ids)
            || !refs.hyperlink_ids.is_empty()
        {
            return Err(unsupported());
        }
        let objects = resources.objects(self, &refs.external_object_ids)?;
        let pictures = refs
            .blip_ids
            .into_iter()
            .map(|id| (id, id))
            .collect::<BTreeMap<_, _>>();
        if !pictures.is_empty() {
            resources.pictures(wire::payload(drawing)?)?;
        }
        // HashCode10Atom depends on the low byte of the shape ID. Preserve
        // the offsets within a fresh cluster for slides with timing trees.

        if timed
            && refs.shape_ids.first().map(|id| id >> 10) != refs.shape_ids.last().map(|id| id >> 10)
        {
            return Err(problem(
                "the animation spans multiple drawing clusters. Duplicate the slide in PowerPoint",
            ));
        }
        let ids = refs
            .shape_ids
            .into_iter()
            .enumerate()
            .map(|(index, id)| {
                (
                    id,
                    allocation.spid_base + if timed { id % 1024 } else { index as u32 },
                )
            })
            .collect::<BTreeMap<_, _>>();
        let fields = [actual as u32, 0].map(u32::to_le_bytes).concat();
        let normalized = blank::replace_nested(drawing, &[0xf002, 0xf008], &fields)?;
        let mut bytes = wire::payload(&normalized)?.to_vec();
        let mut count = 0;
        super::rewrite_officeart_dg_records(
            &mut bytes,
            allocation.drawing_id as u16,
            *ids.values().next_back().ok_or_else(unsupported)?,
            &mut count,
        )?;
        if count != 1 {
            return Err(unsupported());
        }
        let empty = BTreeMap::new();
        super::rewrite_officeart_records(&mut bytes, &empty, &empty, &objects, &pictures, &ids)?;
        if !objects.is_empty() {
            resources::picture_ids(&mut bytes, &objects)?;
        }
        let mut record = blank::replace_nested(source, &[RecordType::PPDrawing.as_u16()], &bytes)?;
        if timed {
            timing::remap(&mut record, &ids)?;
        }
        super::grids::without_grid_spacing(record)
    }
}

fn field(error: Error, element: &'static str) -> Error {
    match error {
        Error::Refused(Refusal::UnsupportedElement { reason, .. }) => {
            Error::Refused(Refusal::UnsupportedElement { element, reason })
        },
        Error::Text(ref cause) if matches!(cause.as_ref(), crate::text_edit::Error::Refused(_)) => {
            Error::Refused(Refusal::UnsupportedElement {
                element,
                reason: "the placeholder has dependent text records. Edit the copy separately in PowerPoint",
            })
        },
        other => other,
    }
}
