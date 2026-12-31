//! Same-presentation duplication with a fresh drawing and shape cluster.
//! Unlike cross-file transfer, all inherited master links remain local.
use super::{
    Error, Position, Refusal, Result, Transaction, TransferDependency as Dependency, blank,
};
use crate::{RecordType, record_wire as wire};
use std::collections::BTreeMap;

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "slide",
        reason: "duplication requires a self-contained slide without additional object or timing references",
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
            return Err(Error::Refused(Refusal::UnsupportedSlideDependency {
                dependency: Dependency::SpeakerNotes,
            }));
        }
        if blank::find_nested(
            source,
            &[RecordType::RoundTripContentMasterId12Atom.as_u16()],
        )?
        .is_some()
        {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "slide",
                reason: "slides saved by PowerPoint 2007 or later cannot be duplicated yet. Duplicate the slide in PowerPoint",
            }));
        }
        let master_id = super::read_payload_u32(atom, 20)?;
        super::require_master(&self.document, master_id)?;
        // Resolve the text against its original drawing and outline. Only the
        // finished slide payload gets new IDs and enters the destination edit.
        let payload = if layout.is_none() && title.is_none() && body.is_none() {
            self.copy_payload(index, master_id, source)?
        } else {
            let mut draft = self.clone();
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
            draft.copy_payload(
                index,
                master_id,
                &super::persisted_record(&draft.working, pid)?,
            )?
        };
        self.insert_payloads(destination, vec![payload])
    }

    fn copy_payload(
        &self,
        index: usize,
        master_id: u32,
        source: &[u8],
    ) -> Result<super::SlidePayload> {
        let (root, consumed) = crate::Record::parse(source, 0, &self.working.limits)?;
        if consumed != source.len() || root.record_type != RecordType::Slide {
            return Err(unsupported());
        }
        super::order::outline(&self.working, index)?;
        for record in &root.children {
            match record.record_type {
                RecordType::SlideAtom
                | RecordType::SSSlideInfoAtom
                | RecordType::PPDrawing
                | RecordType::HeadersFooters => {},
                _ if record.record_type_raw == 0x07f0 => {},
                RecordType::ProgTags => {
                    // Only grid spacing or a creation timestamp has no object references here.
                    let [tag] = record.children.as_slice() else {
                        return Err(unsupported());
                    };
                    let [name, data] = tag.children.as_slice() else {
                        return Err(unsupported());
                    };
                    if tag.record_type != RecordType::ProgBinaryTag
                        || name.record_type != RecordType::CString
                        || name.data.as_slice() != wire::utf16("___PPT10")
                        || data.record_type != RecordType::BinaryTagData
                        || data.data.len() != 16
                        || !matches!(
                            RecordType::from(wire::record_type(&data.data)?),
                            RecordType::GridSpacing10Atom | RecordType::SlideTime10Atom
                        )
                        || wire::payload(&data.data)?.len() != 8
                    {
                        return Err(unsupported());
                    }
                },
                _ => return Err(unsupported()),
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
        if refs.shape_ids.is_empty()
            || refs.shape_ids.len() >= 1024
            || fdg.len() != 16
            || actual != refs.shape_ids.len()
            || !(count == actual || (has_background && count + 1 == actual))
            || !refs.connector_shape_ids.is_subset(&refs.shape_ids)
            || !refs.other_shape_reference_ids.is_subset(&refs.shape_ids)
            || !refs.unsupported_dependencies.is_empty()
            || !refs.external_object_ids.is_empty()
            || !refs.blip_ids.is_empty()
            || !refs.sound_ids.is_empty()
            || !refs.hyperlink_ids.is_empty()
            || refs.active_action
        {
            return Err(unsupported());
        }
        let allocation = blank::allocate(&self.working, &self.inserted_records)?;
        let ids = refs
            .shape_ids
            .into_iter()
            .enumerate()
            .map(|(index, id)| (id, allocation.spid_base + index as u32))
            .collect::<BTreeMap<_, _>>();
        let fields = [actual as u32, 0].map(u32::to_le_bytes).concat();
        let normalized = blank::replace_nested(drawing, &[0xf002, 0xf008], &fields)?;
        let mut bytes = wire::payload(&normalized)?.to_vec();
        let mut count = 0;
        super::rewrite_officeart_dg_records(
            &mut bytes,
            allocation.drawing_id as u16,
            allocation.spid_base + ids.len() as u32 - 1,
            &mut count,
        )?;
        if count != 1 {
            return Err(unsupported());
        }
        let empty = BTreeMap::new();
        super::rewrite_officeart_records(&mut bytes, &empty, &empty, &empty, &empty, &ids)?;
        let record = blank::replace_nested(source, &[RecordType::PPDrawing.as_u16()], &bytes)?;
        let record = super::grids::without_grid_spacing(record)?;
        let group = self.working.document.edit().slide_group(index)?;
        Ok(super::SlidePayload {
            record,
            group,
            master_id,
            pictures: Vec::new(),
        })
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
