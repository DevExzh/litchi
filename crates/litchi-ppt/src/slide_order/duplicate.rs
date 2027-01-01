//! Same-presentation duplication with a fresh drawing and shape cluster.
//! Unlike cross-file transfer, all inherited master links remain local.
use super::{Error, Position, Refusal, Result, Transaction, blank};
use crate::{RecordType, record_wire as wire};
use std::collections::BTreeMap;

mod comments;
mod resources;
mod timing;
use resources::Resources;

fn bad_notes() -> Error {
    problem(
        "the speaker notes do not identify one notes page and slide. Repair the notes in PowerPoint",
    )
}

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
        let notes = super::read_payload_u32(atom, 24)?;
        let extensions = timing::check(source)?;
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
        let lost_effects = owner.animation_warnings.len() - self.animation_warnings.len();
        super::order::outline(&owner.working, index)?;
        let mut resources = Resources::default();
        let allocation = blank::allocate(&self.working, &self.inserted_records)?;
        let mut record = self.copy_page(bytes, allocation, extensions.timed, &mut resources)?;
        if extensions.comments {
            comments::reindex(self, &mut record, &mut resources)?;
        }
        let group = owner.working.document.edit().slide_group(index)?;
        let mut payload = super::SlidePayload {
            record,
            group,
            master_id,
            pictures: Vec::new(),
        };
        let mut note_id = 0;
        let mut page = None;
        if notes != 0 {
            let doc = &self.working.document;
            let list = doc
                .structure()
                .notes_list_child_index()
                .ok_or_else(bad_notes)?;
            let mut persist = None;
            for entry in &doc.record().children[list].children {
                let id = super::read_payload_u32(&entry.data, 12)?;
                if id == notes
                    && persist
                        .replace(super::read_payload_u32(&entry.data, 0)?)
                        .is_some()
                {
                    return Err(bad_notes());
                }
                note_id = note_id.max(id);
            }
            let reader = self.working_presentation()?;
            let persist = persist.ok_or_else(bad_notes)?;
            let bytes = reader.record_bytes_in_snapshot(persist)?;
            let atom = blank::find_nested(bytes, &[RecordType::NotesAtom as u16])?
                .ok_or_else(bad_notes)?;
            let owner = super::read_payload_u32(atom, 8)?;
            let owner_index = doc
                .slides()
                .iter()
                .position(|s| s.slide_id() == owner)
                .ok_or_else(bad_notes)?;
            let slide = reader.slide_at(owner_index)?.ok_or_else(bad_notes)?;
            if slide
                .speaker_notes()?
                .is_none_or(|p| p.notes_id() != notes || p.persist_id() != persist)
            {
                return Err(bad_notes());
            }
            // PowerPoint displays a shared page on the first referring
            // slide only, even when NotesAtom names a later slide.
            let mut visible = true;
            for earlier in &self.document.slides()?[..from.get()] {
                let pid = earlier.persist_id();
                let record = match self.inserted_records.get(&pid) {
                    Some(bytes) => bytes,
                    None => reader.record_bytes_in_snapshot(pid)?,
                };
                let atom = blank::find_nested(record, &[RecordType::SlideAtom as u16])?
                    .ok_or_else(bad_notes)?;
                if super::read_payload_u32(atom, 24)? == notes {
                    visible = false;
                    break;
                }
            }
            if visible {
                page = Some((reader, persist));
                note_id = note_id
                    .checked_add(1)
                    .filter(|id| *id <= 0x7fff_ffff)
                    .ok_or_else(bad_notes)?;
            } else {
                note_id = 0;
            }
            payload.record[32..36].copy_from_slice(&note_id.to_le_bytes());
        }
        self.insert_payloads(destination, vec![payload])?;
        if let Some((reader, persist)) = page {
            let slide = self.document.slides()?[destination.get()];
            resources.reserve_slide(slide.persist_id());
            self.copy_notes(
                reader.record_bytes_in_snapshot(persist)?,
                note_id,
                slide.slide_id(),
                &mut resources,
            )?;
        }
        resources.publish(self)?;
        if lost_effects != 0 {
            self.animation_warnings.push(format!(
                "Removed {lost_effects} text animation targets on slide {} because the copy replaces their text.",
                destination.get()+1
            ));
        }
        Ok(())
    }

    fn copy_notes(
        &self,
        bytes: &[u8],
        id: u32,
        slide_id: u32,
        resources: &mut Resources,
    ) -> Result<()> {
        let atom =
            blank::find_nested(bytes, &[RecordType::NotesAtom as u16])?.ok_or_else(bad_notes)?;
        if atom.len() != 16 || bytes.get(8..24) != Some(atom) {
            return Err(bad_notes());
        }
        let allocation = blank::allocate(&self.working, &self.inserted_records)?;
        let mut page = self.copy_page(bytes, allocation, timing::check(bytes)?.timed, resources)?;
        page[16..20].copy_from_slice(&slide_id.to_le_bytes());
        let pid = resources.insert(self, &page)?;
        let doc = resources
            .document
            .as_deref()
            .unwrap_or(self.working.document.bytes());
        let doc = super::notes::update_list(doc, id, pid, true)?;
        let doc = blank::register_inserted_drawings(&doc, &self.inserted_records)?;
        resources.document = Some(blank::register_inserted_drawings(
            &doc,
            &BTreeMap::from([(pid, page)]),
        )?);
        Ok(())
    }

    fn copy_page(
        &self,
        source: &[u8],
        allocation: blank::Allocation,
        timed: bool,
        resources: &mut Resources,
    ) -> Result<Vec<u8>> {
        let (root, consumed) = crate::Record::parse(source, 0, &self.working.limits)?;
        if consumed != source.len()
            || !matches!(root.record_type, RecordType::Slide | RecordType::Notes)
        {
            return Err(unsupported());
        }

        for record in &root.children {
            match record.record_type {
                RecordType::SlideAtom
                | RecordType::NotesAtom
                | RecordType::SSSlideInfoAtom
                | RecordType::PPDrawing
                | RecordType::HeadersFooters => {},
                _ if record.record_type_raw == 0x07f0 => {},
                RecordType::CString if record.instance == 3 && record.version == 0 => {},
                RecordType::RoundTripContentMasterId12Atom if record.data.len() == 8 => {},
                RecordType::RoundTripCompositeMasterId12Atom if record.data.len() == 4 => {},
                RecordType::RoundTripTheme12Atom
                | RecordType::RoundTripColorMapping12Atom
                | RecordType::RoundTripShapeCheckSumForCustomLayouts12Atom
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
            if !refs.hyperlink_ids.is_empty() {
                return Err(problem(
                    "the slide references a missing hyperlink. Repair the link in PowerPoint",
                ));
            }
        }
        // Some producers omit group members or the background from csp.
        // Count the physical FSPs and write that count on the new drawing.
        // Unattached connector ends use zero, which is not a shape ID.
        let detached = refs.connector_shape_ids.remove(&0);
        // Legacy AnimationInfo belongs to its shape and has no separate
        // shape ID. The build and timing targets live in the PPT10 tag.
        if refs.active_action && refs.external_object_ids.is_empty() {
            return Err(problem(
                "the slide has a macro or program action. Duplicate it in PowerPoint",
            ));
        }
        if refs.shape_ids.is_empty()
            || refs.shape_ids.len() >= 1024
            || fdg.len() != 16
            || actual != refs.shape_ids.len()
            || !refs.connector_shape_ids.is_subset(&refs.shape_ids)
            || !refs.other_shape_reference_ids.is_subset(&refs.shape_ids)
        {
            return Err(unsupported());
        }
        let objects = resources.objects(self, &refs.external_object_ids)?;
        if !refs.blip_ids.is_empty() {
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
        let mut ids = BTreeMap::new();
        for (index, id) in refs.shape_ids.into_iter().enumerate() {
            let offset = if timed { id % 1024 } else { index as u32 };
            ids.insert(id, allocation.spid_base + offset);
        }
        if detached {
            ids.insert(0, 0);
        }
        // All identity fields have fixed widths. Keep one copy of the
        // complete page, including any unmodelled shape properties.
        let mut record = source.to_vec();
        let at = drawing.as_ptr() as usize - source.as_ptr() as usize + 8;
        let bytes = &mut record[at..at + wire::payload(drawing)?.len()];
        let count_at = fdg.as_ptr() as usize - drawing.as_ptr() as usize;
        bytes[count_at..count_at + 4].copy_from_slice(&(actual as u32).to_le_bytes());
        let mut count = 0;
        super::rewrite_officeart_dg_records(
            bytes,
            allocation.drawing_id as u16,
            *ids.values().next_back().ok_or_else(unsupported)?,
            &mut count,
        )?;
        if count != 1 {
            return Err(unsupported());
        }
        let empty = BTreeMap::new();
        super::rewrite_officeart_records(bytes, &empty, &empty, &objects, None, &ids)?;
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
