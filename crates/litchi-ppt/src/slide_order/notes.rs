//! Attach and detach speaker notes in one persisted edit. The slide and
//! notes page point to one another by semantic IDs, not persist IDs.
use super::{
    Error, FormattingChange, Position, Refusal, Result, Transaction, blank,
    records::{self, Owner, Rewrite},
};
use crate::{RecordType as T, record_wire as wire};
use std::{
    collections::{BTreeMap, BTreeSet},
    sync::Arc,
};

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "notes",
        reason: "a notes page requires unique slide and notes references and an existing notes master",
    })
}

fn page_record(slide_id: u32, text: &str, allocation: blank::Allocation) -> Result<Vec<u8>> {
    use crate::writer::notes::{NotesContainerBuilder, NotesPage};
    let page = NotesPage::simple(slide_id, text);
    let record = NotesContainerBuilder::new(page, allocation.drawing_id)
        .build()
        .map_err(|_| unsupported())?;
    // The writer numbers a fresh drawing by its drawing ID. In a saved
    // presentation the next free cluster need not equal that ID.
    super::order::page(&record)?;
    let drawing = blank::find_nested(&record, &[T::PPDrawing.as_u16()])?.ok_or_else(unsupported)?;
    let mut data = wire::payload(drawing)?.to_vec();
    let mut count = 0;
    let mut ids = BTreeMap::new();
    for offset in 0..3 {
        ids.insert(
            (allocation.drawing_id << 10) + offset,
            allocation.spid_base + offset,
        );
    }
    super::rewrite_officeart_dg_records(
        &mut data,
        allocation.drawing_id as u16,
        allocation.spid_base + 2,
        &mut count,
    )?;
    if count != 1 {
        return Err(unsupported());
    }
    let empty = BTreeMap::new();
    super::rewrite_officeart_records(&mut data, &empty, &empty, &empty, &empty, &ids)?;
    blank::replace_nested(&record, &[T::PPDrawing.as_u16()], &data)
}

/// Copy the notes list without changing unrelated entries. If absent, its
/// slot follows the presentation slide list ([MS-PPT] 2.4.1).
fn update_list(document: &[u8], id: u32, persist: u32, insert: bool) -> Result<Vec<u8>> {
    let mut slides = None;
    let mut notes = None;
    let mut offset = wire::HEADER_LEN;
    for child in wire::children(document)? {
        let child = child?;
        offset += child.len();
        if wire::record_type(child)? == T::SlideListWithText.as_u16() {
            match wire::record_instance(child)? {
                0 if slides.is_none() => slides = Some(offset),
                1 => {},
                2 if notes.is_none() => notes = Some((offset - child.len(), child)),
                _ => return Err(unsupported()),
            }
        }
    }
    let slot = slides.ok_or_else(unsupported)?;
    let (start, original) = notes.unwrap_or((slot, &[]));
    if start != slot {
        return Err(unsupported());
    }
    let mut ids = BTreeSet::new();
    let mut persists = BTreeSet::new();
    let mut removed = false;
    let mut body = Vec::new();
    if !original.is_empty() {
        for atom in wire::children(original)? {
            let atom = atom?;
            if atom.len() != 28
                || atom[..2] != [0, 0]
                || wire::record_type(atom)? != T::SlidePersistAtom.as_u16()
            {
                return Err(unsupported());
            }
            let pid = super::read_payload_u32(atom, 8)?;
            let key = super::read_payload_u32(atom, 20)?;
            if !ids.insert(key) || !persists.insert(pid) {
                return Err(unsupported());
            }
            if key == id || pid == persist {
                if insert || key != id || pid != persist {
                    return Err(unsupported());
                }
                removed = true;
            } else {
                body.extend_from_slice(atom);
            }
        }
    }
    if insert {
        let list = crate::writer::records::create_slide_list_with_text_notes(&[(persist, id)])
            .map_err(|_| unsupported())?;
        body.extend_from_slice(wire::payload(&list)?);
    } else if !removed {
        return Err(unsupported());
    }
    let mut bytes = document[wire::HEADER_LEN..start].to_vec();
    if !body.is_empty() {
        bytes.extend(wire::encode(T::SlideListWithText.as_u16(), 15, 2, &body)?);
    }
    bytes.extend_from_slice(&document[start + original.len()..]);
    Ok(wire::rebuild(document, &bytes)?)
}

impl Transaction {
    pub(crate) fn change_notes_page(
        &mut self,
        position: Position,
        text: Option<&str>,
    ) -> Result<()> {
        self.require_position(position)?;
        self.require_change_allowed()?;
        if !self.inserted_records.is_empty() {
            return Err(Error::Refused(Refusal::UncommittedSlideDependency));
        }
        let projected = self.document.slides()?[position.get()];
        let index = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == projected.persist_id())
            .ok_or_else(unsupported)?;
        let reader = self.working_presentation()?;
        let slide = reader.slide_at(index)?.ok_or_else(unsupported)?;
        let current = slide.speaker_notes()?;
        let owner = Owner::Slide(Position::new(index));
        let source = records::owner_record(&self.working, owner)?;
        super::order::document(self.working.document.bytes())?;
        super::order::page(&source)?;
        let atom =
            blank::find_nested(&source, &[T::SlideAtom.as_u16()])?.ok_or_else(unsupported)?;
        if atom.len() != 32 || atom[..2] != [2, 0] {
            return Err(unsupported());
        }
        let old_id = super::read_payload_u32(atom, 24)?;
        let document = self.working.document.bytes();
        let mut changes = Vec::with_capacity(3);
        let (id, persist) = match (text, current) {
            (Some(value), None) if old_id == 0 => {
                if value.is_empty()
                    || value.contains(['\0', '\r', '\n', '\u{b}'])
                    || value.trim() != value
                {
                    return Err(Error::Refused(Refusal::InvalidElementValue {
                        element: "notes",
                        reason: "supply one nonempty line without surrounding whitespace",
                    }));
                }
                // New notes always use the formatted writer's TextCharsAtom.
                let encoded_bytes = value.encode_utf16().count().saturating_mul(2);
                crate::text_edit::check_slide_text_bytes(encoded_bytes)?;
                if encoded_bytes > self.working.limits.max_record_bytes() {
                    return Err(super::PackageError::ResourceLimit(
                        "PPT notes text exceeds the record limit".into(),
                    )
                    .into());
                }
                if reader.masters()?.notes().is_none() {
                    return Err(unsupported());
                }
                let persist = super::next_persist_id(&self.working, &self.inserted_records)?;
                (projected.slide_id(), persist)
            },
            (None, Some(page))
                if old_id == page.notes_id() && page.slide_id_ref() == projected.slide_id() =>
            {
                super::order::page(&super::persisted_record(&self.working, page.persist_id())?)?;
                (old_id, page.persist_id())
            },
            _ => return Err(unsupported()),
        };
        for (i, other) in reader.slides()?.iter().enumerate() {
            if i == index {
                continue;
            }
            if other.record().children.first().map(|r| r.record_type) != Some(T::SlideAtom) {
                return Err(unsupported());
            }
            let mut atoms = other.record().find_children(T::SlideAtom).into_iter();
            let sibling = atoms.next().ok_or_else(unsupported)?;
            if atoms.next().is_some() || super::read_payload_u32(&sibling.data, 16)? == id {
                return Err(unsupported());
            }
        }
        let mut updated = update_list(document, id, persist, text.is_some())?;
        if let Some(value) = text {
            let allocation = blank::allocate(&self.working, &self.inserted_records)?;
            let record = page_record(projected.slide_id(), value, allocation)?;
            let inserted = BTreeMap::from([(persist, record)]);
            updated = blank::register_inserted_drawings(&updated, &inserted)?;
            changes.push(Rewrite {
                owner: Owner::Persist(persist),
                before: Arc::from([]),
                after: Arc::from(inserted.into_values().next().ok_or_else(unsupported)?),
            });
        }
        let mut data = wire::payload(atom)?.to_vec();
        data[16..20].copy_from_slice(&if text.is_some() { id } else { 0 }.to_le_bytes());
        let after = blank::replace_nested(&source, &[T::SlideAtom.as_u16()], &data)?;
        changes.push(Rewrite {
            owner,
            before: source.into(),
            after: after.into(),
        });
        changes.push(Rewrite {
            owner: Owner::Document,
            before: Arc::from(document),
            after: updated.into(),
        });
        self.working = records::publish(&self.working, &changes)?;
        if text.is_some() {
            blank::validate(&self.working)?;
        }
        let reopened = self.working_presentation()?;
        let selected = reopened.slide_at(index)?.ok_or_else(unsupported)?;
        if selected.slide_id() != projected.slide_id()
            || selected
                .speaker_notes()?
                .map(|page| page.text())
                .transpose()?
                != text
        {
            return Err(unsupported());
        }
        self.live_document_changed = true;
        self.formatting
            .push(FormattingChange::Element(records::ElementChange {
                rewrites: changes,
            }));
        Ok(())
    }
}
