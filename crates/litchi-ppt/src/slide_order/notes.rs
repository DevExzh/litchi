//! Attach and detach speaker notes in one persisted edit. The slide and
//! notes page point to one another by semantic IDs, not persist IDs.
use super::{
    Error, FormattingChange, Position, Refusal, Result, Transaction, blank,
    records::{self, Owner, Rewrite},
};
use crate::embedded::object::Editor;
use crate::{RecordType as T, record_wire as wire};
use std::{
    collections::{BTreeMap, BTreeSet, HashMap, HashSet},
    sync::Arc,
};

fn unsupported() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "notes",
        reason: "check the slide and notes references in PowerPoint and use set for an existing page",
    })
}

/// Only the first forward link to a shared page is displayed by PowerPoint.
fn slide_link(before: &[u8], owner: Owner, id: u32) -> Result<Rewrite> {
    let path = &[T::SlideAtom as u16];
    let atom = blank::find_nested(before, path)?.ok_or_else(unsupported)?;
    let mut data = wire::payload(atom)?.to_vec();
    data.get_mut(16..20)
        .ok_or_else(unsupported)?
        .copy_from_slice(&id.to_le_bytes());
    Ok(Rewrite {
        owner,
        before: before.into(),
        after: blank::replace_nested(before, path, &data)?.into(),
    })
}

/// Change only the back-reference of a surviving notes page.
fn transfer_page(before: &[u8], persist: u32, slide: u32, atom: &[u8]) -> Result<Rewrite> {
    let mut data = wire::payload(atom)?.to_vec();
    data.get_mut(..4)
        .ok_or_else(unsupported)?
        .copy_from_slice(&slide.to_le_bytes());
    Ok(Rewrite {
        owner: Owner::Persist(persist),
        before: before.into(),
        after: blank::replace_nested(before, &[T::NotesAtom as u16], &data)?.into(),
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
    super::rewrite_officeart_records(&mut data, &empty, &empty, &empty, Some(&empty), &ids)?;
    blank::replace_nested(&record, &[T::PPDrawing.as_u16()], &data)
}

/// Copy the notes list without changing unrelated entries. If absent, its
/// slot follows the presentation slide list ([MS-PPT] 2.4.1).
pub(super) fn update_list(document: &[u8], id: u32, persist: u32, insert: bool) -> Result<Vec<u8>> {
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
    pub(crate) fn set_notes_format(
        &mut self,
        slide: Position,
        direction: Option<crate::text_run::ParagraphTextDirection>,
        language: Option<crate::text_edit::TextLanguage>,
    ) -> Result<()> {
        use crate::text_edit::{TextStyle, runs};
        self.require_position(slide)?;
        let projected = self.document.slides()?[slide.get()];
        let index = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == projected.persist_id())
            .ok_or_else(unsupported)?;
        let reader = self.working_presentation()?;
        let selected = reader.slide_at(index)?.ok_or_else(unsupported)?;
        let page = selected.speaker_notes()?.ok_or_else(unsupported)?;
        let [id] = *page.body_shape_ids()?.as_slice() else {
            return Err(unsupported());
        };
        let owner = Owner::Persist(page.persist_id());
        let before = reader.record_bytes_in_snapshot(page.persist_id())?;
        let mut defaults = super::effective::Defaults::default();
        if let Some(master) = reader.masters()?.notes() {
            defaults.masters.push(master.record());
        }
        let limits = runs::interaction_limits_for_source(self.working.limits);
        let after = runs::rewrite_textbox(before, id, &|records| {
            let span = 0..runs::text_units(records)? + 1;
            let mut changed = None;
            if direction.is_some() {
                let mut style = TextStyle::default();
                style.paragraph.direction = direction;
                changed =
                    runs::style_body(records, span.clone(), &style, false, limits, &defaults)?;
            }
            if let Some(language) = language {
                let split;
                let current = if let Some(data) = &changed {
                    split = wire::sequence(data)?;
                    &split[..]
                } else {
                    records
                };
                if let Some(data) = runs::language::rewrite(current, span, language)? {
                    return Ok(Some(data));
                }
            }
            Ok(changed)
        })?;
        if let Some(after) = after {
            self.require_change_allowed()?;
            self.publish_element(vec![Rewrite {
                owner,
                before: before.into(),
                after: after.into(),
            }])?;
        }
        Ok(())
    }

    /// A notes list entry makes its page live even after the slide goes
    /// away. `PowerPoint` rejects the dangling `NotesAtom.slideIdRef`. Leave
    /// detached pages intact for undo. Transfer a shared page only when its
    /// owner was deleted, using the first reference in the final slide order.
    ///
    /// Leaves the record editor in `editor` when it had to open one, so that
    /// the caller can go on with it.
    pub(super) fn without_orphaned_notes(
        &self,
        editor: &mut Option<Editor>,
        pages: &mut Vec<Rewrite>,
    ) -> Result<Option<Vec<u8>>> {
        let doc = &self.working.document;
        let Some(index) = doc.structure().notes_list_child_index() else {
            return Ok(None);
        };
        // Resolve the projected order once, including earlier deletions.
        // A newly inserted slide can reuse the number of a deleted slide,
        // but cannot own its notes.
        let projected;
        let slides = if self.structural.is_empty() {
            doc.slides()
        } else {
            projected = self.document.slides()?;
            &projected
        };
        // Attaching or detaching a notes page changes SlideAtom.notesIdRef
        // and the notes list together. While the list is as it was, the
        // slides of the opened source still name the right pages.
        let same_pages = || {
            let source = &self.source.document;
            self.structural.is_empty()
                && source
                    .structure()
                    .notes_list_child_index()
                    .is_some_and(|i| {
                        source.record().children.get(i) == doc.record().children.get(index)
                    })
        };
        let mut removed = HashSet::new();
        let mut affected = HashSet::new();
        for change in &self.structural {
            if let super::StructuralChange::Remove(slide) = change
                && let Ok(Some(atom)) =
                    blank::find_nested(&slide.payload.record, &[T::SlideAtom as u16])
                && atom.len() == 32
            {
                let id = super::read_payload_u32(atom, 24)?;
                if id != 0 {
                    removed.insert(super::read_payload_u32(&slide.payload.group[0].data, 12)?);
                    affected.insert(id);
                }
            }
        }
        let opened = self
            .opened
            .as_ref()
            // Earlier text and style edits can change a page without
            // changing the notes list. Transfer its working record.
            .filter(|_| {
                (removed.is_empty() && self.changes.is_empty()) || self.formatting.is_empty()
            })
            .filter(|_| !self.live_document_changed || same_pages());
        if opened.is_none() && editor.is_none() {
            *editor = Some(super::records_of(&self.working)?);
        }
        let record_of = |id| match (opened, &*editor) {
            (Some(source), _) => source.0.record_bytes_in_snapshot(id).ok(),
            (None, Some(editor)) => editor.source_record(id).ok(),
            (None, None) => None,
        };
        let mut kept = HashMap::new();
        let mut shared = HashMap::new();
        for slide in slides {
            // SlideAtom.notesIdRef is the forward link. An old NotesAtom
            // can still name a slide ID since reused by a different page.
            let Some(record) = self
                .inserted_records
                .get(&slide.persist_id())
                .map(Vec::as_slice)
                .or_else(|| record_of(slide.persist_id()))
            else {
                return Ok(None);
            };
            let Ok(Some(atom)) = blank::find_nested(record, &[T::SlideAtom.as_u16()]) else {
                return Ok(None);
            };
            if atom.len() != 32 {
                return Ok(None);
            }
            let id = super::read_payload_u32(atom, 24)?;
            let first = *kept.entry(id).or_insert(slide.slide_id());
            if id != 0 && !self.changes.is_empty() && first != slide.slide_id() {
                shared
                    .entry(id)
                    .or_insert_with(|| vec![first])
                    .push(slide.slide_id());
                affected.insert(id);
            }
        }
        let mut positions = HashMap::new();
        if !shared.is_empty() {
            for (index, slide) in doc.slides().iter().enumerate() {
                positions.insert(slide.slide_id(), index);
            }
        }
        let keep_page = |entry: &[u8], pages: &mut Vec<Rewrite>| -> Result<bool> {
            let id = super::read_payload_u32(entry, 20)?;
            let Some(&slide) = kept.get(&id) else {
                return Ok(false);
            };
            if !affected.contains(&id) {
                return Ok(true);
            }
            let persist = super::read_payload_u32(entry, 8)?;
            let page = record_of(persist).ok_or_else(unsupported)?;
            let atom = blank::find_nested(page, &[T::NotesAtom as u16])?.ok_or_else(unsupported)?;
            let owner = super::read_payload_u32(atom, 8)?;
            if removed.contains(&owner) {
                pages.push(transfer_page(page, persist, slide, atom)?);
            } else if let Some(links) = shared.get(&id)
                && let Some(at) = links.iter().position(|&s| s == owner)
                && let Some(&original) = positions.get(&owner)
            {
                // Clear only stale links that crossed the owner in this reorder.
                for link in &links[..at] {
                    if let Some(&index) = positions.get(link)
                        && index > original
                    {
                        let before =
                            record_of(doc.slides()[index].persist_id()).ok_or_else(unsupported)?;
                        pages.push(slide_link(before, Owner::Slide(Position::new(index)), 0)?);
                    }
                }
            }
            Ok(true)
        };
        let before = doc.bytes();
        super::objects::filter(before, &mut |list| {
            if wire::record_type(list)? != T::SlideListWithText.as_u16()
                || wire::record_instance(list)? != 2
            {
                return Ok(None);
            }
            // Records after a SlidePersistAtom belong to the same page.
            let mut orphaned = false;
            let filtered = super::objects::filter(list, &mut |entry| {
                if wire::record_type(entry)? == T::SlidePersistAtom.as_u16() {
                    orphaned = entry.len() == 28 && !keep_page(entry, pages)?;
                }
                Ok(orphaned.then(Vec::new))
            })?;
            Ok(filtered.map(|r| {
                if r.len() == wire::HEADER_LEN {
                    Vec::new()
                } else {
                    r
                }
            }))
        })
    }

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
        let owner = Owner::Slide(Position::new(index));
        let source = records::owner_record(&self.working, owner)?;
        let atom =
            blank::find_nested(&source, &[T::SlideAtom.as_u16()])?.ok_or_else(unsupported)?;
        if atom.len() != 32 || atom[..2] != [2, 0] || source.get(8..40) != Some(atom) {
            return Err(unsupported());
        }
        let old_id = super::read_payload_u32(atom, 24)?;
        let document = self.working.document.bytes();
        let mut changes = Vec::with_capacity(3);
        let (id, persist) = match text {
            Some(value) if old_id == 0 => {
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
                let persist = super::next_persist_id(
                    &self.allocation_base,
                    &self.working,
                    &self.inserted_records,
                )?;
                // A retained page may still use the ID of a slide that
                // detached it. Keep existing IDs and use a free one.
                let mut id = projected.slide_id();
                let doc = &self.working.document;
                if let Some(list) = doc.structure().notes_list_child_index() {
                    let mut max = 0;
                    let mut taken = false;
                    for entry in &doc.record().children[list].children {
                        let key = super::read_payload_u32(&entry.data, 12)?;
                        max = max.max(key);
                        taken |= key == id;
                    }
                    if taken {
                        id = max
                            .checked_add(1)
                            .filter(|v| *v <= 0x7fff_ffff)
                            .ok_or_else(unsupported)?;
                    }
                }
                (id, Some(persist))
            },
            None if old_id != 0 => (old_id, None),
            _ => return Err(unsupported()),
        };
        let slides = reader.slides()?;
        let mut survivor = None;
        for (i, other) in slides.iter().enumerate() {
            if i == index {
                continue;
            }
            let mut atoms = other.record().find_children(T::SlideAtom).into_iter();
            let sibling = atoms.next().ok_or_else(unsupported)?;
            if atoms.next().is_some() {
                return Err(unsupported());
            }
            if super::read_payload_u32(&sibling.data, 16)? == id
                && (text.is_some() || survivor.replace(other).is_some())
            {
                return Err(unsupported());
            }
        }
        let mut updated = if let Some(persist) = persist {
            update_list(document, id, persist, true)?
        } else if let Some(other) = survivor {
            // Exactly one slide can match NotesAtom.slideIdRef. Preserve
            // the page and list entry. Only transfer the back-reference
            // if the slide being detached owns it.
            match slide.speaker_notes() {
                Ok(Some(page)) => {
                    let before = reader.record_bytes_in_snapshot(page.persist_id())?;
                    let path = &[T::NotesAtom as u16];
                    let atom = blank::find_nested(before, path)?.ok_or_else(unsupported)?;
                    changes.push(transfer_page(
                        before,
                        page.persist_id(),
                        other.slide_id(),
                        atom,
                    )?);
                },
                Err(error) => {
                    if other
                        .speaker_notes()?
                        .is_none_or(|page| page.notes_id() != id)
                    {
                        return Err(error.into());
                    }
                },
                Ok(None) => return Err(unsupported()),
            }
            Vec::new()
        } else {
            let page = slide.speaker_notes()?.ok_or_else(unsupported)?;
            update_list(document, id, page.persist_id(), false)?
        };
        if let (Some(value), Some(persist)) = (text, persist) {
            let masters = reader.masters()?;
            let inserted = if masters.notes().is_some() {
                let allocation = blank::allocate(&self.working, &self.inserted_records)?;
                BTreeMap::from([(
                    persist,
                    page_record(projected.slide_id(), value, allocation)?,
                )])
            } else {
                let main = masters.main().first().ok_or_else(unsupported)?;
                let dimensions = reader.document_atom()?.ok_or_else(unsupported)?;
                let scheme = main
                    .record()
                    .children
                    .iter()
                    .find(|r| {
                        r.record_type_raw == crate::writer::notes::record_type::COLOR_SCHEME_ATOM
                            && r.instance == 1
                            && r.data.len() == 32
                    })
                    .ok_or_else(unsupported)?;
                let mut allocations = blank::Allocator::new(&self.working, &self.inserted_records)?;
                let mut build = |reference: u32, flags: u32, body| -> Result<Vec<u8>> {
                    let a = allocations.next()?;
                    let fields = [reference, flags].map(u32::to_le_bytes).concat();
                    let atom = wire::encode(T::NotesAtom as u16, 1, 0, &fields)?;
                    let drawing = crate::writer::master_drawing::notes::drawing(
                        &dimensions,
                        a.drawing_id,
                        a.spid_base,
                        body,
                    )?;
                    let colors = wire::encode(scheme.record_type_raw, 0, 1, &scheme.data)?;
                    Ok(wire::container(
                        T::Notes as u16,
                        0,
                        &[atom, drawing, colors],
                    )?)
                };
                let page = build(projected.slide_id(), 7, Some(value))?;
                let mut records = BTreeMap::from([(persist, page)]);
                let master =
                    super::next_persist_id(&self.allocation_base, &self.working, &records)?;
                records.insert(master, build(main.identity().master_id(), 2, None)?);
                let path = &[T::DocumentAtom as u16];
                let atom = blank::find_nested(&updated, path)?.ok_or_else(unsupported)?;
                let mut data = wire::payload(atom)?.to_vec();
                data[24..28].copy_from_slice(&master.to_le_bytes());
                updated = blank::replace_nested(&updated, path, &data)?;
                records
            };
            updated = blank::register_inserted_drawings(&updated, &inserted)?;
            for (pid, record) in inserted {
                changes.push(Rewrite {
                    owner: Owner::Persist(pid),
                    before: Arc::from([]),
                    after: record.into(),
                });
            }
        }
        changes.push(slide_link(
            &source,
            owner,
            if text.is_some() { id } else { 0 },
        )?);
        if survivor.is_none() {
            changes.push(Rewrite {
                owner: Owner::Document,
                before: Arc::from(document),
                after: updated.into(),
            });
        }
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

#[cfg(test)]
mod tests {
    use super::super::Snapshot;
    use crate::{Package, RecordType};
    use litchi_core::Position;
    use litchi_core::patch::{BlobLimits, PatchLimits};

    const DECK: &[u8] = include_bytes!("../../../../test-data/poi/test-data/slideshow/45543.ppt");

    fn entries(package: &Package) -> Vec<crate::Record> {
        let snapshot = Snapshot::from_bytes(package.to_bytes().unwrap()).unwrap();
        let document = snapshot.document;
        let Some(i) = document.structure().notes_list_child_index() else {
            return vec![];
        };
        let list = &document.record().children[i];
        assert!(!list.children.is_empty());
        assert_eq!(list.record_type, RecordType::SlideListWithText);
        list.children.clone()
    }

    #[test]
    fn removing_slides_detaches_only_their_notes_and_replays_in_both_directions() {
        let source = Package::from_bytes(DECK).unwrap();
        let mut kept = entries(&source);
        let mut edit = source.edit().unwrap();
        for index in [9, 1] {
            edit.remove_slide(Position::new(index)).unwrap();
            kept.remove(index);
        }
        let commit = edit.commit().unwrap();
        assert_eq!(entries(commit.package()), kept);
        let view = commit.package().presentation().unwrap();
        for slide in view.slides().unwrap() {
            let page = slide.speaker_notes().unwrap().unwrap();
            assert_eq!(page.slide_id_ref(), slide.slide_id());
        }
        let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), DECK);
        let limits = PatchLimits::new(
            BlobLimits::new(100, 1 << 24, 1 << 26),
            1 << 20,
            64,
            8,
            4096,
            8 << 20,
        );
        let patch = commit.patch().to_durable(limits).unwrap();
        let replay = source.apply_durable(&patch).unwrap();
        assert_eq!(
            replay.package().to_bytes().unwrap(),
            commit.package().to_bytes().unwrap()
        );
        let restored = replay.package().apply_durable(&patch.inverse()).unwrap();
        assert_eq!(entries(restored.package()), entries(&source));
    }

    #[test]
    fn a_slide_without_objects_still_detaches_its_notes() {
        let source = Package::from_bytes(DECK).unwrap();
        let mut kept = entries(&source);
        kept.remove(8);
        let mut edit = source.edit().unwrap();
        edit.remove_slide(Position::new(8)).unwrap();
        let commit = edit.commit().unwrap();
        assert_eq!(entries(commit.package()), kept);
    }

    #[test]
    fn a_title_edit_detaches_orphans_of_the_source_and_of_the_same_edit() {
        // The outline repeats these titles, so the edit rewrites the document.
        const TITLES: &[u8] =
            include_bytes!("../../../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt");
        let mut raw = Snapshot::from_bytes(TITLES.to_vec())
            .unwrap()
            .edit()
            .unwrap();
        raw.remove_slide(Position::new(0)).unwrap();
        let old = raw.commit().unwrap();
        let damaged = Package::from_bytes(old.snapshot().bytes()).unwrap();
        assert_eq!(entries(&damaged).len(), 2);
        let mut edit = damaged.edit().unwrap();
        edit.set_slide_title(Position::new(0), "abc").unwrap();
        let repaired = edit.commit().unwrap();
        assert_eq!(entries(repaired.package()), entries(&damaged)[1..]);

        let source = Package::from_bytes(TITLES).unwrap();
        let mut edit = source.edit().unwrap();
        edit.remove_notes_page(Position::new(0)).unwrap();
        edit.set_slide_title(Position::new(1), "abc").unwrap();
        let commit = edit.commit().unwrap();
        assert_eq!(entries(commit.package()), entries(&source)[1..]);
    }

    #[test]
    fn an_old_deletion_can_leave_a_notes_page_named_after_a_reused_slide_id() {
        let mut raw = Snapshot::from_bytes(DECK.to_vec()).unwrap().edit().unwrap();
        let index = Position::new(8);
        raw.remove_slide(index).unwrap();
        raw.insert_slide(index).unwrap();
        // Reproduce the old writer's ID collision explicitly. New insertions
        // reserve the ID referenced by the detached NotesAtom.
        let mut group = raw.document.remove_slide(index.get()).unwrap();
        group[0].data[12..16].copy_from_slice(&551u32.to_le_bytes());
        raw.document.insert_slide_group(index.get(), group).unwrap();
        let old = raw.commit().unwrap();
        assert_eq!(old.snapshot().document.slides()[8].slide_id(), 551);
        let source = Package::from_bytes(old.snapshot().bytes()).unwrap();
        let mut kept = entries(&source);
        kept.remove(8);
        let mut edit = source.edit().unwrap();
        edit.set_slide_hidden(index, true).unwrap();
        let repaired = edit.commit().unwrap();
        assert_eq!(entries(repaired.package()), kept);
    }

    #[test]
    fn last_slide_removes_the_notes_list_even_after_an_old_deletion() {
        // The older writer published only the presentation slide list.
        let mut raw = Snapshot::from_bytes(DECK.to_vec()).unwrap().edit().unwrap();
        for _ in 1..11 {
            raw.remove_slide(Position::new(0)).unwrap();
        }
        let old = raw.commit().unwrap();
        let source = Package::from_bytes(old.snapshot().bytes()).unwrap();
        assert_eq!(entries(&source).len(), 11);
        let mut edit = source.edit().unwrap();
        edit.set_slide_hidden(Position::new(0), true).unwrap();
        let repaired = edit.commit().unwrap();
        assert_eq!(entries(repaired.package()), entries(&source)[10..]);
        let undo = repaired
            .package()
            .apply(&repaired.patch().inverse())
            .unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), old.snapshot().bytes());
        let mut edit = repaired.package().edit().unwrap();
        edit.remove_slide(Position::new(0)).unwrap();
        assert!(entries(edit.commit().unwrap().package()).is_empty());
    }
}
