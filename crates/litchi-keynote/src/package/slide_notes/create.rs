//! Create a private note and storage in the slide's own component.

use super::*;
use crate::package::structure::{
    StructureError, StructureLimit,
    wire::{self, Fields, Writer},
    workspace::Workspace,
};
use litchi_iwa_core::{ArchiveObject, archive::ObjectReferenceTransition};

const SLIDE_NOTE: u32 = 27;
const NOTE_STORAGE: u32 = 1;

fn structural(error: StructureError) -> Error {
    match error {
        StructureError::Limit {
            kind,
            observed,
            maximum,
        } => Error::Limit {
            kind: match kind {
                StructureLimit::EntryBytes => LimitKind::EntryBytes,
                StructureLimit::OutputBytes => LimitKind::OutputBytes,
                StructureLimit::WireBytes => LimitKind::WireBytes,
                StructureLimit::WireFields => LimitKind::WireFields,
                StructureLimit::WireNesting => LimitKind::WireNesting,
                StructureLimit::Work => LimitKind::WireWork,
            },
            observed,
            maximum,
        },
        StructureError::Allocation(amount) => Error::Allocation { amount },
        StructureError::UnsupportedRegistry | StructureError::UnsupportedContent(_) => {
            Error::Refused(Refusal::UnsupportedSource)
        },
        _ => Error::InvalidSource,
    }
}

impl Package {
    /// Add plain speaker notes to a slide with absent or empty notes.
    ///
    /// # Errors
    ///
    /// Refuses empty text, an existing nonempty note, inline markers or a
    /// source without an editable slide and package registry. Use
    /// [`Self::edit_slide_notes`] to replace an existing note.
    pub fn add_slide_notes<'s>(
        &self,
        selector: impl Into<SlideSelector<'s>>,
        text: &str,
    ) -> Result<Commit, Error> {
        let position = resolve_position(self, selector.into())?;
        if text.is_empty() {
            return Err(Refusal::EmptyNotes.into());
        }
        if let Some(current) = notes_snapshot_at(self, position)? {
            if !current.text.is_empty() {
                return Err(Refusal::NotesAlreadyPresent.into());
            }
            let mut edit = self.edit_slide_notes(position.get())?;
            edit.set(text)?;
            return edit.commit();
        }
        validate_replacement(text)?;
        validate_candidate_text_memory(self, "", TextSpan::default(), text)?;
        let inverse_span = TextSpan::new(
            TextPosition::ZERO,
            TextPosition::from_utf16_code_units(utf16_len(text)?),
        )
        .map_err(|_| Error::InvalidSource)?;
        let catalog = physical_catalog(self)?;
        if !catalog.source_is_exact() {
            return Err(Refusal::UnsupportedSource.into());
        }
        let slide = self
            .slide_record_at(position.get())
            .map_err(map_read_error)?
            .ok_or(Error::InvalidSource)?
            .slide_identifier;
        let mut workspace = Workspace::new(self).map_err(structural)?;
        let member = workspace.component_of(slide).ok_or(Error::InvalidSource)?;
        let note = workspace.allocate().map_err(structural)?;
        let storage = workspace.allocate().map_err(structural)?;
        let limits = workspace.archive_limits();
        let mut note_object = ArchiveObject::new(
            note,
            vec![RawMessage {
                type_: NOTE_MESSAGE_TYPE,
                data: Writer::new().reference(NOTE_STORAGE, storage).finish(),
            }],
            limits,
        )
        .map_err(map_core_error)?;
        note_object.archive_info.message_infos[0]
            .object_references
            .push(storage);
        // TSWP.StorageArchive.KindType.NOTE, plain text, in_document.
        let storage_object = ArchiveObject::new(
            storage,
            vec![RawMessage {
                type_: STORAGE_MESSAGE_TYPE,
                data: Writer::new()
                    .varint(1, 4)
                    .string(3, text)
                    .boolean(10, true)
                    .finish(),
            }],
            limits,
        )
        .map_err(map_core_error)?;
        for object in [note_object, storage_object] {
            workspace.insert(&member, object).map_err(structural)?;
        }
        attach(&mut workspace, slide, note)?;
        let component = workspace
            .registry
            .component_for_member(&member)
            .ok_or(Error::InvalidSource)?
            .identifier;
        for id in [note, storage] {
            if workspace
                .registry
                .components()
                .any(|entry| entry.uuid_of(id).is_some())
            {
                return Err(Error::InvalidSource);
            }
            let uuid = workspace.clone_uuid(None, id).map_err(structural)?;
            workspace
                .registry
                .component_mut(component)
                .ok_or(Error::InvalidSource)?
                .add_object_uuid(id, uuid);
        }
        let target: Arc<[u8]> = workspace.publish().map_err(structural)?.into();
        let package = self
            .structure_reopen_shared(Arc::clone(&target))
            .map_err(map_read_error)?;
        verify(self, &package, position, note, storage, text)?;
        let source = catalog.shared_source();
        Ok(Commit {
            package,
            patch: Patch {
                source_fingerprint: fingerprint(&source),
                target_fingerprint: fingerprint(&target),
                source,
                target,
                position,
                note_identifier: note,
                storage_identifier: storage,
                graph: Graph::Created,
                span: TextSpan::default(),
                inverse_span,
                before: Arc::new(String::new()),
                after: Arc::new(try_owned_text(text)?),
            },
            diagnostics: Diagnostics::structural(),
        })
    }
}

fn attach(workspace: &mut Workspace<'_>, slide: u64, note: u64) -> Result<(), Error> {
    let object = workspace.require(slide).map_err(structural)?;
    let (index, message) = one_message(&object.messages, SLIDE_MESSAGE_TYPE)?;
    let info = &object.archive_info.message_infos[index];
    let mut fields = Fields::parse(&message.data, workspace.wire).map_err(structural)?;
    if fields.unique(SLIDE_NOTE).map_err(structural)?.is_some()
        || info
            .field_infos
            .iter()
            .any(|field| field.path.as_slice().first() == Some(&SLIDE_NOTE))
        || info.object_references.contains(&note)
    {
        return Err(Refusal::DependentContent.into());
    }
    fields.set_message(SLIDE_NOTE, &wire::reference(note));
    let before = info.object_references.clone();
    let mut after = before.clone();
    after.push(note);
    let limits = workspace.archive_limits();
    workspace
        .object_mut(slide)
        .map_err(structural)?
        .replace_message_transitioning_object_references_preserving_header(
            index,
            RawMessage {
                type_: SLIDE_MESSAGE_TYPE,
                data: fields.encode(),
            },
            ObjectReferenceTransition {
                aggregate_before: &before,
                aggregate_after: &after,
                fields: &[],
            },
            limits,
        )
        .map(drop)
        .map_err(map_core_error)
}

pub(super) fn verify(
    absent: &Package,
    present: &Package,
    position: Position,
    note: u64,
    storage: u64,
    expected: &str,
) -> Result<(), Error> {
    if absent.state.total_objects.checked_add(2) != Some(present.state.total_objects)
        || notes_snapshot_at(absent, position)?.is_some()
    {
        return Err(Error::Verification);
    }
    let snapshot = notes_snapshot_at(present, position)?.ok_or(Error::Verification)?;
    if snapshot.note_identifier != note
        || snapshot.storage_identifier != storage
        || snapshot.text != expected
    {
        return Err(Error::Verification);
    }
    prove_exclusive_notes_ownership(present, position, note, storage)?;
    let workspace = Workspace::new(present).map_err(structural)?;
    let slide = present
        .slide_record_at(position.get())
        .map_err(map_read_error)?
        .ok_or(Error::Verification)?
        .slide_identifier;
    let member = workspace.component_of(slide).ok_or(Error::Verification)?;
    let entry = workspace
        .registry
        .component_for_member(&member)
        .ok_or(Error::Verification)?;
    for id in [note, storage] {
        if workspace.component_of(id).as_deref() != Some(member.as_str())
            || entry.uuid_of(id).is_none()
            || id > workspace.registry.last_object_identifier()
        {
            return Err(Error::Verification);
        }
    }
    verify_slide_unchanged(absent, present, position)
}

#[cfg(test)]
mod tests {
    use super::*;

    // Build a real registered slide without either of its note objects.
    fn without_notes() -> Package {
        let package = Package::new();
        let slide = package
            .slide_record_at(0)
            .unwrap()
            .unwrap()
            .slide_identifier;
        let notes = notes_snapshot_at(&package, Position::new(0))
            .unwrap()
            .unwrap();
        let mut work = Workspace::new(&package).unwrap();
        let member = work.component_of(slide).unwrap();
        let component = work
            .registry
            .component_for_member(&member)
            .unwrap()
            .identifier;
        let object = work.require(slide).unwrap();
        let (index, message) = one_message(&object.messages, SLIDE_MESSAGE_TYPE).unwrap();
        let mut fields = Fields::parse(&message.data, work.wire).unwrap();
        assert_eq!(fields.remove(SLIDE_NOTE), 1);
        let before = object.archive_info.message_infos[index]
            .object_references
            .clone();
        let mut after = before.clone();
        after.retain(|id| *id != notes.note_identifier);
        let limits = work.archive_limits();
        work.object_mut(slide)
            .unwrap()
            .replace_message_transitioning_object_references_preserving_header(
                index,
                RawMessage {
                    type_: SLIDE_MESSAGE_TYPE,
                    data: fields.encode(),
                },
                ObjectReferenceTransition {
                    aggregate_before: &before,
                    aggregate_after: &after,
                    fields: &[],
                },
                limits,
            )
            .unwrap();
        let removed = [notes.note_identifier, notes.storage_identifier];
        for id in removed {
            work.remove_object(id).unwrap();
        }
        work.registry
            .component_mut(component)
            .unwrap()
            .remove_object_uuids(&removed);
        package.structure_reopen(work.publish().unwrap()).unwrap()
    }

    #[test]
    fn absent_graph_is_created_registered_and_reversible() {
        let source = without_notes();
        let original = physical_catalog(&source).unwrap().shared_source();
        assert_eq!(source.slide_notes(0).unwrap(), None);
        assert!(matches!(
            source.add_slide_notes(0, "\u{fffc}"),
            Err(Error::Refused(Refusal::ObjectMarkerReplacement))
        ));
        let commit = source.add_slide_notes(0, "First line\n説明 🚀").unwrap();
        let bytes = physical_catalog(commit.package()).unwrap().shared_source();
        let reopened = Package::from_bytes(&bytes).unwrap();
        assert_eq!(
            reopened.slide_notes(0).unwrap().as_deref(),
            Some("First line\n説明 🚀")
        );
        assert_eq!(
            reopened.slides().unwrap()[0].notes(),
            Some("First line\n説明 🚀")
        );
        assert_eq!(
            physical_catalog(source.apply_slide_notes(commit.patch()).unwrap().package())
                .unwrap()
                .source_bytes(),
            bytes.as_ref()
        );
        assert!(matches!(
            reopened.apply_slide_notes(commit.patch()),
            Err(Error::PatchConflict)
        ));
        let inverse = reopened
            .apply_slide_notes(&commit.patch().inverse())
            .unwrap();
        assert_eq!(
            physical_catalog(inverse.package()).unwrap().source_bytes(),
            original.as_ref()
        );
        let mut edit = reopened.edit_slide_notes(0).unwrap();
        edit.set("First line\n説明 🚀").unwrap();
        let same = edit.commit().unwrap();
        assert!(same.patch().is_noop());
        assert_eq!(
            physical_catalog(same.package()).unwrap().source_bytes(),
            bytes.as_ref()
        );
        assert_eq!(
            physical_catalog(&source).unwrap().source_bytes(),
            original.as_ref()
        );
    }
}
