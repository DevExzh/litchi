//! Emits one incremental PPT `UserEdit` transaction.
//!
//! The appended edit is complete in itself: its persist directory names every
//! live object, and it links to no earlier edit. `PowerPoint` refuses a file
//! whose chain of edits names one object offset in two persist directories,
//! which a complete directory that still links to its predecessor always does.
//! Starting a new chain also leaves the directories of a file with that fault
//! behind, and drops an object that the edit removes, which a chain cannot
//! express. Earlier edits can therefore give up their sound data.

use super::super::{EditState, Editor, Result, SourceDirectory, mapping, rewrite};
use crate::package::Error;
use crate::writer::persist::MAX_RUN;
use crate::writer::{PersistPtrBuilder, UserEditAtom};
use litchi_cfb::{OleFile, OleWriter};
use std::collections::BTreeMap;
use std::io::{self, Cursor, Seek, SeekFrom, Write};

pub(crate) fn finish(mut editor: Editor) -> Result<Vec<u8>> {
    let rewrite_object_list = match editor.state {
        EditState::Unchanged => {
            ensure_output_limit(editor.original.len(), editor.max_output_bytes, "source")?;
            let mut original = Vec::new();
            original
                .try_reserve_exact(editor.original.len())
                .map_err(|_err| Error::AllocationFailed("PowerPoint editor source"))?;
            original.extend_from_slice(&editor.original);
            return Ok(original);
        },
        EditState::Changed => false,
        EditState::ObjectListChanged => true,
    };
    if editor.signed {
        return Err(Error::Corrupted(
            "signed PPT is not eligible for a changed OLE publication".into(),
        ));
    }

    let compact = changes_objects(&editor);
    // Known record boundaries also let us resume past padding or a
    // damaged, unreferenced record in a producer's earlier save.
    let mut previous: Vec<_> = editor.mappings.iter().map(|(&id, &at)| (at, id)).collect();
    for id in &editor.removed_persist_ids {
        editor.mappings.remove(id);
    }

    let mut projected_len = editor.document.len();
    ensure_output_limit(
        projected_len,
        editor.max_output_bytes,
        "incremental document stream",
    )?;
    for (id, record) in &editor.staged_storage {
        editor.mappings.insert(
            *id,
            u32::try_from(projected_len)
                .map_err(|_err| Error::Corrupted("PPT stream exceeds u32".into()))?,
        );
        projected_len =
            checked_projected_len(projected_len, record.len(), editor.max_output_bytes)?;
    }

    let rewritten_document = if rewrite_object_list {
        let document = rewritten_object_list(&editor)?;
        editor.mappings.insert(
            editor.document_persist_id,
            u32::try_from(projected_len)
                .map_err(|_err| Error::Corrupted("PPT stream exceeds u32".into()))?,
        );
        projected_len =
            checked_projected_len(projected_len, document.len(), editor.max_output_bytes)?;
        Some(document)
    } else {
        None
    };

    let original_len = editor.document.len();
    projected_len -= clear_released(
        &mut editor.document,
        &mut previous,
        &mut editor.mappings,
        compact,
    );
    if projected_len < original_len {
        // Keeping the old sector layout can leave the freed space inside
        // the file, even with the shorter document stream.
        editor.layout = litchi_cfb::SectorLayoutPolicy::Rewrite;
    }
    let persist_dir_offset = u32::try_from(projected_len)
        .map_err(|_err| Error::Corrupted("PPT stream exceeds u32".into()))?;
    projected_len = checked_projected_len(
        projected_len,
        persist_directory_record_len(&editor.mappings)?,
        editor.max_output_bytes,
    )?;
    let new_edit_offset = u32::try_from(projected_len)
        .map_err(|_err| Error::Corrupted("PPT stream exceeds u32".into()))?;
    projected_len = checked_projected_len(projected_len, 36, editor.max_output_bytes)?;

    let mut appended = Vec::new();
    appended
        .try_reserve_exact(projected_len)
        .map_err(|_err| Error::AllocationFailed("PowerPoint incremental document stream"))?;
    append_checked(&mut appended, &editor.document, editor.max_output_bytes)?;
    for record in editor.staged_storage.values() {
        append_checked(&mut appended, record, editor.max_output_bytes)?;
    }
    if let Some(document) = &rewritten_document {
        append_checked(&mut appended, document, editor.max_output_bytes)?;
    }

    let mut builder = PersistPtrBuilder::new();
    for (id, offset) in &editor.mappings {
        builder.set_offset(*id, *offset);
    }
    append_checked(
        &mut appended,
        &builder.generate_incremental_record(),
        editor.max_output_bytes,
    )?;

    let max_id = editor
        .mappings
        .keys()
        .next_back()
        .copied()
        .unwrap_or(editor.document_persist_id);
    let edit = UserEditAtom::new_minimal(persist_dir_offset, editor.document_persist_id, max_id, 0);
    append_checked(
        &mut appended,
        &edit.generate_record(),
        editor.max_output_bytes,
    )?;
    editor.current_user[16..20].copy_from_slice(&new_edit_offset.to_le_bytes());

    let bytes = write_package(&mut editor, appended)?;
    validate_rewrite(&editor, bytes)
}

/// A clip addition allocates an object ID and can publish the slide's
/// non-outline data flag separately. Releasing the last use shrinks the
/// sound collection. A path-only edit keeps the original record offsets.
fn changes_objects(editor: &Editor) -> bool {
    use crate::RecordType as T;
    #[derive(Default)]
    struct Fields<'a> {
        object_seed: Option<u32>,
        slides: Option<&'a [u8]>,
        sound_bytes: Option<usize>,
    }
    fn fields(doc: &[u8]) -> Option<Fields<'_>> {
        let mut fields = Fields::default();
        for child in crate::record_wire::children(doc).ok()? {
            let child = child.ok()?;
            match T::from(rewrite::type_of(child).ok()?) {
                T::SoundCollection => fields.sound_bytes = Some(child.len()),
                // The ExObjListAtom is the first child of ExObjList.
                T::ExObjList => fields.object_seed = Some(rewrite::u32_at(child, 16).ok()?),
                T::SlideListWithText if crate::record_wire::record_instance(child).ok()? == 0 => {
                    fields.slides = Some(child)
                },
                _ => {},
            }
        }
        Some(fields)
    }
    let id = editor.document_persist_id;
    if let Some(after) = editor.staged_storage.get(&id)
        && let Ok(before) = editor.source_record(id)
        && let Some(old) = fields(before)
        && old.sound_bytes.is_some()
        && let Some(new) = fields(after)
    {
        return old.sound_bytes != new.sound_bytes
            || old.object_seed != new.object_seed
            || old.slides != new.slides;
    }
    false
}

/// The new directory starts a fresh chain. Move spans between discarded
/// samples together, shifting live offsets as we pass them. Only staged
/// records have offsets beyond the original stream.
fn clear_released(
    stream: &mut Vec<u8>,
    previous: &mut [(u32, u32)],
    live: &mut BTreeMap<u32, u32>,
    compact: bool,
) -> usize {
    use crate::RecordType as T;
    previous.sort_unstable();
    let mut entries = previous.iter().copied().peekable();
    let (mut at, mut start, mut removed) = (0, 0, 0);
    while at < stream.len() {
        let mut referenced = false;
        while let Some((offset, id)) = entries.next_if(|&(offset, _)| offset as usize == at) {
            if let Some(target) = live.get_mut(&id)
                && *target == offset
            {
                referenced = true;
                *target -= removed as u32;
            }
        }
        let boundary = entries.peek().map_or(stream.len(), |&(offset, _)| {
            (offset as usize).min(stream.len())
        });
        let Ok(record) = rewrite::slice(&stream[..boundary], at) else {
            at = boundary;
            continue;
        };
        let next = at + record.len();
        if !referenced {
            match T::from(u16::from_le_bytes([record[2], record[3]])) {
                T::ExternalOleObjectStg => stream[at + 8..next].fill(0),
                T::Document if record[0] & 15 == 15 => {
                    let cut = clear_sounds(
                        &mut stream[at..next],
                        &[T::SoundCollection, T::Sound, T::SoundData],
                        compact,
                    );
                    if cut != 0 {
                        if removed != 0 {
                            stream.copy_within(start..next - cut, start - removed);
                        }
                        start = next;
                        removed += cut;
                    }
                },
                _ => {},
            }
        }
        at = next;
    }
    if removed != 0 {
        for offset in live.values_mut() {
            if *offset as usize >= stream.len() {
                *offset -= removed as u32;
            }
        }
        stream.copy_within(start.., start - removed);
        stream.truncate(stream.len() - removed);
    }
    removed
}

// Stay inside each container. An unknown record can contain any bytes,
// including what looks like a storage header.
fn clear_sounds(data: &mut [u8], path: &[crate::RecordType], compact: bool) -> usize {
    let (mut at, mut removed) = (8, 0);
    while let Ok(record) = rewrite::slice(data, at) {
        let next = at + record.len();
        let mut cut = 0;
        if u16::from_le_bytes([record[2], record[3]]) == path[0].as_u16() {
            if path.len() == 1 {
                if compact {
                    cut = record.len() - 8;
                    data[at + 4..at + 8].fill(0);
                } else {
                    data[at + 8..next].fill(0);
                }
            } else if record[0] & 15 == 15 {
                cut = clear_sounds(&mut data[at..next], &path[1..], compact);
            }
        }
        if removed != 0 {
            data.copy_within(at..next - cut, at - removed);
        }
        removed += cut;
        at = next;
    }
    if removed != 0 {
        data.copy_within(at.., at - removed);
        let len = (data.len() - 8 - removed) as u32;
        data[4..8].copy_from_slice(&len.to_le_bytes());
    }
    removed
}

fn rewritten_object_list(editor: &Editor) -> Result<Vec<u8>> {
    let document_offset = *editor
        .mappings
        .get(&editor.document_persist_id)
        .ok_or_else(|| Error::Corrupted("Document persist mapping is missing".into()))?
        as usize;
    let old_document = rewrite::slice(&editor.document, document_offset)?;
    rewrite::replace_or_insert_object_list(
        old_document,
        &editor.collection.to_record_bytes(&editor.source_limits)?,
    )
}

fn write_package(editor: &mut Editor, appended: Vec<u8>) -> Result<Vec<u8>> {
    let mut writer = OleWriter::new();
    writer.set_sector_layout_policy(editor.layout);
    writer.adopt_source_layout(&editor.original, editor.cfb_limits)?;

    // The editor opens the presentation streams by exact path.  A valid CFB
    // directory cannot contain the same complete path twice, but a malformed
    // or synthetic Editor can still carry duplicate complete paths.  Keep the
    // old borrowed-copy behavior for those paths so the ownership handoff does
    // not narrow the reachable error or replacement semantics.
    let document_matches = editor
        .streams
        .iter()
        .filter(|(path, _data)| path == &editor.document_path)
        .count();
    let current_user_matches = editor
        .streams
        .iter()
        .filter(|(path, _data)| path == &editor.current_user_path)
        .count();
    let mut appended = Some(appended);
    let current_user = std::mem::take(&mut editor.current_user);
    let mut current_user = Some(current_user);
    let streams = std::mem::take(&mut editor.streams);

    for (path, data) in streams {
        let path_refs = stream_refs(&path);
        if path == editor.document_path {
            if document_matches == 1 {
                let payload = appended.take().ok_or_else(|| {
                    Error::Corrupted("PPT Document stream payload was consumed twice".into())
                })?;
                writer.create_stream_owned(&path_refs, payload)?;
            } else {
                let payload = appended.as_deref().ok_or_else(|| {
                    Error::Corrupted("PPT Document stream payload is missing".into())
                })?;
                writer.create_stream(&path_refs, payload)?;
            }
        } else if path == editor.current_user_path {
            if current_user_matches == 1 {
                let payload = current_user.take().ok_or_else(|| {
                    Error::Corrupted("PPT Current User stream payload was consumed twice".into())
                })?;
                writer.create_stream_owned(&path_refs, payload)?;
            } else {
                let payload = current_user.as_deref().ok_or_else(|| {
                    Error::Corrupted("PPT Current User stream payload is missing".into())
                })?;
                writer.create_stream(&path_refs, payload)?;
            }
        } else {
            writer.create_stream_owned(&path_refs, data)?;
        }
    }
    replay_directory_metadata(&mut writer, &editor.directory)?;
    write_bounded(writer, editor.max_output_bytes)
}

pub(crate) fn write_bounded(mut writer: OleWriter, maximum: usize) -> Result<Vec<u8>> {
    let mut output = BoundedCursor::new(maximum);
    if let Err(error) = writer.write_to(&mut output) {
        if output.limit_exceeded() {
            return Err(output_limit_error(maximum, "OLE package"));
        }
        return Err(error.into());
    }
    Ok(output.into_inner())
}

/// Replays the source's directory metadata when it has nested storages.
///
/// The writer re-creates every storage a stream path implies and keeps the
/// source's class identifiers. A storage's state bits and timestamps, and an
/// empty storage itself, are kept only when they are replayed: the root,
/// every storage and every stream receive their source values, so the
/// published directory matches the source entry for entry. A source whose
/// streams all sit at the root needs no replay.
fn replay_directory_metadata(writer: &mut OleWriter, directory: &SourceDirectory) -> Result<()> {
    if directory.storages.is_empty() {
        return Ok(());
    }
    writer.set_root_state_bits(directory.root.state_bits);
    writer.set_root_creation_time_from_source(directory.root.creation_time);
    writer.set_root_modified_time(directory.root.modified_time);
    for (path, metadata) in &directory.storages {
        let refs = stream_refs(path);
        writer.create_storage(&refs)?;
        writer.set_storage_metadata(
            &refs,
            metadata.state_bits,
            metadata.creation_time,
            metadata.modified_time,
        )?;
    }
    for (path, metadata) in &directory.streams {
        writer.set_stream_metadata(
            &stream_refs(path),
            metadata.state_bits,
            metadata.creation_time,
            metadata.modified_time,
        )?;
    }
    Ok(())
}

/// Whether `published` keeps every root, storage and stream entry of
/// `source` at the same path with the same metadata. An entry the editor
/// created (a `Pictures` stream it added, say) may follow; it must be a
/// stream with the default metadata MS-CFB 2.6.3 gives a new stream: no
/// state bits and zero timestamps.
fn keeps_source_directory(source: &SourceDirectory, published: &SourceDirectory) -> bool {
    use std::collections::BTreeMap;
    let storages = published
        .storages
        .iter()
        .cloned()
        .collect::<BTreeMap<_, _>>();
    let streams = published
        .streams
        .iter()
        .cloned()
        .collect::<BTreeMap<_, _>>();
    let created = super::super::EntryMetadata::default();
    published.root == source.root
        && storages.len() == source.storages.len()
        && source
            .storages
            .iter()
            .all(|(path, metadata)| storages.get(path) == Some(metadata))
        && source
            .streams
            .iter()
            .all(|(path, metadata)| streams.get(path) == Some(metadata))
        && streams.iter().all(|(path, metadata)| {
            *metadata == created
                || source
                    .streams
                    .iter()
                    .any(|(source_path, _)| source_path == path)
        })
}

fn validate_rewrite(editor: &Editor, bytes: Vec<u8>) -> Result<Vec<u8>> {
    let mut reopen = OleFile::open(Cursor::new(bytes.as_slice()), editor.cfb_limits)?;
    if !editor.directory.storages.is_empty() {
        let published = super::super::lifecycle::open::read_directory(&reopen)?;
        if !keeps_source_directory(&editor.directory, &published) {
            return Err(Error::Corrupted(
                "PPT publication did not keep the source's storage directory metadata".into(),
            ));
        }
    }
    let document = reopen.open_stream(&stream_refs(&editor.document_path))?;
    let current_user = reopen.open_stream(&stream_refs(&editor.current_user_path))?;
    let (mapping, _) = mapping::read(&document, rewrite::u32_at(&current_user, 16)?)?;
    for object in &editor.collection.objects {
        if !mapping.contains_key(&object.persist_id()) {
            return Err(Error::Corrupted(
                "rewritten persist mapping failed validation".into(),
            ));
        }
    }
    Ok(bytes)
}

fn stream_refs(path: &[String]) -> Vec<&str> {
    path.iter().map(String::as_str).collect()
}

fn checked_projected_len(current: usize, additional: usize, maximum: usize) -> Result<usize> {
    let projected = current.checked_add(additional).ok_or_else(|| {
        Error::ResourceLimit("PowerPoint incremental document stream size overflows".into())
    })?;
    ensure_output_limit(projected, maximum, "incremental document stream")?;
    Ok(projected)
}

fn ensure_output_limit(size: usize, maximum: usize, context: &str) -> Result<()> {
    if size > maximum {
        return Err(Error::ResourceLimit(format!(
            "PowerPoint editor {context} requires {size} bytes, exceeding the {maximum}-byte output limit"
        )));
    }
    Ok(())
}

fn output_limit_error(maximum: usize, context: &str) -> Error {
    Error::ResourceLimit(format!(
        "PowerPoint editor {context} exceeds the {maximum}-byte output limit"
    ))
}

fn append_checked(output: &mut Vec<u8>, bytes: &[u8], maximum: usize) -> Result<()> {
    let projected = checked_projected_len(output.len(), bytes.len(), maximum)?;
    output
        .try_reserve(bytes.len())
        .map_err(|_err| Error::AllocationFailed("PowerPoint incremental document stream"))?;
    output.extend_from_slice(bytes);
    debug_assert_eq!(output.len(), projected);
    Ok(())
}

fn persist_directory_record_len(mappings: &BTreeMap<u32, u32>) -> Result<usize> {
    let mut runs = 0usize;
    let mut run = 0usize;
    let mut prior: Option<u32> = None;
    for id in mappings.keys().copied() {
        if run == MAX_RUN || prior.is_none_or(|value| value.checked_add(1) != Some(id)) {
            runs = runs.checked_add(1).ok_or_else(|| {
                Error::ResourceLimit("PowerPoint persist directory size overflows".into())
            })?;
            run = 0;
        }
        run += 1;
        prior = Some(id);
    }
    mappings
        .len()
        .checked_add(runs)
        .and_then(|words| words.checked_mul(4))
        .and_then(|payload| payload.checked_add(8))
        .ok_or_else(|| Error::ResourceLimit("PowerPoint persist directory size overflows".into()))
}

struct BoundedCursor {
    inner: Cursor<Vec<u8>>,
    maximum: usize,
    limit_exceeded: bool,
}

impl BoundedCursor {
    fn new(maximum: usize) -> Self {
        Self {
            inner: Cursor::new(Vec::new()),
            maximum,
            limit_exceeded: false,
        }
    }

    fn limit_exceeded(&self) -> bool {
        self.limit_exceeded
    }

    fn into_inner(self) -> Vec<u8> {
        self.inner.into_inner()
    }

    fn limit_error(&mut self) -> io::Error {
        self.limit_exceeded = true;
        io::Error::other("PowerPoint editor output limit exceeded")
    }
}

impl Write for BoundedCursor {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let position = usize::try_from(self.inner.position()).map_err(|_err| self.limit_error())?;
        let end = position
            .checked_add(bytes.len())
            .ok_or_else(|| self.limit_error())?;
        if end > self.maximum {
            return Err(self.limit_error());
        }
        let additional = end.saturating_sub(self.inner.get_ref().len());
        self.inner
            .get_mut()
            .try_reserve(additional)
            .map_err(|_err| io::Error::other("PowerPoint editor output allocation failed"))?;
        self.inner.write(bytes)
    }

    fn flush(&mut self) -> io::Result<()> {
        self.inner.flush()
    }
}

impl Seek for BoundedCursor {
    fn seek(&mut self, position: SeekFrom) -> io::Result<u64> {
        let previous = self.inner.position();
        let next = self.inner.seek(position)?;
        let maximum = u64::try_from(self.maximum).unwrap_or(u64::MAX);
        if next > maximum {
            self.inner.set_position(previous);
            return Err(self.limit_error());
        }
        Ok(next)
    }
}

#[cfg(test)]
mod bounded_cursor_tests {
    use super::BoundedCursor;
    use std::io::{Seek, SeekFrom, Write};

    #[test]
    fn rejects_writes_and_seeks_beyond_the_output_limit() {
        let mut cursor = BoundedCursor::new(4);
        cursor.write_all(b"four").unwrap();
        assert!(cursor.write_all(b"!").is_err());
        assert!(cursor.seek(SeekFrom::Start(5)).is_err());
        assert_eq!(cursor.into_inner(), b"four");
    }
}

#[cfg(test)]
mod candidate_finish_tests {
    use super::super::super::{EditState, Editor, Result};
    use super::{
        BoundedCursor, append_checked, checked_projected_len, output_limit_error,
        persist_directory_record_len, stream_refs, validate_rewrite,
    };
    use crate::package::Error;
    use crate::writer::{PersistPtrBuilder, UserEditAtom};
    use litchi_cfb::{OleFile, OleWriter, SectorLayoutPolicy};
    use std::io::Cursor;
    use std::sync::Arc;

    fn fixture() -> Vec<u8> {
        std::fs::read(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../../test-data/poi/test-data/slideshow/45543.ppt"),
        )
        .expect("PPT fixture")
    }

    /// This is deliberately test-only: it is the earlier writer ingress used
    /// as a byte-parity oracle for the ownership handoff.
    fn write_package_reference(editor: &Editor, appended: &[u8]) -> Result<Vec<u8>> {
        let mut writer = OleWriter::new();
        writer.set_sector_layout_policy(editor.layout);
        writer.adopt_source_layout(&editor.original, editor.cfb_limits)?;
        for (path, data) in &editor.streams {
            let stream_data = if path == &editor.document_path {
                appended
            } else if path == &editor.current_user_path {
                &editor.current_user
            } else {
                data
            };
            writer.create_stream(&stream_refs(path), stream_data)?;
        }
        let mut output = BoundedCursor::new(editor.max_output_bytes);
        if let Err(error) = writer.write_to(&mut output) {
            if output.limit_exceeded() {
                return Err(output_limit_error(editor.max_output_bytes, "OLE package"));
            }
            return Err(error.into());
        }
        Ok(output.into_inner())
    }

    fn finish_reference(mut editor: Editor) -> Result<Vec<u8>> {
        assert!(
            editor.state != EditState::Unchanged,
            "the reference helper covers changed commits"
        );

        for id in &editor.removed_persist_ids {
            editor.mappings.remove(id);
        }

        let mut projected_len = editor.document.len();
        super::ensure_output_limit(
            projected_len,
            editor.max_output_bytes,
            "incremental document stream",
        )?;
        for (id, record) in &editor.staged_storage {
            editor.mappings.insert(
                *id,
                u32::try_from(projected_len)
                    .map_err(|_err| Error::Corrupted("PPT stream exceeds u32".into()))?,
            );
            projected_len =
                checked_projected_len(projected_len, record.len(), editor.max_output_bytes)?;
        }

        let rewritten_document = if editor.state == EditState::ObjectListChanged {
            let document = super::rewritten_object_list(&editor)?;
            editor.mappings.insert(
                editor.document_persist_id,
                u32::try_from(projected_len)
                    .map_err(|_err| Error::Corrupted("PPT stream exceeds u32".into()))?,
            );
            projected_len =
                checked_projected_len(projected_len, document.len(), editor.max_output_bytes)?;
            Some(document)
        } else {
            None
        };

        let persist_dir_offset = u32::try_from(projected_len)
            .map_err(|_err| Error::Corrupted("PPT stream exceeds u32".into()))?;
        projected_len = checked_projected_len(
            projected_len,
            persist_directory_record_len(&editor.mappings)?,
            editor.max_output_bytes,
        )?;
        let new_edit_offset = u32::try_from(projected_len)
            .map_err(|_err| Error::Corrupted("PPT stream exceeds u32".into()))?;
        projected_len = checked_projected_len(projected_len, 36, editor.max_output_bytes)?;

        let mut appended = Vec::new();
        appended
            .try_reserve_exact(projected_len)
            .map_err(|_err| Error::AllocationFailed("PowerPoint incremental document stream"))?;
        append_checked(&mut appended, &editor.document, editor.max_output_bytes)?;
        for record in editor.staged_storage.values() {
            append_checked(&mut appended, record, editor.max_output_bytes)?;
        }
        if let Some(document) = &rewritten_document {
            append_checked(&mut appended, document, editor.max_output_bytes)?;
        }

        let mut builder = PersistPtrBuilder::new();
        for (id, offset) in &editor.mappings {
            builder.set_offset(*id, *offset);
        }
        append_checked(
            &mut appended,
            &builder.generate_incremental_record(),
            editor.max_output_bytes,
        )?;

        let max_id = editor
            .mappings
            .keys()
            .next_back()
            .copied()
            .unwrap_or(editor.document_persist_id);
        let edit =
            UserEditAtom::new_minimal(persist_dir_offset, editor.document_persist_id, max_id, 0);
        append_checked(
            &mut appended,
            &edit.generate_record(),
            editor.max_output_bytes,
        )?;
        editor.current_user[16..20].copy_from_slice(&new_edit_offset.to_le_bytes());

        let bytes = write_package_reference(&editor, &appended)?;
        validate_rewrite(&editor, bytes)
    }

    #[test]
    fn owned_writer_matches_borrowed_writer_for_reuse_and_rewrite() {
        let source = fixture();
        for policy in [SectorLayoutPolicy::Reuse, SectorLayoutPolicy::Rewrite] {
            let mut candidate =
                Editor::open_records(source.clone(), crate::SourceLimits::default()).unwrap();
            candidate.set_sector_layout_policy(policy);
            let reference = candidate.clone();
            let appended = candidate.document.clone();
            let expected = write_package_reference(&reference, &appended).unwrap();
            let actual = super::write_package(&mut candidate, appended).unwrap();
            assert_eq!(actual, expected, "policy {policy:?}");
        }
    }

    #[test]
    fn changed_record_finish_matches_borrowed_finish_and_reopens() {
        let source = fixture();
        let persist_id = Editor::open_records(source.clone(), crate::SourceLimits::default())
            .unwrap()
            .document_persist_id;
        for policy in [SectorLayoutPolicy::Reuse, SectorLayoutPolicy::Rewrite] {
            let mut candidate =
                Editor::open_records(source.clone(), crate::SourceLimits::default()).unwrap();
            let replacement = candidate.persisted_record(persist_id).unwrap();
            candidate
                .replace_persisted_record(persist_id, replacement.clone())
                .unwrap();
            candidate.set_sector_layout_policy(policy);

            let mut reference =
                Editor::open_records(source.clone(), crate::SourceLimits::default()).unwrap();
            reference
                .replace_persisted_record(persist_id, replacement.clone())
                .unwrap();
            reference.set_sector_layout_policy(policy);

            let expected = finish_reference(reference).unwrap();
            let actual = candidate.finish().unwrap();
            assert_eq!(actual, expected, "policy {policy:?}");
            let reopened = Editor::open_records(actual, crate::SourceLimits::default()).unwrap();
            assert_eq!(
                reopened.persisted_record(persist_id).unwrap(),
                replacement,
                "policy {policy:?} replacement record"
            );
        }
    }

    #[test]
    fn exact_noop_and_changed_finish_leave_the_source_immutable() {
        let source = fixture();
        let source_arc: Arc<[u8]> = Arc::from(source.clone());
        let noop = Editor::open_records_arc_with_limit(
            source_arc.clone(),
            usize::MAX,
            crate::SourceLimits::default(),
        )
        .unwrap()
        .finish()
        .unwrap();
        assert_eq!(noop, source);
        assert_eq!(source_arc.as_ref(), source.as_slice());

        let mut changed = Editor::open_records_arc_with_limit(
            source_arc.clone(),
            usize::MAX,
            crate::SourceLimits::default(),
        )
        .unwrap();
        let persist_id = changed.document_persist_id;
        let record = changed.persisted_record(persist_id).unwrap();
        changed
            .replace_persisted_record(persist_id, record)
            .unwrap();
        changed.finish().unwrap();
        assert_eq!(source_arc.as_ref(), source.as_slice());
    }

    #[test]
    fn open_reads_document_and_current_user_streams_once() {
        let source = fixture();
        let editor = Editor::open_records(source.clone(), crate::SourceLimits::default()).unwrap();
        let mut ole = OleFile::open(
            Cursor::new(source.as_slice()),
            litchi_cfb::OleFileLimits::default(),
        )
        .unwrap();
        assert_eq!(editor.streams.len(), ole.list_streams().len());
        assert_eq!(
            editor.document,
            ole.open_stream(&stream_refs(&editor.document_path))
                .unwrap()
        );
        assert_eq!(
            editor.current_user,
            ole.open_stream(&stream_refs(&editor.current_user_path))
                .unwrap()
        );
        for (path, data) in &editor.streams {
            if path == &editor.document_path || path == &editor.current_user_path {
                assert!(data.is_empty(), "{path:?} is owned by its dedicated field");
            } else {
                assert_eq!(data, &ole.open_stream(&stream_refs(path)).unwrap());
            }
        }
    }

    #[test]
    fn finish_ignores_list_payloads_of_the_owned_streams() {
        let source = fixture();
        for policy in [SectorLayoutPolicy::Reuse, SectorLayoutPolicy::Rewrite] {
            let mut lean =
                Editor::open_records(source.clone(), crate::SourceLimits::default()).unwrap();
            lean.set_sector_layout_policy(policy);
            let persist_id = lean.document_persist_id;
            let record = lean.persisted_record(persist_id).unwrap();
            lean.replace_persisted_record(persist_id, record).unwrap();
            // The earlier open path also copied both owned streams into the list.
            let mut materialized = lean.clone();
            let (document, current_user) = (
                materialized.document.clone(),
                materialized.current_user.clone(),
            );
            for (path, data) in &mut materialized.streams {
                if *path == materialized.document_path {
                    data.clone_from(&document);
                } else if *path == materialized.current_user_path {
                    data.clone_from(&current_user);
                }
            }
            let expected = materialized.finish().unwrap();
            assert_eq!(lean.finish().unwrap(), expected, "policy {policy:?}");
        }
    }

    #[test]
    fn projected_output_limit_remains_typed() {
        let source = fixture();
        let mut editor = Editor::open_records(source, crate::SourceLimits::default()).unwrap();
        editor.max_output_bytes = editor.document.len();
        let persist_id = editor.document_persist_id;
        let record = editor.persisted_record(persist_id).unwrap();
        editor.replace_persisted_record(persist_id, record).unwrap();
        let error = editor.finish().unwrap_err();
        assert!(matches!(
            error,
            Error::ResourceLimit(message) if message.contains("incremental document stream")
        ));
    }

    #[test]
    fn duplicate_selected_paths_keep_the_borrowed_fallback() {
        let source = fixture();
        let mut candidate = Editor::open_records(source, crate::SourceLimits::default()).unwrap();
        let duplicate_document = (candidate.document_path.clone(), candidate.document.clone());
        let duplicate_current_user = (
            candidate.current_user_path.clone(),
            candidate.current_user.clone(),
        );
        candidate.streams.push(duplicate_document);
        candidate.streams.push(duplicate_current_user);
        let reference = candidate.clone();
        let appended = candidate.document.clone();
        let expected = write_package_reference(&reference, &appended).unwrap();
        let actual = super::write_package(&mut candidate, appended).unwrap();
        assert_eq!(actual, expected);

        let mut ole =
            OleFile::open(Cursor::new(actual), litchi_cfb::OleFileLimits::default()).unwrap();
        assert!(
            !ole.open_stream(&stream_refs(&reference.document_path))
                .unwrap()
                .is_empty()
        );
    }
}

#[test]
fn released_storage_cannot_cross_into_a_live_or_unknown_record() {
    use crate::{RecordType as T, record_wire as wire};
    let stored = wire::encode(T::ExternalOleObjectStg.as_u16(), 0, 0, b"old").unwrap();
    let unknown = wire::encode(0xeeee, 15, 0, &stored).unwrap();
    let mut bytes = [unknown.as_slice(), &[0xff; 7], &stored, &stored].concat();
    let start = unknown.len() + 7;
    let keep = start + stored.len();
    clear_released(
        &mut bytes,
        &mut [(keep as u32, 1), (start as u32, 2), (keep as u32, 3)],
        &mut BTreeMap::from([(3, keep as u32)]),
        true,
    );
    assert_eq!(&bytes[..unknown.len()], unknown);
    assert_eq!(&bytes[start + 8..keep], &[0; 3]);
    assert_eq!(&bytes[keep..], stored);
}

#[test]
fn compacted_audio_keeps_unknown_bytes_and_shared_offsets() {
    use crate::{RecordType as T, record_wire as wire};
    let samples = wire::encode(T::SoundData.as_u16(), 0, 0, b"wave").unwrap();
    let opaque = wire::encode(0xeeee, 15, 0, &samples).unwrap();
    let document = |sample| {
        let sound = wire::container(T::Sound.as_u16(), 0, &[sample, opaque.clone()]).unwrap();
        let sounds =
            wire::container(T::SoundCollection.as_u16(), 5, &[sound.clone(), sound]).unwrap();
        wire::container(T::Document.as_u16(), 0, &[sounds, opaque.clone()]).unwrap()
    };
    let before = document(samples);
    let after = document(wire::encode(T::SoundData.as_u16(), 0, 0, &[]).unwrap());
    let mut data = [before.as_slice(), &[0xff; 5], &before, &before].concat();
    let at = before.len() as u32 + 5;
    let mut live = BTreeMap::from([(2, at), (3, at), (4, data.len() as u32)]);
    let mut previous = [(0, 1), (at, 2), (at, 3), (at + before.len() as u32, 4)];
    let removed = clear_released(&mut data, &mut previous, &mut live, true);
    assert_eq!(removed, 16);
    assert_eq!(
        data,
        [after.as_slice(), &[0xff; 5], &before, &after].concat()
    );
    assert_eq!(live[&2], at - 8);
    assert_eq!(live[&3], at - 8);
    assert_eq!(live[&4] as usize, data.len());
}
