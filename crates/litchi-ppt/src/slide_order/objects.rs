//! Release document objects only after the last page using them goes away.
//! A removed slide can still have a persist directory entry. It is evidence
//! of an earlier deletion, even when the deletion was made by an old writer.

use super::records::{Owner, Rewrite};
use super::{FormattingChange, Result, StructuralChange, Transaction, read_payload_u32};
use crate::{RecordType as T, record_wire as wire};
use std::collections::{BTreeSet, HashSet};

/// The name belongs to the tag, not to its opaque data blob. Only the
/// named Office extensions define a record sequence inside the blob.
pub(crate) fn tag_version(mut payload: &[u8]) -> Option<u8> {
    while !payload.is_empty() {
        let field = wire::payload(payload).ok()?;
        if wire::record_type(payload).ok()? == T::CString.as_u16() {
            return match field.strip_prefix(b"_\0_\0_\0P\0P\0T\0")? {
                [b'9', 0] => Some(9),
                [b'1', 0, v @ b'0'..=b'2', 0] => Some(10 + v - b'0'),
                _ => None,
            };
        }
        payload = &payload[wire::HEADER_LEN + field.len()..];
    }
    None
}

#[derive(Default)]
struct Uses {
    navigation: super::navigation::Navigation,
    owner: u32,
    objects: HashSet<u32>,
    links: HashSet<u32>,
    sounds: HashSet<u32>,
    /// The sole media target of a timeline, or zero if there are others.
    playback: Option<u32>,
}

impl Uses {
    fn action(&mut self, data: &[u8], known: bool) -> Result<()> {
        let id = read_payload_u32(data, 4)?;
        self.links.insert(id);
        self.sounds.insert(read_payload_u32(data, 0)?);
        // Keep the object and sound references even for opaque actions.
        if known {
            self.navigation.observe(id, data, self.owner);
        }
        Ok(())
    }

    fn outline(&mut self, record: &crate::Record) -> Result<()> {
        if record.record_type == T::InteractiveInfo {
            for atom in &record.children {
                if atom.record_type == T::InteractiveInfoAtom {
                    self.action(
                        &atom.data,
                        record.version == 15
                            && record.instance <= 1
                            && atom.version == 0
                            && atom.instance == 0,
                    )?;
                }
            }
        }
        Ok(())
    }

    // OfficeArt client records are atoms whose payload is a PPT record list.
    fn scan(&mut self, record: &[u8], depth: usize) -> Result<()> {
        if depth == 0 {
            return Err(
                super::PackageError::ResourceLimit("PPT object reference depth".into()).into(),
            );
        }
        let ty = wire::record_type(record)?;
        let data = wire::payload(record)?;
        match T::from(ty) {
            T::ExternalObjectRefAtom => {
                self.objects.insert(read_payload_u32(data, 0)?);
                return Ok(());
            },
            T::InteractiveInfoAtom => return self.action(data, false),
            T::SSSlideInfoAtom => {
                self.sounds.insert(read_payload_u32(data, 4)?);
                return Ok(());
            },
            T::AnimationInfoAtom => {
                self.sounds.insert(read_payload_u32(data, 8)?);
                return Ok(());
            },
            T::VisualShapeAtom => {
                let id = read_payload_u32(data, 8)?;
                let reference = read_payload_u32(data, 4)?;
                if reference == 2 {
                    self.sounds.insert(id);
                }
                self.playback = Some(
                    if reference == 1
                        && matches!(read_payload_u32(data, 0)?, 3 | 4)
                        && self.playback.is_none_or(|prior| prior == id)
                    {
                        id
                    } else {
                        0
                    },
                );
                return Ok(());
            },
            T::ProgBinaryTag if tag_version(data).is_none() => return Ok(()),
            T::PPDrawing
            | T::BinaryTagData
            | T::Slide
            | T::MainMaster
            | T::Handout
            | T::Notes
            | T::InteractiveInfo
            | T::AnimationInfo
            | T::ProgTags
            | T::ProgBinaryTag
            | T::ExtTimeNode
            | T::TimeSubEffectContainer
            | T::TimeClientVisualElement => {},
            _ if matches!(ty, 0xf002..=0xf004 | 0xf00d | 0xf011) => {},
            _ if (0xf125..=0xf145).contains(&ty) && wire::record_version(record)? == 15 => {},
            _ => return Ok(()),
        }

        let first = self.navigation.site_count();
        for child in wire::children(record)? {
            let child = child?;
            if depth > 1
                && ty == T::InteractiveInfo.as_u16()
                && wire::record_type(child)? == T::InteractiveInfoAtom.as_u16()
            {
                self.action(
                    wire::payload(child)?,
                    matches!(record[..2], [15 | 31, 0]) && child[..2] == [0, 0],
                )?;
            } else {
                self.scan(child, depth - 1)?;
            }
        }
        if ty == 0xf004 && first != self.navigation.site_count() {
            self.navigation.label_drawing(record, first);
        }
        Ok(())
    }
}

/// Visit only the final live pages of a batch. In particular, an earlier
/// persisted copy of a removed page cannot keep a hyperlink alive.
pub(super) fn surviving_actions(
    view: &crate::Presentation,
    navigation: super::navigation::Navigation,
) -> Result<super::navigation::Navigation> {
    let mut live = Uses {
        navigation,
        ..Uses::default()
    };
    let doc = view.live_document_ref()?;
    let depth = view.source_limits().max_depth().min(64);
    for list in &doc.children {
        if list.record_type != T::SlideListWithText {
            continue;
        }
        for r in &list.children {
            if r.record_type == T::SlidePersistAtom {
                live.owner = read_payload_u32(&r.data, 0)?;
                live.scan(view.record_bytes_in_snapshot(live.owner)?, depth)?;
            } else {
                live.outline(r)?;
            }
        }
    }
    if let Some(info) = doc.extract_document_info() {
        for id in [
            info.notes_master_persist_id_ref,
            info.handout_master_persist_id_ref,
        ] {
            if id != 0
                && let Ok(page) = view.record_bytes_in_snapshot(id)
            {
                live.owner = id;
                live.scan(page, depth)?;
            }
        }
    }
    Ok(live.navigation)
}

impl Transaction {
    pub(crate) fn release_objects(
        &mut self,
        removals: Option<(&mut super::navigation::SlideRemovals, usize)>,
    ) -> Result<()> {
        let doc = &self.working.document;
        if self.working.has_signature
            || (!self.document.is_changed() && self.working.bytes() == self.source.bytes())
        {
            return Ok(());
        }
        let mut editor = None;
        let mut cleanup = self.without_orphaned_notes(&mut editor)?;
        let mut navigation = self.navigation()?;
        let updates = match removals {
            Some((checks, item)) if checks.follow => {
                super::navigation::removal::warn_shows(
                    doc,
                    &self.structural,
                    &mut self.animation_warnings,
                )?;
                Some((checks, item))
            },
            Some((checks, item)) => {
                checks.defer(&mut navigation, item);
                None
            },
            None => None,
        };
        if !doc
            .record()
            .children
            .iter()
            .any(|r| matches!(r.record_type, T::ExObjList | T::SoundCollection))
        {
            return self.publish_cleanup(cleanup);
        }
        let mut live = Uses {
            navigation,
            ..Uses::default()
        };
        let mut gone = Uses::default();
        let depth = self.working.limits.max_depth().min(64);
        let mut kept: HashSet<_> = self
            .document
            .slides()?
            .iter()
            .map(|s| s.persist_id())
            .collect();
        kept.extend(doc.masters().iter().map(|m| m.persist_id()));
        // Notes masters use the same container as speaker notes. The
        // document atom owns the master, the live notes list owns pages.
        if let Some(info) = doc.record().extract_document_info() {
            kept.insert(info.notes_master_persist_id_ref);
        }
        for list in wire::children(cleanup.as_deref().unwrap_or(doc.bytes()))? {
            let list = list?;
            if wire::record_type(list)? == T::SlideListWithText.as_u16()
                && wire::record_instance(list)? == 2
            {
                for entry in wire::children(list)? {
                    let entry = entry?;
                    if wire::record_type(entry)? == T::SlidePersistAtom.as_u16() {
                        kept.insert(read_payload_u32(entry, 8)?);
                    }
                }
            }
        }
        // A copied slide may still be staged. Its shape and outline references
        // have equal standing with those of slides already on disk.
        for change in &self.structural {
            if let StructuralChange::Insert(insert) = change {
                live.owner = read_payload_u32(&insert.payload.group[0].data, 0)?;
                for r in &insert.payload.group {
                    live.outline(r)?;
                }
            }
        }
        let editor = match editor {
            Some(editor) => editor,
            None => super::records_of(&self.working)?,
        };
        let mut pages: Vec<_> = Vec::new();
        for (&id, page) in &self.inserted_records {
            live.owner = id;
            live.scan(page, depth)?;
        }
        for id in editor.persist_ids() {
            let Ok(page) = editor.source_record(id) else {
                continue;
            };
            match T::from(wire::record_type(page)?) {
                T::Slide | T::Notes if !kept.contains(&id) => {
                    gone.scan(page, depth)?;
                },
                T::Slide | T::Notes | T::Handout | T::MainMaster => {
                    pages.push((id, page));
                },
                _ => {},
            }
        }
        // Include actions in outline text. An outline travels with the
        // SlidePersistAtom before it, even after reordering.
        for list in &doc.record().children {
            if list.record_type != T::SlideListWithText {
                continue;
            }
            let mut active = true;
            for r in &list.children {
                if r.record_type == T::SlidePersistAtom && matches!(list.instance, 0 | 2) {
                    live.owner = read_payload_u32(&r.data, 0)?;
                    active = kept.contains(&live.owner);
                }
                if active {
                    live.outline(r)?;
                }
            }
        }
        let mut touched = HashSet::new();
        for change in &self.formatting {
            if let FormattingChange::Element(elements) = change {
                for rewrite in &elements.rewrites {
                    match rewrite.owner {
                        Owner::Slide(at) => {
                            let slide = self.source.document.slides().get(at.get());
                            touched.extend(slide.map(|slide| slide.persist_id()));
                        },
                        Owner::Persist(id) => {
                            touched.insert(id);
                        },
                        _ => {},
                    }
                    if matches!(rewrite.owner, Owner::Slide(_) | Owner::Persist(_))
                        && !rewrite.before.is_empty()
                    {
                        gone.scan(&rewrite.before, depth)?;
                    }
                }
            }
        }
        // A plain text replacement can also remove a complete linked range.
        if let Some(source) = &self.opened {
            let mut visited = HashSet::new();
            for change in &self.text_changes {
                let pos = change.target.slide().get();
                if visited.insert(pos)
                    && let Some(slide) = self.source.document.slides().get(pos)
                    && let Ok(record) = source.0.record_bytes_in_snapshot(slide.persist_id())
                {
                    gone.scan(record, depth)?;
                }
            }
        }
        for list in &self.source.document.record().children {
            if list.record_type == T::SlideListWithText {
                for r in &list.children {
                    gone.outline(r)?;
                }
            }
        }
        for ids in [&mut gone.objects, &mut gone.links, &mut gone.sounds] {
            ids.remove(&0);
        }
        // Most edits keep every reference on the page they change. Look
        // there first and at the other pages only for those still missing.
        pages.sort_by_key(|(id, _)| !touched.contains(id));
        for (id, page) in pages {
            live.owner = id;
            if live.navigation.is_empty()
                && gone.objects.is_subset(&live.objects)
                && gone.links.is_subset(&live.links)
                && gone.sounds.is_subset(&live.sounds)
            {
                return self.publish_cleanup(cleanup);
            }
            live.scan(page, depth)?;
        }
        if let Some((checks, item)) = updates {
            live.navigation
                .redirect(doc, &kept, checks, item, &mut self.animation_warnings);
        }
        live.navigation.finish(doc, &mut cleanup)?;
        gone.objects.retain(|id| !live.objects.contains(id));
        gone.links.retain(|id| !live.links.contains(id));
        // Actions, animations and transitions refer directly to the sound
        // collection. A media object can also keep the same sound alive.
        let mut sounds = gone.sounds;
        if gone.objects.is_empty() && gone.links.is_empty() && sounds.is_empty() {
            return self.publish_cleanup(cleanup);
        }
        let mut removed = BTreeSet::new();
        let mut retained = HashSet::new();
        let mut tips = HashSet::new();
        let before = doc.bytes();
        let mut after = filter(cleanup.as_deref().unwrap_or(before), &mut |r| {
            if wire::record_type(r)? != T::ExObjList.as_u16() {
                return Ok(None);
            }
            let list = filter(r, &mut |entry| {
                let Some((id, storage, sound)) = definition(entry) else {
                    return Ok(None);
                };
                let link = wire::record_type(entry)? == T::ExternalHyperlink.as_u16();
                let released = if link { &gone.links } else { &gone.objects };
                if !released.contains(&id) {
                    retained.insert(storage);
                    live.sounds.insert(sound);
                    return Ok(None);
                }
                if storage != 0 {
                    removed.insert(storage);
                }
                if sound != 0 {
                    sounds.insert(sound);
                }
                if link {
                    tips.insert(id);
                }
                Ok(Some(Vec::new()))
            })?;
            Ok(list.map(|list| if list.len() == 20 { Vec::new() } else { list }))
        })?;
        after = after.or(cleanup);
        sounds.retain(|id| !live.sounds.contains(id));
        if (!tips.is_empty() || !sounds.is_empty())
            && let Some(cleaned) =
                prune_extras(after.as_deref().unwrap_or(before), &tips, &sounds, 0)?
        {
            after = Some(cleaned);
        }
        let Some(after) = after else { return Ok(()) };
        let mut rewrites = vec![Rewrite {
            owner: Owner::Document,
            before: before.into(),
            after: after.into(),
        }];
        if !tips.is_empty()
            && let Some(cache) = editor.presentation_stream(super::link_cache::STREAM)
            && let Some(updated) =
                super::link_cache::update(cache, before, &rewrites[0].after, &self.working.limits)?
        {
            rewrites.push(Rewrite {
                owner: Owner::LinkCache,
                before: cache.into(),
                after: updated.into(),
            });
        }
        if !sounds.is_empty() || !removed.is_empty() {
            self.attachment_notice.get_or_insert("An earlier save in this PPT can still contain the removed or replaced file. Save a fresh copy in PowerPoint before sharing.");
        }
        for id in removed {
            if !retained.contains(&id)
                && let Ok(record) = editor.source_record(id)
                && wire::record_type(record)? == T::ExternalOleObjectStg.as_u16()
            {
                rewrites.push(Rewrite {
                    owner: Owner::Persist(id),
                    before: record.into(),
                    after: [].into(),
                });
            }
        }
        // A joined drawing edit may already have a Pictures stream change.
        // Release the objects separately, with the matching hyperlink cache.
        self.publish_pages(rewrites)?;
        self.live_document_changed = true;
        Ok(())
    }

    fn publish_cleanup(&mut self, document: Option<Vec<u8>>) -> Result<()> {
        if let Some(after) = document {
            self.publish_pages(vec![Rewrite {
                owner: Owner::Document,
                before: self.working.document.bytes().into(),
                after: after.into(),
            }])?;
            self.live_document_changed = true;
        }
        Ok(())
    }
}

// (ExObjId, optional storage persist ID, optional embedded sound ID)
pub(super) fn definition(entry: &[u8]) -> Option<(u32, u32, u32)> {
    let ty = T::from(wire::record_type(entry).ok()?);
    if !matches!(
        ty,
        T::ExternalOleEmbed
            | T::ExternalOleLink
            | T::ExternalOleControl
            | T::ExternalHyperlink
            | T::ExternalMidiAudio
            | T::ExternalCdAudio
            | T::ExternalWavAudioEmbedded
            | T::ExternalWavAudioLink
            | T::ExternalAviMovie
            | T::ExternalMciMovie
            | T::ExternalVideo
    ) {
        return None;
    }
    let mut id = None;
    let mut sound = 0;
    for atom in wire::children(entry).ok()? {
        let atom = atom.ok()?;
        let data = wire::payload(atom).ok()?;
        let field = |at| read_payload_u32(data, at).ok();
        match T::from(wire::record_type(atom).ok()?) {
            T::ExternalOleObjectAtom => return Some((field(8)?, field(16)?, 0)),
            T::ExternalHyperlinkAtom => return Some((field(0)?, 0, 0)),
            T::ExternalVideo if ty != T::ExternalVideo => return definition(atom),
            T::ExternalMediaAtom => id = field(0),
            T::ExternalWavAudioEmbeddedAtom => sound = field(0)?,
            _ => {},
        }
    }
    Some((id?, 0, sound))
}

/// Copy unchanged records verbatim, allocating only at the first splice.
pub(super) fn filter(
    record: &[u8],
    edit: &mut dyn FnMut(&[u8]) -> Result<Option<Vec<u8>>>,
) -> Result<Option<Vec<u8>>> {
    let mut out = None;
    let mut offset = wire::HEADER_LEN;
    for child in wire::children(record)? {
        let child = child?;
        if let Some(replacement) = edit(child)? {
            out.get_or_insert_with(|| record[wire::HEADER_LEN..offset].to_vec())
                .extend(replacement);
        } else if let Some(out) = &mut out {
            out.extend_from_slice(child);
        }
        offset += child.len();
    }
    Ok(out.map(|data| wire::rebuild(record, &data)).transpose()?)
}

fn prune_extras(
    record: &[u8],
    tips: &HashSet<u32>,
    sounds: &HashSet<u32>,
    depth: usize,
) -> Result<Option<Vec<u8>>> {
    filter(record, &mut |r| {
        let ty = T::from(wire::record_type(r)?);
        match (depth, ty) {
            (0, T::SoundCollection) if !sounds.is_empty() => {},
            (1, T::Sound) => {
                // The file extension before the ID is optional.
                for field in wire::children(r)? {
                    let field = field?;
                    if wire::record_type(field)? == T::CString.as_u16()
                        && wire::record_instance(field)? == 2
                        && field.len() <= wire::HEADER_LEN + 20
                        && let Ok(id) = crate::text_edit::decode_utf16(wire::payload(field)?)
                        && let Ok(id) = id.parse::<u32>()
                        && sounds.contains(&id)
                    {
                        return Ok(Some(Vec::new()));
                    }
                }
                return Ok(None);
            },
            (0, T::DocInfoList) | (1, T::ProgTags) | (3, T::BinaryTagData) if !tips.is_empty() => {
            },
            (2, T::ProgBinaryTag) if tag_version(wire::payload(r)?) == Some(9) => {},
            (4, T::ExternalHyperlink9) => {
                if let Some(Ok(atom)) = wire::children(r)?.next()
                    && wire::record_type(atom)? == T::ExternalHyperlinkAtom.as_u16()
                    && tips.contains(&read_payload_u32(atom, 8)?)
                {
                    return Ok(Some(Vec::new()));
                }
                return Ok(None);
            },
            _ => return Ok(None),
        }
        let Some(updated) = prune_extras(r, tips, sounds, depth + 1)? else {
            return Ok(None);
        };
        let empty = updated.len() == 8
            || (ty == T::ProgBinaryTag && wire::children(&updated)?.count() == 1)
            || (ty == T::SoundCollection && updated.len() == 20);
        Ok(Some(if empty { Vec::new() } else { updated }))
    })
}

/// PowerPoint gives even a single audio or video frame a playback timeline.
/// Drop only a timeline whose visual targets all name that frame. Other
/// timelines still pass through the drawing editor's dependency checks.
pub(super) fn without_playback(page: &[u8], id: u32) -> Result<Option<Vec<u8>>> {
    filter(page, &mut |tags| {
        if wire::record_type(tags)? != T::ProgTags.as_u16() {
            return Ok(None);
        }
        filter(tags, &mut |tag| {
            if wire::record_type(tag)? != T::ProgBinaryTag.as_u16()
                || tag_version(wire::payload(tag)?) != Some(10)
            {
                return Ok(None);
            }
            filter(tag, &mut |data| {
                if wire::record_type(data)? != T::BinaryTagData.as_u16() {
                    return Ok(None);
                }
                let mut uses = Uses::default();
                for record in wire::children(data)? {
                    let record = record?;
                    match T::from(wire::record_type(record)?) {
                        T::BuildList if record.len() > 8 => return Ok(None),
                        T::ExtTimeNode => uses.scan(record, 64)?,
                        _ => {},
                    }
                }
                if uses.playback != Some(id) {
                    return Ok(None);
                }
                filter(data, &mut |record| {
                    Ok(matches!(
                        T::from(wire::record_type(record)?),
                        T::BuildList | T::ExtTimeNode | T::HashCode10Atom
                    )
                    .then(Vec::new))
                })
            })
        })
    })
}

#[cfg(test)]
mod tests {
    use super::super::Snapshot;
    use crate::Package;
    use litchi_core::Position;

    #[test]
    fn a_later_edit_can_repair_an_old_deletion() {
        let file =
            include_bytes!("../../../../test-data/poi/test-data/slideshow/ole2-embedding-2003.ppt");
        // Reproduce the old writer by publishing the structural edit alone.
        let mut raw = Snapshot::from_bytes(file.to_vec()).unwrap().edit().unwrap();
        raw.remove_slide(Position::new(0)).unwrap();
        let old = raw.commit().unwrap();
        let old = old.snapshot();
        // Earlier writers also kept an empty list after removing the last slide.
        let mut editor = super::super::records_of(old).unwrap();
        let doc = old.document.bytes();
        let repaired_list = super::filter(doc, &mut |child| {
            if super::wire::record_type(child)? != super::T::EndDocument.as_u16() {
                return Ok(None);
            }
            let mut empty = super::wire::container(super::T::SlideListWithText.as_u16(), 0, &[])?;
            empty.extend_from_slice(child);
            Ok(Some(empty))
        })
        .unwrap()
        .unwrap();
        editor
            .replace_persisted_record(old.document_persist_id, repaired_list)
            .unwrap();
        let bytes = editor.finish().unwrap();
        let source = Package::from_bytes(&bytes).unwrap();
        assert!(
            source
                .presentation()
                .unwrap()
                .ole_storage(2)
                .unwrap()
                .is_some()
        );
        let mut edit = source.edit().unwrap();
        edit.insert_slide(Position::new(0)).unwrap();
        let commit = edit.commit().unwrap();
        let view = commit.package().presentation().unwrap();
        assert!(view.ole_objects().unwrap().is_none());
        assert!(view.ole_storage(2).unwrap().is_none());
        let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), bytes);
        use litchi_core::patch::{BlobLimits, PatchLimits};
        let limits = PatchLimits::new(
            BlobLimits::new(100, 1 << 24, 1 << 26),
            1 << 20,
            64,
            16,
            4096,
            8 << 20,
        );
        for patch in [
            commit.patch().inverse().to_durable(limits).unwrap(),
            commit.patch().to_durable(limits).unwrap().inverse(),
        ] {
            let undo = commit.package().apply_durable(&patch).unwrap();
            let view = undo.package().presentation().unwrap();
            assert_eq!(view.slide_count(), 0);
            assert!(view.ole_storage(2).unwrap().is_some());
        }
    }
}
