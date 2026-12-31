//! Replace picture-frame BLIPs without changing any other consumers of a slot.
mod add;
pub(in crate::slide_order) mod media;
mod ole;
use std::collections::HashMap;

use litchi_odraw::image::{self, builder::BlipBuilder};

use super::{
    DrawingChange, Error, PackageError, Refusal, Result, Target, Transaction, invalid, wire,
};
use crate::slide_order::{
    blank::{find_nested, replace_nested},
    build_picture_fbse, picture_stream, read_payload_u32,
    records::{Owner, Rewrite},
};
use crate::{Presentation, RecordType, shapes::PictureFrameKind};

const STORE: &[u16] = &[RecordType::PPDrawingGroup as u16, 0xf000, 0xf001];

fn unsupported(reason: &'static str) -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "src",
        reason,
    })
}

fn missing() -> Error {
    unsupported("expected an unambiguous embedded PPT picture frame and picture store")
}

// Count live simple fBid properties. Some producers set cRef to one even
// when several frames share the same picture. Superseded slides from
// incremental saves must not keep a slot alive.
impl Presentation {
    pub(crate) fn picture_references(&self, slots: usize) -> Result<Vec<u32>> {
        let mut counts = vec![0u32; slots + 1];
        for (_, &offset) in self.inner.persist_mapping.iter() {
            let page = self
                .document_stream()
                .get(offset as usize..)
                .ok_or_else(missing)?;
            if matches!(
                RecordType::from(wire::record_type(page)?),
                RecordType::Slide
                    | RecordType::Notes
                    | RecordType::MainMaster
                    | RecordType::Handout
                    | RecordType::Document
            ) {
                for child in wire::children(page)? {
                    let child = child?;
                    if matches!(
                        RecordType::from(wire::record_type(child)?),
                        RecordType::PPDrawingGroup | RecordType::PPDrawing
                    ) {
                        image::count_references(wire::payload(child)?, &mut counts)
                            .map_err(PackageError::from)?;
                    }
                }
            }
        }
        Ok(counts)
    }
}

/// Replacing the entire object with a picture also releases the OLE flag,
/// pictureId and activation action. Independent clicks and anchors survive.
fn detach(shape: &[u8], id: u32, kind: PictureFrameKind) -> Result<Vec<u8>> {
    use crate::slide_order::objects::filter;
    let mut found = false;
    let bytes = filter(shape, &mut |r| match wire::record_type(r)? {
        0xf00a => {
            let mut fsp = r.to_vec();
            *fsp.get_mut(12).ok_or_else(missing)? &= !0x10;
            Ok(Some(fsp))
        },
        0xf00b | 0xf121 | 0xf122 => {
            let n = usize::from(wire::record_instance(r)?);
            let mut opt = r.to_vec();
            for prop in opt[8..].chunks_exact_mut(6).take(n) {
                if u16::from_le_bytes([prop[0], prop[1]]) & 0xbfff == 0x010b
                    && read_payload_u32(prop, 2)? == id
                {
                    prop[2..].fill(0);
                }
            }
            Ok(Some(opt))
        },
        0xf011 => {
            let data = filter(
                r,
                &mut |host| match RecordType::from(wire::record_type(host)?) {
                    RecordType::ExternalObjectRefAtom if read_payload_u32(host, 8)? == id => {
                        found = true;
                        Ok(Some(Vec::new()))
                    },
                    RecordType::AnimationInfo if kind == PictureFrameKind::Media => {
                        Ok(Some(Vec::new()))
                    },
                    // The frame reader requires one object reference and
                    // at most one activation action on this ClientData.
                    // Check the ID after visiting every sibling, regardless of order.
                    RecordType::InteractiveInfo
                        if wire::children(host)?.next().transpose()?.is_some_and(|a| {
                            a.get(2..4)
                                == Some(&RecordType::InteractiveInfoAtom.as_u16().to_le_bytes())
                                && matches!(
                                    (kind, a.get(16)),
                                    (PictureFrameKind::OleObject, Some(5))
                                        | (PictureFrameKind::Media, Some(6))
                                )
                        }) =>
                    {
                        Ok(Some(Vec::new()))
                    },
                    _ => Ok(None),
                },
            )?;
            Ok(data.map(|record| {
                if record.len() == 8 {
                    Vec::new()
                } else {
                    record
                }
            }))
        },
        _ => Ok(None),
    })?;
    bytes.filter(|_| found).ok_or_else(missing)
}

fn retarget(shape: &[u8], previous: u32, next: u32, out: &mut Vec<u8>) -> Result<()> {
    let start = out.len();
    out.extend_from_slice(shape);
    let mut at = start + 8;
    let mut found = false;
    for child in wire::children(shape)? {
        let child = child?;
        let ty = wire::record_type(child)?;
        if matches!(ty, 0xf00b | 0xf121 | 0xf122) {
            let n = usize::from(wire::record_instance(child)?);
            for (i, field) in child[8..]
                .get(..6 * n)
                .ok_or_else(missing)?
                .chunks_exact(6)
                .enumerate()
            {
                let key = u16::from_le_bytes([field[0], field[1]]);
                let value = read_payload_u32(field, 2)?;
                match key & 0x3fff {
                    0x104 => {
                        if found || ty != 0xf00b || key != 0x4104 || value != previous {
                            return Err(missing());
                        }
                        found = true;
                        let slot = at + 10 + 6 * i;
                        out[slot..slot + 4].copy_from_slice(&next.to_le_bytes());
                    },
                    0x106 if value & 12 != 0 => return Err(unsupported("the picture is linked")),
                    0x10f if value != 0 => {
                        return Err(unsupported("the picture has a separate print image"));
                    },
                    _ => {},
                }
            }
        }
        at += child.len();
    }
    if !found {
        return Err(missing());
    }
    wire::finish_drawing_edit(shape, out, start)?;
    Ok(())
}

fn stored_images<'a>(
    blocks: &[image::Block<'a>],
    delay: image::Delay<'a>,
    fills: bool,
) -> HashMap<&'a [u8], usize> {
    // Inactive slots can still own a delayed BLIP retained for undo.
    // Match the actual bytes too, since a producer can repeat a UID.
    let mut stored = HashMap::new();
    for (i, block) in blocks.iter().enumerate() {
        let image::Block::Entry(entry) = block else {
            continue;
        };
        // Picture-frame source replacement supports delayed slots only.
        let data = if fills
            && entry.record().len() > 36
            && let Ok(image::Storage::Embedded(blip)) = entry.storage()
        {
            blip.data()
        } else if entry.size() != 0
            && let Some(offset) = entry.delay_offset()
            && let Ok(image::Block::Blip(blip)) = delay.at(offset)
            && entry.size() as usize == blip.record().len() as usize + 8
            && entry.win() == blip.kind()
            && blip
                .uids()
                .is_some_and(|ids| ids.effective() == entry.uid())
        {
            blip.data()
        } else {
            continue;
        };
        stored.insert(data, i + 1);
    }
    stored
}

fn append_bitmap(
    pictures: &mut Vec<u8>,
    slots: usize,
    kind: image::Kind,
    data: &[u8],
    geometry: Option<(image::Rect, image::Point)>,
) -> Result<Vec<u8>> {
    if slots == 4095 {
        return Err(PackageError::ResourceLimit("the PPT picture store is full".into()).into());
    }
    let offset = u32::try_from(pictures.len()).map_err(|_| missing())?;
    let image = if let Some((bounds, extent)) = geometry {
        BlipBuilder::meta(kind, data, bounds, extent)
    } else {
        BlipBuilder::bitmap(kind, data)
    }
    .map_err(|_| missing())?;
    image
        .write(pictures, Default::default())
        .map_err(|_| missing())?;
    build_picture_fbse(&pictures[offset as usize..], offset)
}

impl Transaction {
    pub(crate) fn set_picture_sources(
        &mut self,
        sources: &[(Target, &[u8], Option<&str>)],
    ) -> Result<()> {
        if sources.is_empty() {
            return Ok(());
        }
        let reader = self.working_presentation()?;
        let document = self.working.document.bytes();
        let store = find_nested(document, STORE)?.ok_or_else(missing)?;
        let slots = image::Store::parse(store, Default::default()).map_err(PackageError::from)?;
        let blocks = slots
            .iter()
            .collect::<std::result::Result<Vec<_>, _>>()
            .map_err(PackageError::from)?;
        let mut entries: Vec<_> = wire::children(store)?
            .map(|r| r.map(<[u8]>::to_vec))
            .collect::<crate::package::Result<_>>()?;
        let mut counts = reader.picture_references(entries.len())?;
        let original = picture_stream(&self.working)?;
        if original.is_empty() {
            return Err(missing());
        }
        let delay = image::Delay::new(&original, Default::default());
        let context = image::Context::new().with_delay(delay);
        let mut pictures = original.clone();
        let mut stored = stored_images(&blocks, delay, false);
        let mut changed = Vec::new();
        let mut pages = vec![Vec::new(); self.working.document.slides().len()];
        let positions: HashMap<_, _> = self
            .working
            .document
            .slides()
            .iter()
            .enumerate()
            .map(|(i, s)| (s.persist_id(), i))
            .collect();
        let slides = self.document.slides()?;
        for &(target, data, name) in sources {
            let persist = slides
                .get(target.slide().get())
                .ok_or_else(missing)?
                .persist_id();
            let position = positions.get(&persist).ok_or_else(missing)?;
            pages[*position].push((target.shape().get(), data, name));
        }
        for (position, targets) in pages.into_iter().enumerate() {
            if targets.is_empty() {
                continue;
            }
            let slide = reader.slide_at(position)?.ok_or_else(missing)?;
            let shapes = slide.shapes()?;
            let mut selected = HashMap::new();
            let mut edits = Vec::with_capacity(targets.len());
            let mut media = Vec::new();
            for (index, data, name) in targets {
                let shape = shapes.get(index).ok_or_else(missing)?;
                let picture = shape
                    .as_picture()
                    .filter(|p| {
                        p.frame_kind() == PictureFrameKind::Picture
                            || p.external_object_id().is_some()
                    })
                    .ok_or_else(missing)?;
                let external = picture
                    .external_object_id()
                    .map(|id| (id, picture.frame_kind()));
                if picture.frame_kind() == PictureFrameKind::Media {
                    media.push(shape.id());
                }
                let name = name.filter(|&n| shape.name().or_else(|| picture.name()) != Some(n));
                let old = usize::from(picture.blip_id().ok_or_else(missing)?.get());
                let Some(image::Block::Entry(entry)) = blocks.get(old - 1) else {
                    return Err(missing());
                };
                let blip = entry
                    .resolve(context)
                    .map_err(PackageError::from)?
                    .ok_or_else(missing)?;
                if selected.insert(shape.id(), edits.len()).is_some() {
                    return Err(invalid("a picture was assigned more than once"));
                }
                let kind = crate::writer::blip::replacement_kind(data).map_err(Error::Refused)?;
                let payload = crate::writer::blip::bitmap_payload(data);
                if blip.data() == data || blip.data() == payload {
                    edits.push((old as u32, old as u32, name, external));
                    continue;
                }
                if !matches!(
                    entry.storage().map_err(PackageError::from)?,
                    image::Storage::Delay(_)
                ) {
                    return Err(missing());
                }
                let next = if let Some(&next) = stored.get(payload) {
                    next
                } else {
                    entries.push(append_bitmap(
                        &mut pictures,
                        entries.len(),
                        kind,
                        payload,
                        None,
                    )?);
                    counts.push(0);
                    stored.insert(payload, entries.len());
                    entries.len()
                };
                counts[old] = counts[old].checked_sub(1).ok_or_else(missing)?;
                counts[next] += 1;
                // [MS-ODRAW] 2.2.32 reserves a slot with cRef zero.
                // Leave the original BLIP available to previous user edits.
                entries[old - 1][32..36].copy_from_slice(&counts[old].to_le_bytes());
                entries[next - 1][32..36].copy_from_slice(&counts[next].to_le_bytes());
                edits.push((old as u32, next as u32, name, external));
            }
            if edits.iter().all(|(old, next, name, external)| {
                old == next && name.is_none() && external.is_none()
            }) {
                continue;
            }
            let limits = crate::odraw::limits_for_source(self.source.limits());
            let mut update = self.rewrite_frames(
                &reader,
                position,
                shapes,
                selected,
                &mut |slot, child, output| {
                    let (old, next, name, external) = edits[slot];
                    let detached;
                    let child = if let Some((id, kind)) = external {
                        detached = detach(child, id, kind)?;
                        detached.as_slice()
                    } else {
                        child
                    };
                    let renamed;
                    let child = if let Some(name) = name {
                        renamed = super::rewrite(
                            child,
                            &[DrawingChange::Name(name.to_owned())],
                            limits,
                            &Default::default(),
                            false,
                        )?;
                        renamed.as_slice()
                    } else {
                        child
                    };
                    if old == next {
                        output.extend_from_slice(child);
                        Ok(())
                    } else {
                        retarget(child, old, next, output)
                    }
                },
            )?;
            if let Some(update) = &mut update {
                for id in media {
                    if let Some(after) =
                        crate::slide_order::objects::without_playback(&update.after, id)?
                    {
                        update.after = after.into();
                    }
                }
            }
            changed.extend(update);
        }
        if changed.is_empty() {
            return Ok(());
        }
        let mut after = replace_nested(document, STORE, &entries.concat())?;
        let offset = store.as_ptr() as usize - document.as_ptr() as usize;
        after[offset..offset + 2]
            .copy_from_slice(&(((entries.len() as u16) << 4) | 15).to_le_bytes());
        let document_changed = after != document;
        if document_changed {
            changed.push(Rewrite {
                owner: Owner::Document,
                before: document.into(),
                after: after.into(),
            });
        }
        if pictures.len() != original.len() {
            changed.push(Rewrite {
                owner: Owner::Pictures,
                before: original.into(),
                after: pictures.into(),
            });
        }
        self.publish_pages(changed)?;
        self.live_document_changed |= document_changed;
        Ok(())
    }
}

// The only store reference a fill replacement can release is fBid|fillBlip.
// Avoid copying the live document when the slide has no such descriptor.
pub(super) fn has_store_fill(reader: &Presentation, persist: u32) -> bool {
    reader
        .record_bytes_in_snapshot(persist)
        .is_ok_and(has_reference)
}

fn has_reference(bytes: &[u8]) -> bool {
    bytes.windows(2).any(|pair| pair == [0x86, 0x41])
}

// Update only changed slots, counting references from live persist owners.
pub(in crate::slide_order) fn release_slots(
    reader: &Presentation,
    document: Option<&[u8]>,
    before: &[u8],
    after: &[u8],
) -> Result<Option<Vec<u8>>> {
    release(reader, document, before, after, &mut Vec::new())
}

pub(in crate::slide_order) fn release(
    reader: &Presentation,
    document: Option<&[u8]>,
    before: &[u8],
    after: &[u8],
    freed: &mut Vec<usize>,
) -> Result<Option<Vec<u8>>> {
    let Some(document) = document else {
        return Ok(None);
    };
    let Some(store) = find_nested(document, STORE)? else {
        return Ok(None);
    };
    let slots = image::Store::parse(store, Default::default()).map_err(PackageError::from)?;
    let slots = usize::from(slots.len());
    let count = |page| {
        let mut counts = vec![0; slots + 1];
        let drawing = find_nested(page, &[RecordType::PPDrawing as u16])?.ok_or_else(missing)?;
        image::count_references(wire::payload(drawing)?, &mut counts)
            .map_err(PackageError::from)?;
        Ok::<_, Error>(counts)
    };
    let old = count(before)?;
    let new = count(after)?;
    if old == new {
        return Ok(None);
    }
    let live = reader.picture_references(slots)?;
    let mut entries = Vec::with_capacity(store.len());
    for (id, entry) in (1..).zip(wire::children(store)?) {
        let mut entry = entry?;
        let mut header;
        if old[id] != new[id] {
            if wire::record_type(entry)? != 0xf007 {
                return Err(missing());
            }
            let refs = live[id]
                .checked_sub(old[id])
                .and_then(|n| n.checked_add(new[id]))
                .ok_or_else(missing)?;
            let (fixed, rest) = entry.split_first_chunk::<44>().ok_or_else(missing)?;
            // [MS-ODRAW] 2.2.32: an empty FBSE cannot contain a BLIP.
            // The optional name precedes the embedded data.
            if refs == 0 && rest.len() > usize::from(fixed[41]) {
                header = [0; 44];
                header[..8].copy_from_slice(&[2, 0, 7, 0xf0, 36, 0, 0, 0]);
                header[8..].copy_from_slice(&crate::odraw::EMPTY_FBSE);
                entry = &[];
            } else {
                if refs == 0 && read_payload_u32(fixed, 28)? != 0 {
                    freed.push(id);
                }
                header = *fixed;
                header[32..36].copy_from_slice(&refs.to_le_bytes());
                entry = rest;
            }
            entries.extend_from_slice(&header);
        }
        entries.extend_from_slice(entry);
    }
    let result = replace_nested(document, STORE, &entries)?;
    Ok(Some(result))
}

/// One slot per edit and the store additions for the entire slide.
/// OfficeArt fillBlip_complex can be ignored by PowerPoint.
#[derive(Default)]
pub(super) struct FillStore {
    existing: u32,
    slots: Vec<u32>,
    entries: Vec<Vec<u8>>,
    stream: Option<Rewrite>,
}

impl FillStore {
    pub(super) fn register(reader: &Presentation, changes: &[&DrawingChange]) -> Result<Self> {
        let payloads = changes
            .iter()
            .map(|c| c.bitmap_payload())
            .collect::<Vec<_>>();
        Self::register_payloads(reader, &payloads, None)
    }

    fn register_payloads(
        reader: &Presentation,
        payloads: &[Option<(image::Kind, std::borrow::Cow<'_, [u8]>)>],
        geometry: Option<(image::Rect, image::Point)>,
    ) -> Result<Self> {
        let original = reader.pictures_bytes()?;
        let source = original.unwrap_or_default();
        let blocks = reader
            .image_store()?
            .map(|store| store.iter().collect::<std::result::Result<Vec<_>, _>>())
            .transpose()
            .map_err(PackageError::from)?
            .unwrap_or_default();
        let mut stored =
            stored_images(&blocks, image::Delay::new(source, Default::default()), true);
        let mut result = Self {
            existing: blocks.len() as u32,
            ..Self::default()
        };
        let mut pictures = Vec::new();
        for item in payloads {
            let Some((kind, payload)) = item else {
                result.slots.push(0);
                continue;
            };
            let id = if let Some(&id) = stored.get(payload.as_ref()) {
                id
            } else {
                if result.entries.is_empty() {
                    pictures.extend_from_slice(source);
                }
                let n = blocks.len() + result.entries.len();
                result
                    .entries
                    .push(append_bitmap(&mut pictures, n, *kind, payload, geometry)?);
                stored.insert(payload.as_ref(), n + 1);
                n + 1
            };
            result.slots.push(id as u32);
        }
        if !result.entries.is_empty() {
            result.stream = Some(Rewrite {
                owner: if original.is_some() {
                    Owner::Pictures
                } else {
                    Owner::NewPictures
                },
                before: source.into(),
                after: pictures.into(),
            });
        }
        Ok(result)
    }

    /// The one-based slot and whether this edit will append it.
    pub(super) fn slot(&self, index: usize) -> (u32, bool) {
        let id = self.slots.get(index).copied().unwrap_or_default();
        (id, id > self.existing)
    }

    pub(super) fn publish(
        self,
        tx: &mut Transaction,
        reader: &Presentation,
        update: Rewrite,
    ) -> Result<()> {
        self.publish_with_document(tx, reader, update, None)
    }

    pub(super) fn publish_with_document(
        self,
        tx: &mut Transaction,
        reader: &Presentation,
        update: Rewrite,
        resized: Option<&[u8]>,
    ) -> Result<()> {
        let original = tx.working.document.bytes();
        let document = resized.unwrap_or(original);
        let expanded;
        let after = if self.entries.is_empty() {
            document
        } else {
            let group = find_nested(document, &STORE[..1])?.ok_or_else(missing)?;
            let bytes =
                crate::slide_order::append_officeart_bstore(wire::payload(group)?, &self.entries)?;
            expanded = replace_nested(document, &STORE[..1], &bytes)?;
            expanded.as_slice()
        };
        let mut edits = Vec::with_capacity(3);
        let revised = if !self.slots.is_empty() || has_reference(&update.before) {
            release_slots(reader, Some(after), &update.before, &update.after)?
        } else {
            None
        };
        // Adding a background can grow the drawing without adding a picture.
        if let Some(after) = revised
            .as_deref()
            .or(resized.filter(|_| self.slots.is_empty()))
            && after != original
        {
            edits.push(Rewrite {
                owner: Owner::Document,
                before: original.into(),
                after: after.into(),
            });
        }
        let changed = !edits.is_empty();
        if !changed && !self.entries.is_empty() {
            return Err(PackageError::Corrupted(
                "new PPT pictures have no corresponding picture store update".into(),
            )
            .into());
        }
        edits.push(update);
        if changed {
            edits.extend(self.stream);
        }
        tx.publish_pages(edits)?;
        tx.live_document_changed |= changed;
        Ok(())
    }
}

/// Remove delayed BLIPs whose last live reference disappeared. Slot numbers
/// stay stable. Some producers give several slots the same offset.
pub(in crate::slide_order) fn discard(
    reader: &Presentation,
    document: &mut [u8],
    freed: &[usize],
) -> Result<Option<Rewrite>> {
    use std::collections::BTreeMap;
    let original = reader.pictures_bytes()?.ok_or_else(missing)?;
    let store = find_nested(document, STORE)?.ok_or_else(missing)?;
    let mut offsets = BTreeMap::<usize, Vec<usize>>::new();
    let mut empty = Vec::new();
    for (id, entry) in (1..).zip(wire::children(store)?) {
        let entry = entry?;
        if wire::record_type(entry)? != 0xf007 || read_payload_u32(entry, 28)? == 0 {
            continue;
        }
        let offset = read_payload_u32(entry, 36)?;
        if offset == u32::MAX || entry.len() != 44 + usize::from(entry[41]) {
            continue;
        }
        let at = entry.as_ptr() as usize - document.as_ptr() as usize;
        let remaining = offsets.entry(offset as usize).or_default();
        if freed.binary_search(&id).is_ok() {
            empty.push(at);
        } else {
            remaining.push(at);
        }
    }
    for at in empty {
        // Leave the optional name intact and retire the delayed reference.
        document[at + 28..at + 36].fill(0);
        document[at + 36..at + 40].fill(0xff);
    }
    let mut pictures = Vec::new();
    let mut start = 0;
    let mut end = 0;
    for (offset, remaining) in offsets {
        if offset < end || offset > original.len() {
            return Err(missing());
        }
        end = offset + 8 + wire::payload(&original[offset..])?.len();
        if remaining.is_empty() {
            image::Blip::parse(&original[offset..end], Default::default())
                .map_err(PackageError::from)?;
            pictures.extend_from_slice(&original[start..offset]);
            start = end;
        } else if start > 0 {
            let next = u32::try_from(pictures.len() + offset - start).map_err(|_| missing())?;
            for at in remaining {
                document[at + 36..at + 40].copy_from_slice(&next.to_le_bytes());
            }
        }
    }
    if start == 0 {
        return Ok(None);
    }
    pictures.extend_from_slice(&original[start..]);
    Ok(Some(Rewrite {
        owner: Owner::Pictures,
        before: original.into(),
        after: pictures.into(),
    }))
}

#[test]
fn deleting_a_named_blip_preserves_the_next_slots_name_and_bytes() {
    use crate::slide_order::Snapshot;
    let mut builder = crate::writer::Builder::new();
    let slide = builder.add_slide().unwrap();
    for data in [b"first".as_slice(), b"second"] {
        builder
            .add_picture_as(slide, 1, 1, 10, 10, data.to_vec(), image::Kind::Png)
            .unwrap();
    }
    let source = Snapshot::from_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let mut tx = source.edit().unwrap();
    tx.stage_records(None, true, |view| {
        let doc = view.document.unwrap();
        let mut entries = Vec::new();
        for (n, entry) in wire::children(find_nested(doc, STORE)?.unwrap())?.enumerate() {
            let entry = entry?;
            let mut data = wire::payload(entry)?.to_vec();
            data[33] = 4;
            data.extend_from_slice(&[b'A' + n as u8, 0, 0, 0]);
            entries.extend(wire::rebuild(entry, &data)?);
        }
        Ok(crate::slide_order::records::Replacement {
            document: Some(replace_nested(doc, STORE, &entries)?),
            slide: None,
        })
    })
    .unwrap();
    let before = tx.commit().unwrap();
    let mut tx = before.snapshot().edit().unwrap();
    let reader = tx.working_presentation().unwrap();
    let id = reader.slide_at(0).unwrap().unwrap().shapes().unwrap()[0].id();
    tx.remove_drawing(litchi_core::Position::new(0), id)
        .unwrap();
    let reader = tx.working_presentation().unwrap();
    let image = reader.image_at(2).unwrap().unwrap();
    assert_eq!(image.name(), Some("B"));
    assert_eq!(image.data().unwrap(), b"second");
    let removed = tx.commit().unwrap();
    let prior = removed.patch().inverse().apply(removed.snapshot()).unwrap();
    assert_eq!(prior.bytes(), before.snapshot().bytes());
    assert_eq!(
        before.patch().inverse().apply(&prior).unwrap().bytes(),
        source.bytes()
    );
}
