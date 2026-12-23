//! Replace picture-frame BLIPs without changing any other consumers of a slot.
use std::collections::HashMap;

use litchi_odraw::image::{self, builder::BlipBuilder};

use super::{Error, PackageError, Position, Refusal, Result, Target, Transaction, invalid, wire};
use crate::slide_order::{
    blank::{find_nested, replace_nested},
    build_picture_fbse, picture_stream, read_payload_u32,
    records::{Owner, Rewrite},
};
use crate::{Presentation, RecordType, shapes::PictureFrameKind};

const GROUP: &[u16] = &[RecordType::PPDrawing as u16, 0xf002, 0xf003];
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
fn references(reader: &Presentation, slots: usize) -> Result<Vec<u32>> {
    let mut counts = vec![0u32; slots + 1];
    let mut stack = Vec::new();
    for (_, &offset) in reader.inner.persist_mapping.iter() {
        let page = reader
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
                    stack.push(child);
                }
            }
        }
    }
    count_references(stack, &mut counts)?;
    Ok(counts)
}

fn count_references(mut stack: Vec<&[u8]>, counts: &mut [u32]) -> Result<()> {
    while let Some(parent) = stack.pop() {
        for child in wire::children(parent)? {
            let child = child?;
            if matches!(wire::record_type(child)?, 0xf00b | 0xf121 | 0xf122) {
                let n = usize::from(wire::record_instance(child)?);
                for field in child[8..].get(..6 * n).ok_or_else(missing)?.chunks_exact(6) {
                    if field[1] & 0xc0 == 0x40
                        && let Some(count) = counts.get_mut(read_payload_u32(field, 2)? as usize)
                    {
                        *count = count.checked_add(1).ok_or_else(missing)?;
                    }
                }
            } else if wire::record_version(child)? == 15 && wire::record_type(child)? != 0xf001 {
                stack.push(child);
            }
        }
    }
    Ok(())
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

// Rebuild the patriarch group once, even when the command addresses
// every picture on a slide.
fn replace_frames(
    before: &[u8],
    mut selected: HashMap<u32, (u32, u32, Option<&str>)>,
    limits: super::Limits,
) -> Result<Vec<u8>> {
    let group = find_nested(before, GROUP)?.ok_or_else(missing)?;
    let mut output = Vec::with_capacity(group.len());
    for child in wire::children(group)? {
        let child = child?;
        if wire::record_type(child)? == 0xf004
            && let Some(id) = wire::shape_id_of(child)?
            && let Some((old, next, name)) = selected.remove(&id)
        {
            let renamed;
            let child = if let Some(name) = name {
                renamed = super::rewrite(
                    child,
                    &[super::DrawingChange::Name(name.to_owned())],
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
            } else {
                retarget(child, old, next, &mut output)?;
            }
        } else {
            output.extend_from_slice(child);
        }
    }
    if !selected.is_empty() {
        return Err(missing());
    }
    replace_nested(before, GROUP, &output)
}

fn append_bitmap(
    pictures: &mut Vec<u8>,
    slots: usize,
    kind: image::Kind,
    data: &[u8],
) -> Result<Vec<u8>> {
    if slots == 4095 {
        return Err(PackageError::ResourceLimit("the PPT picture store is full".into()).into());
    }
    let offset = u32::try_from(pictures.len()).map_err(|_| missing())?;
    let image = BlipBuilder::bitmap(kind, data).map_err(|_| missing())?;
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
        let mut counts = references(&reader, entries.len())?;
        let original = picture_stream(&self.working)?;
        if original.is_empty() {
            return Err(missing());
        }
        let delay = image::Delay::new(&original, Default::default());
        let context = image::Context::new().with_delay(delay);
        let mut pictures = original.clone();
        // Inactive slots can still own a delayed BLIP retained for undo.
        // Match the actual bytes too, since a producer can repeat a UID.
        let mut stored = HashMap::new();
        for (i, block) in blocks.iter().enumerate() {
            if let image::Block::Entry(entry) = block
                && entry.size() != 0
                && let Some(offset) = entry.delay_offset()
                && let Ok(image::Block::Blip(blip)) = delay.at(offset)
                && entry.size() as usize == blip.record().len() as usize + 8
                && entry.win() == blip.kind()
                && blip
                    .uids()
                    .is_some_and(|ids| ids.effective() == entry.uid())
            {
                stored.insert(blip.data(), i + 1);
            }
        }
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
            for (index, data, name) in targets {
                let shape = shapes.get(index).ok_or_else(missing)?;
                let picture = shape
                    .as_picture()
                    .filter(|p| p.frame_kind() == PictureFrameKind::Picture)
                    .ok_or_else(missing)?;
                let name = name.filter(|&n| shape.name().or_else(|| picture.name()) != Some(n));
                let old = usize::from(picture.blip_id().ok_or_else(missing)?.get());
                let Some(image::Block::Entry(entry)) = blocks.get(old - 1) else {
                    return Err(missing());
                };
                let blip = entry
                    .resolve(context)
                    .map_err(PackageError::from)?
                    .ok_or_else(missing)?;
                if selected.contains_key(&shape.id()) {
                    return Err(invalid("a picture was assigned more than once"));
                }
                let kind = crate::writer::blip::replacement_kind(data).map_err(Error::Refused)?;
                let payload = crate::writer::blip::bitmap_payload(data);
                if blip.data() == data || blip.data() == payload {
                    selected.insert(shape.id(), (old as u32, old as u32, name));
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
                    entries.push(append_bitmap(&mut pictures, entries.len(), kind, payload)?);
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
                selected.insert(shape.id(), (old as u32, next as u32, name));
            }
            if selected
                .values()
                .all(|(old, next, name)| old == next && name.is_none())
            {
                continue;
            }
            if shapes
                .iter()
                .filter(|s| selected.contains_key(&s.id()))
                .count()
                != selected.len()
            {
                return Err(missing());
            }
            let before = reader
                .record_bytes_in_snapshot(self.working.document.slides()[position].persist_id())?;
            let after = replace_frames(
                before,
                selected,
                crate::odraw::limits_for_source(self.source.limits()),
            )?;
            changed.push(Rewrite {
                owner: Owner::Slide(Position::new(position)),
                before: before.into(),
                after: after.into(),
            });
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
        .is_ok_and(|bytes| bytes.windows(2).any(|pair| pair == [0x86, 0x41]))
}

// [MS-ODRAW] 2.3.7.7 permits an inline BLIP even in a presentation
// without a Pictures stream. Only slots losing a reference need a new cRef.
pub(super) fn release_slots(
    reader: &Presentation,
    document: Option<&[u8]>,
    before: &[u8],
    after: &[u8],
) -> Result<Option<Vec<u8>>> {
    let Some(document) = document else {
        return Ok(None);
    };
    let Some(store) = find_nested(document, STORE)? else {
        return Ok(None);
    };
    let slots = usize::from(wire::record_instance(store)?);
    let count = |page| {
        let mut counts = vec![0; slots + 1];
        let drawing = find_nested(page, &GROUP[..1])?.ok_or_else(missing)?;
        count_references(vec![drawing], &mut counts)?;
        Ok::<_, Error>(counts)
    };
    let old = count(before)?;
    let new = count(after)?;
    if old == new {
        return Ok(None);
    }
    let live = references(reader, slots)?;
    let mut result = document.to_vec();
    for (i, entry) in wire::children(store)?.enumerate() {
        let entry = entry?;
        let id = i + 1;
        if id > slots {
            return Err(missing());
        }
        if old[id] == new[id] {
            continue;
        }
        if wire::record_type(entry)? != 0xf007 || entry.len() < 44 {
            return Err(missing());
        }
        let refs = live[id]
            .checked_sub(old[id])
            .and_then(|n| n.checked_add(new[id]))
            .ok_or_else(missing)?;
        let offset = entry.as_ptr() as usize - document.as_ptr() as usize + 32;
        result[offset..offset + 4].copy_from_slice(&refs.to_le_bytes());
    }
    Ok(Some(result))
}
