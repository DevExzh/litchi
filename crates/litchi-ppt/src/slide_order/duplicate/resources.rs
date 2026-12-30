//! A duplicate shares picture bytes and sound data. Editable objects own
//! independent definitions and, for embedded OLE, independent storages.
use super::{Error, Result, Transaction, blank, problem, wire};
use crate::RecordType as T;
use crate::slide_order::{
    PackageError, objects, read_payload_u32,
    records::{Owner, Rewrite},
    visit_raw_records_mut,
};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Default)]
pub(super) struct Resources {
    pub(super) document: Option<Vec<u8>>,
    changes: Vec<Rewrite>,
    counts: Vec<u32>,
    persist: u32,
}

fn object() -> Error {
    problem(
        "the embedded object or media definition is missing, linked or ambiguous. Duplicate the slide in PowerPoint",
    )
}

impl Resources {
    pub(super) fn reserve_slide(&mut self, persist: u32) {
        self.persist = self.persist.max(persist);
    }

    pub(super) fn insert(&mut self, tx: &Transaction, data: &[u8]) -> Result<u32> {
        // The slide itself takes the first unused persist ID.
        if self.persist == 0 {
            self.persist = super::super::next_persist_id(
                &tx.allocation_base,
                &tx.working,
                &tx.inserted_records,
            )?;
        }
        self.persist += 1;
        let id = self.persist;
        if id > 0xfffff {
            return Err(
                PackageError::ResourceLimit("PPT persist ID space is exhausted".into()).into(),
            );
        }
        self.changes.push(Rewrite {
            owner: Owner::Persist(id),
            before: [].into(),
            after: data.into(),
        });
        Ok(id)
    }

    pub(super) fn objects(
        &mut self,
        tx: &Transaction,
        ids: &BTreeSet<u32>,
    ) -> Result<BTreeMap<u32, u32>> {
        let mut map = BTreeMap::new();
        if ids.is_empty() {
            return Ok(map);
        }
        let path = &[T::ExObjList as u16];
        let doc = self.document.take();
        let doc = doc.as_deref().unwrap_or(tx.working.document.bytes());
        let list = blank::find_nested(doc, path)?.ok_or_else(object)?;
        let seed = blank::find_nested(list, &[T::ExObjListAtom as u16])?.ok_or_else(object)?;
        if seed.len() != 12 || list.get(8..20) != Some(seed) {
            return Err(object());
        }
        let mut body = wire::payload(list)?.to_vec();
        let mut next = read_payload_u32(seed, 8)?;
        let reader = tx.working_presentation()?;
        for entry in wire::children(list)? {
            let entry = entry?;
            let Some((id, storage, _)) = objects::definition(entry) else {
                continue;
            };
            if id > read_payload_u32(seed, 8)? {
                return Err(object());
            }
            if !ids.contains(&id) {
                continue;
            }
            next = next
                .checked_add(1)
                .filter(|v| *v <= i32::MAX as u32)
                .ok_or_else(object)?;
            if map.insert(id, next).is_some() {
                return Err(object());
            }
            let start = body.len();
            body.extend_from_slice(entry);
            let copy = &mut body[start..];
            let ty = T::from(wire::record_type(entry)?);
            if ty == T::ExternalOleEmbed {
                let bytes = reader.record_bytes_in_snapshot(storage)?;
                if wire::record_type(bytes)? != T::ExternalOleObjectStg.as_u16() {
                    return Err(object());
                }
                let pid = self.insert(tx, bytes)?;
                let atom = field(copy, &[T::ExternalOleObjectAtom as u16])?;
                if atom.len() != 24 {
                    return Err(object());
                }
                atom[8..12].copy_from_slice(&next.to_le_bytes());
                atom[16..20].copy_from_slice(&pid.to_le_bytes());
            } else if storage == 0 && ty != T::ExternalHyperlink {
                let path: &[u16] = if matches!(ty, T::ExternalAviMovie | T::ExternalMciMovie) {
                    &[T::ExternalVideo as u16, T::ExternalMediaAtom as u16]
                } else {
                    &[T::ExternalMediaAtom as u16]
                };
                field(copy, path)?
                    .get_mut(..4)
                    .ok_or_else(object)?
                    .copy_from_slice(&next.to_le_bytes());
            } else {
                return Err(object());
            }
        }
        if ids.len() != map.len() {
            return Err(object());
        }
        body[8..12].copy_from_slice(&next.to_le_bytes());
        self.document = Some(blank::replace_nested(doc, path, &body)?);
        Ok(map)
    }

    pub(super) fn pictures(&mut self, drawing: &[u8]) -> Result<()> {
        // The BStore count occupies the twelve-bit record instance.
        if self.counts.is_empty() {
            self.counts.resize(4096, 0);
        }
        litchi_odraw::image::count_references(drawing, &mut self.counts)
            .map_err(PackageError::from)?;
        Ok(())
    }

    pub(super) fn publish(mut self, tx: &mut Transaction) -> Result<()> {
        let before = tx.working.document.bytes();
        if self.counts.iter().any(|n| *n != 0) {
            let doc = self.document.get_or_insert_with(|| before.to_vec());
            let store = field(doc, &[T::PPDrawingGroup as u16, 0xf000, 0xf001])?;
            let mut i = 0;
            visit_raw_records_mut(store, "picture store", |_, _, ty, entry| {
                i += 1;
                let added = *self.counts.get(i).ok_or_else(object)?;
                if added != 0 {
                    if ty != 0xf007 {
                        return Err(object());
                    }
                    let refs = read_payload_u32(entry, 24)?
                        .checked_add(added)
                        .ok_or_else(object)?;
                    entry[24..28].copy_from_slice(&refs.to_le_bytes());
                }
                Ok(())
            })?;
            if self.counts[i + 1..].iter().any(|n| *n != 0) {
                return Err(problem(
                    "the picture has no matching image slot. Repair it in PowerPoint",
                ));
            }
        }
        if let Some(doc) = self.document {
            self.changes.push(Rewrite {
                owner: Owner::Document,
                before: before.into(),
                after: doc.into(),
            });
            tx.publish_pages(self.changes)?;
            tx.live_document_changed = true;
        }
        Ok(())
    }
}

pub(super) fn field<'a>(record: &'a mut [u8], path: &[u16]) -> Result<&'a mut [u8]> {
    let child = blank::find_nested(record, path)?.ok_or_else(object)?;
    let at = child.as_ptr() as usize - record.as_ptr() as usize;
    let end = at + child.len();
    Ok(&mut record[at + 8..end])
}

// The same object number also appears as pictureId on an OLE frame.
pub(super) fn picture_ids(bytes: &mut [u8], map: &BTreeMap<u32, u32>) -> Result<()> {
    visit_raw_records_mut(bytes, "drawing", |_, n, t, data| {
        match t {
            0xf002..=0xf004 => picture_ids(data, map)?,
            0xf00b | 0xf121 | 0xf122 => {
                for field in data.chunks_exact_mut(6).take(usize::from(n)) {
                    if field[..2] == 0x10bu16.to_le_bytes()
                        && let Some(next) = map.get(&read_payload_u32(field, 2)?)
                    {
                        field[2..].copy_from_slice(&next.to_le_bytes());
                    }
                }
            },
            _ => {},
        }
        Ok(())
    })
}
