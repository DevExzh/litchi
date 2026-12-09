//! A bounded replacement keeps the FBSE and bitmap BLIP framing. A new
//! inline PICF prevents other characters sharing the old PICF from changing.
use super::{
    RevisionEditor, SPRM_C_PIC_LOCATION, corrupted, fib_pair, main_drawing, picture_pib, slice,
};
use crate::package::Result;
use litchi_odraw::image::{Blip, Block, Entry, Id, Storage};
use litchi_odraw::{Record, RecordKind};

/// Locations in the owning stream, obtained from checked OfficeArt records.
struct BitmapSlot {
    entry_uid: Option<usize>,
    blip_uid: usize,
    payload: std::ops::Range<usize>,
}
impl BitmapSlot {
    fn of(block: Block<'_>, owner: &[u8], data: &[u8], shared_store: bool) -> Result<Option<Self>> {
        let (blip, entry_uid) = match block {
            Block::Blip(blip) if !shared_store => (blip, None),
            Block::Entry(entry) => {
                if shared_store && entry.refs() != 1 {
                    return Ok(None);
                }
                let Storage::Embedded(blip) =
                    entry.storage().map_err(|e| corrupted(e.to_string()))?
                else {
                    return Ok(None);
                };
                if entry.kind().map_err(|e| corrupted(e.to_string()))? != blip.kind() {
                    return Ok(None);
                }
                let offset = entry
                    .record()
                    .data_offset(owner)
                    .ok_or_else(|| corrupted("FBSE exceeds its owner"))?;
                (blip, Some(offset + 2))
            },
            _ => return Ok(None),
        };
        let Some(bitmap) = blip.bitmap() else {
            return Ok(None);
        };
        if bitmap.uids().second().is_some() || bitmap.data().len() != data.len() {
            return Ok(None);
        }
        let Ok(new) = crate::writer::Picture::from_parts_as(data.to_vec(), blip.kind(), 1, 1)
        else {
            return Ok(None);
        };
        if new.data() != data {
            return Ok(None);
        }
        let uid = bitmap
            .record()
            .data_offset(owner)
            .ok_or_else(|| corrupted("BLIP exceeds its owner"))?;
        let start = uid + 17; // rgbUid followed by the one-byte bitmap tag
        let end = start
            .checked_add(data.len())
            .ok_or_else(|| corrupted("bitmap extent overflows"))?;
        if owner.get(start..end) != Some(bitmap.data()) {
            return Err(corrupted("bitmap data exceeds its BLIP"));
        }
        Ok(Some(Self {
            entry_uid,
            blip_uid: uid,
            payload: start..end,
        }))
    }

    fn write(&self, owner: &mut [u8], data: &[u8]) {
        let digest = litchi_odraw::image::write::digest(data);
        if let Some(uid) = self.entry_uid {
            owner[uid..uid + 16].copy_from_slice(digest.as_bytes());
        }
        owner[self.blip_uid..self.blip_uid + 16].copy_from_slice(digest.as_bytes());
        owner[self.payload.clone()].copy_from_slice(data);
    }
}

/// Copy a delayed BLIP before redirecting its FBSE, since a different FBSE
/// can refer to the same physical WordDocument offset.
fn replace_block(
    block: Block<'_>,
    owner: &[u8],
    destination: &mut [u8],
    original_word: &[u8],
    word: &mut Vec<u8>,
    data: &[u8],
    shared_store: bool,
) -> Result<Option<bool>> {
    if let Block::Entry(entry) = &block
        && let Storage::Delay(offset) = entry.storage().map_err(|e| corrupted(e.to_string()))?
    {
        let offset = offset.get() as usize;
        let (record, len) = Record::parse(original_word, offset, Default::default())
            .map_err(|e| corrupted(e.to_string()))?;
        let blip =
            Blip::from_record(record, Default::default()).map_err(|e| corrupted(e.to_string()))?;
        if entry.kind().map_err(|e| corrupted(e.to_string()))? != blip.kind()
            || usize::try_from(entry.size()).ok() != Some(len)
        {
            return Ok(None);
        }
        let original = &original_word[offset..offset + len];
        let Some(slot) = BitmapSlot::of(Block::Blip(blip), original, data, false)? else {
            return Ok(None);
        };
        if original[slot.payload.clone()] == *data {
            return Ok(Some(false));
        }
        if shared_store && entry.refs() != 1 {
            return Ok(None);
        }
        let entry_offset = entry
            .record()
            .data_offset(owner)
            .ok_or_else(|| corrupted("FBSE exceeds its owner"))?;
        let new_offset =
            u32::try_from(word.len()).map_err(|_| corrupted("picture delay stream exceeds u32"))?;
        let mut new = original.to_vec();
        slot.write(&mut new, data);
        word.extend_from_slice(&new);
        destination[entry_offset + 2..entry_offset + 18]
            .copy_from_slice(litchi_odraw::image::write::digest(data).as_bytes());
        destination[entry_offset + 28..entry_offset + 32]
            .copy_from_slice(&new_offset.to_le_bytes());
    } else {
        let Some(slot) = BitmapSlot::of(block, owner, data, shared_store)? else {
            return Ok(None);
        };
        if owner[slot.payload.clone()] == *data {
            return Ok(Some(false));
        }
        slot.write(destination, data);
    }
    Ok(Some(true))
}

/// `flt` values of fields whose result shows an object's cached preview
/// ([MS-DOC] 2.9.90): `LINK` and `EMBED`.
const OBJECT_FIELD_TYPES: [u8; 2] = [0x38, 0x3A];

impl RevisionEditor {
    /// Whether the main-story picture character at `cp` is the cached preview
    /// of an embedded or linked object: its run is marked as an object, or it
    /// lies in the result of an enclosing `EMBED` or `LINK` field. Replacing
    /// the preview would leave the object itself unchanged.
    pub(crate) fn is_object_preview(&self, cp: u32) -> Result<bool> {
        if cp >= self.main_ccp {
            return Ok(false);
        }
        if self.picture_character_is_object(cp)? {
            return Ok(true);
        }
        // (flt, separator seen) of each field open before `cp`.
        let mut open: Vec<(u8, bool)> = Vec::new();
        for (at, [kind, flt]) in self.main_field_markers() {
            if at >= cp {
                break;
            }
            match kind & 0x1F {
                0x13 => open.push((flt, false)),
                0x14 => {
                    if let Some(top) = open.last_mut() {
                        top.1 = true;
                    }
                },
                0x15 => {
                    open.pop();
                },
                _ => {},
            }
        }
        Ok(open
            .iter()
            .any(|&(flt, result)| result && OBJECT_FIELD_TYPES.contains(&flt)))
    }

    pub(crate) fn replace_bitmap(
        &mut self,
        cp: u32,
        shape: Option<u32>,
        data: &[u8],
    ) -> Result<Option<bool>> {
        let end = cp
            .checked_add(1)
            .ok_or_else(|| corrupted("picture CP overflows"))?;
        if end > self.main_ccp {
            return Ok(None);
        }
        let marker = self.decode_text_range(cp, end)?;
        if self.is_object_preview(cp)? {
            return Ok(None);
        }
        let mut candidate = self.clone();
        if let Some(id) = shape {
            if marker != "\x08" {
                return Ok(None);
            }
            let (offset, len) = fib_pair(&self.word, 40)?;
            let anchors =
                crate::parts::spa::parse_plcf_spa(slice(&self.table, offset, len, "PlcfSpaMom")?)?;
            if !anchors.iter().any(|a| a.cp == cp && a.spa.shape_id == id) {
                return Ok(None);
            }
            let (offset, len) = fib_pair(&self.word, crate::shape::FIB_INDEX_DGG_INFO)?;
            let drawing = slice(&self.table, offset, len, "DggInfo")?;
            let main = main_drawing(drawing)?;
            let Some(selected) = main.shapes.iter().find(|s| s.id() == id) else {
                return Ok(None);
            };
            let pib = Id::new(picture_pib(selected)?).map_err(|e| corrupted(e.to_string()))?;
            let (group, _) = Record::parse(drawing, 0, Default::default())
                .map_err(|e| corrupted(e.to_string()))?;
            let Some(store) =
                litchi_odraw::image::store(&drawing[..group.data().len() + 8], Default::default())
                    .map_err(|e| corrupted(e.to_string()))?
            else {
                return Ok(None);
            };
            let Some(block) = store.get(pib).map_err(|e| corrupted(e.to_string()))? else {
                return Ok(None);
            };
            let changed = replace_block(
                block,
                &self.table,
                &mut candidate.table,
                &self.word,
                &mut candidate.word,
                data,
                true,
            )?;
            if changed != Some(true) {
                return Ok(changed);
            }
        } else {
            if marker != "\x01" {
                return Ok(None);
            }
            let offset = self.picture_location_at_cp(cp)? as usize;
            let stream = self.data();
            let Some(fields) = crate::image::PictureFields::try_parse(stream, offset) else {
                return Ok(None);
            };
            if !matches!(fields.mm, 0x64 | 0x66) {
                return Ok(None);
            }
            let size =
                usize::try_from(fields.lcb).map_err(|_| corrupted("negative PICF length"))?;
            let block = stream
                .get(offset..)
                .and_then(|s| s.get(..size))
                .ok_or_else(|| corrupted("PICF exceeds Data"))?;
            let mut pos = usize::try_from(fields.cb_header)
                .map_err(|_| corrupted("negative PICF header length"))?;
            if fields.mm == 0x66 {
                pos += 1 + usize::from(
                    *block
                        .get(pos)
                        .ok_or_else(|| corrupted("missing PICF name"))?,
                );
            }
            let (sp, consumed) = Record::parse(block, pos, Default::default())
                .map_err(|e| corrupted(e.to_string()))?;
            if sp.kind() != RecordKind::SpContainer {
                return Ok(None);
            }
            let (record, used) = Record::parse(block, pos + consumed, Default::default())
                .map_err(|e| corrupted(e.to_string()))?;
            if pos + consumed + used != block.len() {
                return Ok(None);
            }
            let picture = if record.raw_kind() == 0xf007 {
                Block::Entry(
                    Entry::parse(record, Default::default())
                        .map_err(|e| corrupted(e.to_string()))?,
                )
            } else {
                Block::Blip(
                    Blip::from_record(record, Default::default())
                        .map_err(|e| corrupted(e.to_string()))?,
                )
            };
            let mut new = block.to_vec();
            let changed = replace_block(
                picture,
                block,
                &mut new,
                &self.word,
                &mut candidate.word,
                data,
                false,
            )?;
            if changed != Some(true) {
                return Ok(changed);
            }
            let pos = u32::try_from(candidate.data().len())
                .map_err(|_| corrupted("picture Data offset exceeds u32"))?;
            candidate.data_mut().extend_from_slice(&new);
            let mut sprm = SPRM_C_PIC_LOCATION.to_le_bytes().to_vec();
            sprm.extend_from_slice(&pos.to_le_bytes());
            candidate.set_character_sprms(cp, end, &[SPRM_C_PIC_LOCATION], &sprm)?;
        }
        candidate.patch_sizes()?;
        candidate.commit()?;
        *self = candidate;
        Ok(Some(true))
    }
}
