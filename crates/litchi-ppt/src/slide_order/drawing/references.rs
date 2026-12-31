//! OfficeArt property references in copied or transferred drawings.
use super::{PackageError, Result};
use std::collections::BTreeMap;

// Only cross-presentation transfers have a BLIP map. Local copies share
// the picture store and rebind the OLE pictureId with the ExObjRefAtom.
pub(in crate::slide_order) fn rewrite(
    instance: u16,
    payload: &mut [u8],
    pictures: Option<&BTreeMap<u32, u32>>,
    objects: &BTreeMap<u32, u32>,
    drawings: &BTreeMap<u32, u32>,
) -> Result<()> {
    let properties = payload
        .get_mut(..usize::from(instance) * 6)
        .ok_or_else(|| PackageError::Corrupted("OfficeArt property table is truncated".into()))?;
    for field in properties.as_chunks_mut::<6>().0 {
        let opid = u16::from_le_bytes([field[0], field[1]]);
        let mut id = u32::from_le_bytes([field[2], field[3], field[4], field[5]]);
        if id == 0 {
            continue;
        }
        if let Some(pictures) = pictures {
            if opid & 0x4000 != 0 {
                id = *pictures.get(&id).ok_or_else(|| {
                    PackageError::Corrupted(format!(
                        "OfficeArt property references unmapped BLIP {id}"
                    ))
                })?;
            }
        } else if opid == 0x010b
            && let Some(next) = objects.get(&id)
        {
            id = *next;
        }
        if opid & 0x3fff == 0x008a && id != 0 {
            id = *drawings.get(&id).ok_or_else(|| {
                PackageError::Corrupted(format!("OfficeArt hspNext references unmapped shape {id}"))
            })?;
        }
        field[2..].copy_from_slice(&id.to_le_bytes());
    }
    Ok(())
}
