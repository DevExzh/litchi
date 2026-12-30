//! OfficeArt property references in copied or transferred drawings.
use super::{PackageError, Result};
use std::collections::BTreeMap;

pub(in crate::slide_order) fn rewrite_linked_shape_references(
    instance: u16,
    payload: &mut [u8],
    drawings: &BTreeMap<u32, u32>,
) -> Result<()> {
    let property_bytes = usize::from(instance)
        .checked_mul(6)
        .ok_or_else(|| PackageError::Corrupted("OfficeArt property count overflow".into()))?;
    let properties = payload
        .get_mut(..property_bytes)
        .ok_or_else(|| PackageError::Corrupted("OfficeArt property table is truncated".into()))?;
    for property in properties.as_chunks_mut::<6>().0.iter_mut() {
        let opid = u16::from_le_bytes([property[0], property[1]]) & 0x3fff;
        if opid != 0x008a {
            continue;
        }
        let source_id = u32::from_le_bytes([property[2], property[3], property[4], property[5]]);
        if source_id == 0 {
            continue;
        }
        let target_id = drawings.get(&source_id).ok_or_else(|| {
            PackageError::Corrupted(format!(
                "OfficeArt hspNext references unmapped shape {source_id}"
            ))
        })?;
        property[2..6].copy_from_slice(&target_id.to_le_bytes());
    }
    Ok(())
}

pub(in crate::slide_order) fn rewrite_blip_references(
    instance: u16,
    payload: &mut [u8],
    pictures: &BTreeMap<u32, u32>,
) -> Result<()> {
    let property_bytes = usize::from(instance)
        .checked_mul(6)
        .ok_or_else(|| PackageError::Corrupted("OfficeArt property count overflow".into()))?;
    let properties = payload
        .get_mut(..property_bytes)
        .ok_or_else(|| PackageError::Corrupted("OfficeArt property table is truncated".into()))?;
    for property in properties.as_chunks_mut::<6>().0.iter_mut() {
        if u16::from_le_bytes([property[0], property[1]]) & 0x4000 == 0 {
            continue;
        }
        let source_id = u32::from_le_bytes([property[2], property[3], property[4], property[5]]);
        if source_id == 0 {
            continue;
        }
        let target_id = pictures.get(&source_id).ok_or_else(|| {
            PackageError::Corrupted(format!(
                "OfficeArt property references unmapped BLIP {source_id}"
            ))
        })?;
        property[2..6].copy_from_slice(&target_id.to_le_bytes());
    }
    Ok(())
}
