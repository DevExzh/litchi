//! Retire a sheet's OfficeArt drawings, including embedded chart drawings.
//! Cluster positions encode shape IDs. Free slots must stay in place.

use super::drawing::{Group, header};
use super::stream::{BOF, CONTINUE, EOF, Globals, MSO_DRAWING, OBJ, splice, u16_at, u32_at};
use crate::{Error, Result};
use litchi_core::edit::RefusalKind;
use litchi_odraw::write::record_type::{DG, DG_CONTAINER};
use std::collections::BTreeSet;

fn unsupported() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "remove sheet",
        "the sheet has embedded objects or drawing resources that cannot be detached safely. Remove it in Excel",
    )
}

pub(crate) fn detach_drawings(output: &mut Vec<u8>, removed: &[u8]) -> Result<()> {
    let globals = Globals::parse(output)?;
    let mut group = Group::parse(output, &globals)?.ok_or_else(unsupported)?;
    group.check()?;
    let info = group.fdgg()?;
    let mut references = group
        .store()?
        .map(|(_, entries)| vec![0; entries.len() + 1]);
    let mut drawings = BTreeSet::new();
    let mut shapes = 0_u32;
    // An embedded chart can start its own drawing between two shapes.
    let mut stack: Vec<(usize, Vec<u8>)> = Vec::new();
    let mut continuation = false;
    for item in litchi_biff::Records::new(removed, litchi_biff::Limits::default())? {
        let record = item?;
        let p = record.payload();
        let kind = record.kind().get();
        let fragment = kind == MSO_DRAWING || (kind == CONTINUE && continuation);
        continuation = fragment;
        if references.is_some() && fragment {
            let (_, bytes) = stack.last_mut().ok_or_else(unsupported)?;
            bytes.extend_from_slice(p);
        }
        match kind {
            BOF => stack.push((0, Vec::new())),
            EOF => {
                let Some((0, bytes)) = stack.pop() else {
                    return Err(unsupported());
                };
                if let Some(refs) = &mut references {
                    litchi_odraw::image::count_references(&bytes, refs)
                        .map_err(|_| unsupported())?;
                }
                if stack.is_empty() {
                    break;
                }
            },
            OBJ => {
                use crate::ole_object::ObjSubrecord;
                // Pictures can own an OLE storage or a control stream.
                if u16_at(p, 0) != 0x15
                    || p.len() < 22
                    || (u16_at(p, 4) == 8
                        && crate::ole_object::parse_subrecords(p)
                            .map_err(|_| unsupported())?
                            .iter()
                            .any(|part| matches!(part, ObjSubrecord::PictureFormula(_))))
                {
                    return Err(unsupported());
                }
            },
            MSO_DRAWING if matches!(stack.last(), Some((0, _))) => {
                let container = header(p, 0)?;
                let dg = header(p, 8)?;
                if container.kind != DG_CONTAINER
                    || dg.kind != DG
                    || dg.length != 8
                    || p.len() < 24
                    || !drawings.insert(u32::from(dg.instance))
                {
                    return Err(unsupported());
                }
                shapes = shapes.checked_add(u32_at(p, 16)).ok_or_else(unsupported)?;
                stack.last_mut().ok_or_else(unsupported)?.0 = (8 + container.length)
                    .checked_sub(p.len())
                    .ok_or_else(unsupported)?;
            },
            _ if fragment => {
                let (remaining, _) = stack.last_mut().ok_or_else(unsupported)?;
                *remaining = remaining.checked_sub(p.len()).ok_or_else(unsupported)?;
            },
            _ => {},
        }
    }
    if !stack.is_empty() || drawings.is_empty() {
        return Err(unsupported());
    }
    let count = info
        .drawings_saved
        .checked_sub(drawings.len() as u32)
        .ok_or_else(unsupported)?;
    let shapes = info
        .shapes_saved
        .checked_sub(shapes)
        .ok_or_else(unsupported)?;
    let start = globals.records[group.first].start;
    let end = globals.records[group.end - 1].end;
    if (count == 0) != (shapes == 0) {
        return Err(unsupported());
    }
    if count == 0 {
        return splice(output, start, end, &[]);
    }
    if references.is_some_and(|counts| counts.into_iter().any(|count| count != 0)) {
        return Err(unsupported());
    }
    group.bytes[24..28].copy_from_slice(&shapes.to_le_bytes());
    group.bytes[28..32].copy_from_slice(&count.to_le_bytes());
    // Excel leaves the allocation count in a vacated cluster and
    // clears its drawing ID. Moving a cluster would change its shape IDs.
    for (index, cluster) in info.clusters.iter().enumerate() {
        if drawings.contains(&cluster.drawing) {
            let at = 32 + 8 * index;
            group.bytes[at..at + 4].fill(0);
        }
    }
    splice(output, start, end, &group.encode()?)
}
