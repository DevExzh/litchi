//! The PPT10 timing tree and build list refer to OfficeArt shape IDs.
//! Sound and time-node references have their own namespaces.
use super::{Error, Result, blank, problem, resources, wire};
use crate::{
    RecordType as T,
    slide_order::{objects, read_payload_u32, visit_raw_records_mut},
};
use std::collections::BTreeMap;

const PATH: &[u16] = &[
    T::ProgTags as u16,
    T::ProgBinaryTag as u16,
    T::BinaryTagData as u16,
];

fn timing() -> Error {
    problem(
        "the animation has an unresolved shape or time record. Duplicate the slide in PowerPoint",
    )
}

pub(super) fn check(page: &[u8]) -> Result<bool> {
    let Some(tags) = blank::find_nested(page, &PATH[..1])? else {
        return Ok(false);
    };
    let unknown =
        || problem("the slide has linked or unknown extension records. Duplicate it in PowerPoint");
    let mut children = wire::children(tags)?;
    let tag = children.next().transpose()?.ok_or_else(unknown)?;
    if children.next().is_some()
        || wire::record_type(tag)? != PATH[1]
        || objects::tag_version(wire::payload(tag)?) != Some(10)
    {
        return Err(unknown());
    }
    let data = blank::find_nested(tag, &PATH[2..])?.ok_or_else(unknown)?;
    let mut timed = false;
    for part in wire::children(data)? {
        match T::from(wire::record_type(part?)?) {
            T::GridSpacing10Atom | T::SlideTime10Atom | T::SlideFlags10Atom => {},
            T::BuildList | T::ExtTimeNode | T::HashCode10Atom => timed = true,
            T::Comment2000 => {
                return Err(problem(
                    "the slide has review comments. Duplicate it in PowerPoint",
                ));
            },
            _ => return Err(unknown()),
        }
    }
    Ok(timed)
}

pub(super) fn remap(page: &mut [u8], ids: &BTreeMap<u32, u32>) -> Result<()> {
    targets(resources::field(page, PATH)?, ids, 64)
}

fn targets(bytes: &mut [u8], ids: &BTreeMap<u32, u32>, depth: usize) -> Result<()> {
    if depth == 0 {
        return Err(timing());
    }
    visit_raw_records_mut(bytes, "animation", |version, _, ty, data| {
        match T::from(ty) {
            T::VisualShapeAtom if read_payload_u32(data, 4)? == 2 => {},
            T::VisualShapeAtom | T::BuildAtom => {
                let id = ids.get(&read_payload_u32(data, 8)?).ok_or_else(timing)?;
                data[8..12].copy_from_slice(&id.to_le_bytes());
            },
            _ if version == 15 => targets(data, ids, depth - 1)?,
            _ => {},
        }
        Ok(())
    })
}
