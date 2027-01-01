//! The PPT10 timing tree and build list refer to OfficeArt shape IDs.
//! Sound and time-node references have their own namespaces.
use super::{Error, Result, blank, problem, resources, wire};
use crate::{
    RecordType as T,
    slide_order::{objects, read_payload_u32, visit_raw_records_mut},
};
use std::collections::BTreeMap;

pub(super) const PATH: &[u16] = &[
    T::ProgTags as u16,
    T::ProgBinaryTag as u16,
    T::BinaryTagData as u16,
];

fn timing() -> Error {
    problem(
        "the animation has an unresolved shape or time record. Duplicate the slide in PowerPoint",
    )
}

#[derive(Default, Debug)]
pub(super) struct Extensions {
    pub timed: bool,
    pub comments: bool,
}

pub(super) fn check(page: &[u8]) -> Result<Extensions> {
    let Some(tags) = blank::find_nested(page, &PATH[..1]).map_err(|_| {
        problem("the slide has ambiguous program tags. Repair the slide in PowerPoint")
    })?
    else {
        return Ok(Extensions::default());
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
    let mut extensions = Extensions::default();
    for part in wire::children(data)? {
        match T::from(wire::record_type(part?)?) {
            T::GridSpacing10Atom | T::SlideTime10Atom | T::SlideFlags10Atom => {},
            T::BuildList | T::ExtTimeNode | T::HashCode10Atom => extensions.timed = true,
            T::Comment2000 if wire::record_type(page)? == T::Slide as u16 => {
                extensions.comments = true
            },
            _ => return Err(unknown()),
        }
    }
    Ok(extensions)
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn competing_program_tags_do_not_hide_unmapped_targets() {
        let tag = wire::container(T::ProgTags as u16, 0, &[]).unwrap();
        let slide = wire::container(T::Slide as u16, 0, &[tag.clone(), tag]).unwrap();
        let error = check(&slide).unwrap_err();
        assert!(error.to_string().contains("program tags"), "{error}");
    }

    #[test]
    fn nested_build_targets_move_but_sound_numbers_do_not() {
        let make = |shape: u32| {
            let mut children = Vec::new();
            for ty in [T::ParaBuild, T::ChartBuild, T::DiagramBuild] {
                let fields = [1, 0, shape, 1].map(u32::to_le_bytes).concat();
                let atom = wire::encode(T::BuildAtom as u16, 0, 0, &fields).unwrap();
                children.push(wire::container(ty as u16, 0, &[atom]).unwrap());
            }
            let mut records = wire::container(T::BuildList as u16, 0, &children).unwrap();
            for (kind, id) in [(1, shape), (2, 2049)] {
                let fields = [0, kind, id, u32::MAX, u32::MAX]
                    .map(u32::to_le_bytes)
                    .concat();
                let atom = wire::encode(T::VisualShapeAtom as u16, 0, 0, &fields).unwrap();
                records.extend(wire::container(T::ExtTimeNode as u16, 0, &[atom]).unwrap());
            }
            records
        };
        let mut data = make(2049);
        assert!(targets(&mut data, &BTreeMap::new(), 64).is_err());
        targets(&mut data, &BTreeMap::from([(2049, 4097)]), 64).unwrap();
        assert_eq!(data, make(4097));
    }
}
