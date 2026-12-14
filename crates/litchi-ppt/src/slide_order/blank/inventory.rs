//! Cross-check the drawing group against all objects referenced by the
//! current DocumentContainer. Unused clusters can survive a slide deletion,
//! so they still reserve IDs even if no current page owns them.
use std::collections::{BTreeMap, BTreeSet};

use super::{
    Allocation, CLUSTER_SIZE, DrawingGroup, MAX_DRAWING_ID, MAX_SPID, drawing_group,
    inserted_drawing, register_inserted_drawings,
};
use crate::RecordType as T;
use crate::slide_order::{Error, PackageError, Refusal, Result, Snapshot, read_payload_u32};

pub(super) fn conflict() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "drawing",
        reason: "the live PowerPoint drawings and shape identifier clusters do not have unique, consistent owners",
    })
}

struct Inventory {
    group: DrawingGroup,
    drawings: BTreeSet<u32>,
    shapes: BTreeSet<u32>,
    persists: BTreeSet<u32>,
    remaining: usize,
}

impl Inventory {
    fn new(group: DrawingGroup, remaining: usize) -> Result<Self> {
        if group.spid_max > MAX_SPID
            || group
                .clusters
                .iter()
                .any(|&(id, used)| id > MAX_DRAWING_ID || used > CLUSTER_SIZE)
            || group.next_cluster() > MAX_SPID / CLUSTER_SIZE + 1
        {
            return Err(conflict());
        }
        Ok(Self {
            group,
            drawings: BTreeSet::new(),
            shapes: BTreeSet::new(),
            persists: BTreeSet::new(),
            remaining,
        })
    }

    fn claim(&mut self, persist: u32, record: &[u8], expected: &[T]) -> Result<()> {
        if persist == 0
            || !self.persists.insert(persist)
            || !expected.contains(&T::from(crate::record_wire::record_type(record)?))
        {
            return Err(conflict());
        }
        let drawing = inserted_drawing(record)?.ok_or_else(conflict)?;
        let id = drawing.drawing_id;
        if id == 0
            || id > MAX_DRAWING_ID
            || !self.drawings.insert(id)
            || drawing.shape_ids.is_empty()
        {
            return Err(conflict());
        }
        self.remaining = self
            .remaining
            .checked_sub(drawing.shape_ids.len())
            .ok_or_else(|| {
                PackageError::ResourceLimit("PPT drawing inventory exceeds the record limit".into())
            })?;
        for shape in drawing.shape_ids {
            // [MS-ODRAW] 2.2.46: cluster one starts at shape 1024.
            let slot = (shape / CLUSTER_SIZE).checked_sub(1).ok_or_else(conflict)?;
            let &(owner, used) = self
                .group
                .clusters
                .get(slot as usize)
                .ok_or_else(conflict)?;
            if owner != id
                || shape % CLUSTER_SIZE >= used
                || shape > self.group.spid_max
                || !self.shapes.insert(shape)
            {
                return Err(conflict());
            }
        }
        Ok(())
    }

    fn read(snapshot: &Snapshot, staged: &BTreeMap<u32, Vec<u8>>) -> Result<Self> {
        let doc = &snapshot.document;
        super::super::order::document(doc.bytes())?;
        let group = if staged.is_empty() {
            drawing_group(doc.bytes())?
        } else {
            drawing_group(&register_inserted_drawings(doc.bytes(), staged)?)?
        };
        let mut found = Self::new(group, snapshot.limits.max_events())?;
        let editor = crate::embedded::object::Editor::open_records_arc_with_limit(
            snapshot.shared_bytes(),
            snapshot.limits.max_package_bytes,
            snapshot.limits,
        )?;
        // Resolve live owners through the newest persist entries. Scanning
        // stream order would also include superseded revisions.
        let mut visit = |persist: u32, expected: &[T]| {
            let record = editor.source_record(persist).map_err(|_| conflict())?;
            found.claim(persist, record, expected)
        };
        let children = &doc.record().children;
        let atom = children
            .get(doc.structure().document_atom_child_index())
            .ok_or_else(conflict)?;
        for (offset, kind) in [(24, T::Notes), (28, T::Handout)] {
            let persist = read_payload_u32(&atom.data, offset)?;
            if persist != 0 {
                visit(persist, &[kind])?;
            }
        }
        for master in doc.masters() {
            // Title masters use SlideContainer, unlike main masters.
            visit(master.persist_id(), &[T::MainMaster, T::Slide])?;
        }
        for slide in doc.slides() {
            visit(slide.persist_id(), &[T::Slide])?;
        }
        if let Some(index) = doc.structure().notes_list_child_index() {
            for entry in &children.get(index).ok_or_else(conflict)?.children {
                if entry.record_type != T::SlidePersistAtom || entry.data.len() != 20 {
                    return Err(conflict());
                }
                visit(read_payload_u32(&entry.data, 0)?, &[T::Notes])?;
            }
        }
        for (&persist, record) in staged {
            found.claim(persist, record, &[T::Slide])?;
        }
        Ok(found)
    }

    fn next(&self) -> Result<Allocation> {
        let drawing_id = self
            .group
            .clusters
            .iter()
            .map(|&(id, _)| id)
            .chain(self.drawings.iter().copied())
            .max()
            .unwrap_or(0)
            .checked_add(1)
            .filter(|&next| next <= MAX_DRAWING_ID)
            .ok_or_else(|| {
                PackageError::ResourceLimit("PPT drawing identifiers are exhausted".into())
            })?;
        let spid_base = self
            .group
            .first_unused_cluster()
            .checked_mul(CLUSTER_SIZE)
            .filter(|base| base.saturating_add(CLUSTER_SIZE) <= MAX_SPID)
            .ok_or_else(|| {
                PackageError::ResourceLimit("PPT shape-identifier clusters are exhausted".into())
            })?;
        if self.group.spid_max > spid_base || self.shapes.last().is_some_and(|&id| id >= spid_base)
        {
            return Err(conflict());
        }
        Ok(Allocation {
            drawing_id,
            spid_base,
        })
    }
}

pub(in crate::slide_order) fn allocate(
    snapshot: &Snapshot,
    staged: &BTreeMap<u32, Vec<u8>>,
) -> Result<Allocation> {
    Inventory::read(snapshot, staged)?.next()
}

pub(in crate::slide_order) fn validate(snapshot: &Snapshot) -> Result<()> {
    Inventory::read(snapshot, &BTreeMap::new()).map(drop)
}

#[cfg(test)]
pub(super) fn allocate_fixture(
    document: &[u8],
    staged: &BTreeMap<u32, Vec<u8>>,
) -> Result<Allocation> {
    let group = drawing_group(&register_inserted_drawings(document, staged)?)?;
    let mut found = Inventory::new(group, usize::MAX)?;
    for (&id, record) in staged {
        found.claim(id, record, &[T::Slide])?;
    }
    found.next()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::slide_order::blank::{DGG_CONTAINER, FDGG, PP_DRAWING_GROUP, replace_nested};

    fn snapshot(input: &[u8]) -> Snapshot {
        Snapshot::from_bytes(input.to_vec()).unwrap()
    }

    // Retain the page and its shapes in the live persist directory while
    // dropping that drawing's cluster ownership in the newest document.
    fn omit_owner(source: &Snapshot, did: u32) -> Snapshot {
        let doc = source.document.bytes();
        let mut group = drawing_group(doc).unwrap();
        let mut present = false;
        for (owner, _) in &mut group.clusters {
            if *owner == did {
                *owner = 0;
                present = true;
            }
        }
        assert!(present);
        let updated = replace_nested(
            doc,
            &[PP_DRAWING_GROUP, DGG_CONTAINER, FDGG],
            &group.encode().unwrap(),
        )
        .unwrap();
        let mut editor = crate::embedded::object::Editor::open_records_arc_with_limit(
            source.shared_bytes(),
            source.limits.max_package_bytes,
            source.limits,
        )
        .unwrap();
        editor
            .replace_persisted_record(source.document_persist_id, updated)
            .unwrap();
        Snapshot::from_bytes(editor.finish().unwrap()).unwrap()
    }

    #[test]
    fn allocation_checks_both_master_kinds_and_print_masters() {
        let source = snapshot(include_bytes!(
            "../../../../../test-data/govdocs1/ppt/213579.ppt"
        ));
        validate(&source).unwrap();
        // Main master, title master, notes master, handout, presentation slide.
        for did in [1, 3, 4, 5, 2] {
            let broken = omit_owner(&source, did);
            assert!(
                matches!(allocate(&broken, &BTreeMap::new()), Err(Error::Refused(_))),
                "drawing {did}"
            );
        }
    }

    #[test]
    fn a_notes_page_also_reserves_its_drawing() {
        let source = snapshot(include_bytes!(
            "../../../../../test-data/ole/ppt/SampleShow.ppt"
        ));
        validate(&source).unwrap();
        for did in [4, 6] {
            let broken = omit_owner(&source, did);
            assert!(matches!(validate(&broken), Err(Error::Refused(_))));
        }
    }

    #[test]
    fn repeated_or_unregistered_shape_and_drawing_identifiers_are_ambiguous() {
        let group = DrawingGroup {
            spid_max: 4097,
            csp_saved: 4,
            cdg_saved: 2,
            clusters: vec![(1, 2), (2, 2), (1, 2)],
        };
        let mut inventory = Inventory::new(group, 100).unwrap();
        let slide = |drawing_id, spid_base| {
            super::super::slide_record(
                0x8000_0000,
                None,
                Allocation {
                    drawing_id,
                    spid_base,
                },
            )
            .unwrap()
        };
        let mut short = inventory.group.clone();
        short.clusters[0].1 = 1;
        // The background is the second shape. Its slot cannot still be free.
        assert!(matches!(
            Inventory::new(short.clone(), 100)
                .unwrap()
                .claim(1, &slide(1, 1024), &[T::Slide]),
            Err(Error::Refused(_))
        ));
        short.clusters[0].1 = CLUSTER_SIZE + 1;
        assert!(matches!(Inventory::new(short, 100), Err(Error::Refused(_))));
        inventory.claim(1, &slide(1, 1024), &[T::Slide]).unwrap();
        assert!(matches!(
            inventory.claim(2, &slide(1, 3072), &[T::Slide]),
            Err(Error::Refused(_))
        ));
        assert!(matches!(
            inventory.claim(3, &slide(2, 1024), &[T::Slide]),
            Err(Error::Refused(_))
        ));
        assert!(matches!(
            inventory.claim(4, &slide(3, 4096), &[T::Slide]),
            Err(Error::Refused(_))
        ));
    }
}
