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

/// New blank slides and transfers can coexist with older inconsistencies.
/// A duplicate, notes insertion or table resize still requires a consistent
/// source drawing directory.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Check<'a> {
    All,
    Inserting,
    Published,
    /// Reserve every other live page's IDs before checking these slides,
    /// each given by its persist ID and its drawing ID.
    Shapes(&'a [(u32, u32)]),
}

fn cluster_conflict() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "drawing",
        reason: "the slide's drawing does not own the range of shape IDs it uses",
    })
}

struct Inventory {
    group: DrawingGroup,
    drawings: BTreeSet<u32>,
    shapes: BTreeSet<u32>,
    // Registered drawing IDs whose ranges contain another drawing's shapes.
    foreign: BTreeSet<u32>,
    persists: BTreeSet<u32>,
    remaining: usize,
}

impl Inventory {
    fn new(group: DrawingGroup, remaining: usize, check: Check<'_>) -> Result<Self> {
        if check == Check::All
            && (group.spid_max > MAX_SPID
                || group
                    .clusters
                    .iter()
                    .any(|&(id, used)| id > MAX_DRAWING_ID || used > CLUSTER_SIZE)
                || group.next_cluster() > MAX_SPID / CLUSTER_SIZE + 1)
        {
            return Err(conflict());
        }
        Ok(Self {
            group,
            drawings: BTreeSet::new(),
            shapes: BTreeSet::new(),
            foreign: BTreeSet::new(),
            persists: BTreeSet::new(),
            remaining,
        })
    }

    fn page(&mut self, persist: u32, record: &[u8], expected: &[T], validate: bool) -> Result<()> {
        if !expected.contains(&T::from(crate::record_wire::record_type(record)?)) {
            return Err(conflict());
        }
        if !self.persists.insert(persist) {
            return if validate { Err(conflict()) } else { Ok(()) };
        }
        let drawing = inserted_drawing(record)?.ok_or_else(conflict)?;
        let id = drawing.drawing_id;
        let unused = self.drawings.insert(id);
        if validate
            && (persist == 0
                || id == 0
                || id > MAX_DRAWING_ID
                || !unused
                || drawing.shape_ids.is_empty())
        {
            return Err(conflict());
        }
        if validate && self.foreign.contains(&id) {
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
            let cluster = (shape / CLUSTER_SIZE)
                .checked_sub(1)
                .and_then(|slot| self.group.clusters.get(slot as usize));
            let unused = self.shapes.insert(shape);
            if validate {
                let &(owner, used) = cluster.ok_or_else(cluster_conflict)?;
                if owner != id {
                    return Err(cluster_conflict());
                }
                if !unused
                    || used > CLUSTER_SIZE
                    || shape % CLUSTER_SIZE >= used
                    || shape > self.group.spid_max
                {
                    return Err(conflict());
                }
            } else if let Some(&(owner, _)) = cluster
                && owner != id
            {
                self.foreign.insert(owner);
            }
        }
        Ok(())
    }

    fn claim(&mut self, persist: u32, record: &[u8], expected: &[T]) -> Result<()> {
        self.page(persist, record, expected, true)
    }

    fn read(
        snapshot: &Snapshot,
        staged: &BTreeMap<u32, Vec<u8>>,
        check: Check<'_>,
    ) -> Result<Self> {
        let doc = &snapshot.document;
        let group = if staged.is_empty() || check == Check::Published {
            drawing_group(doc.bytes())?
        } else {
            drawing_group(&register_inserted_drawings(doc.bytes(), staged)?)?
        };
        let mut found = Self::new(group, snapshot.limits.max_events(), check)?;
        let editor = crate::embedded::object::Editor::open_records_arc_with_limit(
            snapshot.shared_bytes(),
            snapshot.limits.max_package_bytes,
            snapshot.limits,
        )?;
        // Resolve live owners through the newest persist entries. Scanning
        // stream order would also include superseded revisions.
        let mut live = None;
        let mut visit = |persist: u32, expected: &[T]| {
            let record = match editor.source_record(persist) {
                Ok(record) => record,
                Err(_) if check != Check::All && expected == [T::Notes] => {
                    // A dangling entry has no drawing to reserve, but its
                    // persist ID must never become a newly inserted slide.
                    let ids = live.get_or_insert_with(|| {
                        editor.persist_ids().into_iter().collect::<BTreeSet<_>>()
                    });
                    if ids.contains(&persist) {
                        return Err(conflict());
                    }
                    found.persists.insert(persist);
                    return Ok(());
                },
                Err(_) => return Err(conflict()),
            };
            found.page(persist, record, expected, check == Check::All)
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
        // Reserve old IDs first, even for insertion at the start. Check
        // every new slide against them and against earlier insertions.
        let mut published = BTreeSet::new();
        for slide in doc.slides() {
            let id = slide.persist_id();
            if (check == Check::Published && staged.contains_key(&id))
                || matches!(check, Check::Shapes(slides) if slides.iter().any(|s| s.0 == id))
            {
                if !published.insert(id) {
                    return Err(conflict());
                }
            } else {
                visit(id, &[T::Slide])?;
            }
        }
        if check == Check::Published && published.len() != staged.len() {
            return Err(conflict());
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
            let page = if check == Check::Published {
                editor.source_record(persist).map_err(|_| conflict())?
            } else {
                record
            };
            found.claim(persist, page, &[T::Slide])?;
        }
        let slides = match check {
            Check::Shapes(slides) => slides,
            _ => &[],
        };
        for &(persist, drawing) in slides {
            if !published.contains(&persist) || found.drawings.contains(&drawing) {
                return Err(shape_error(
                    "the selected slide has no unique drawing ID. Convert to PPTX before adding a shape",
                ));
            }
            if found.foreign.contains(&drawing) {
                return Err(shape_error(
                    "another drawing uses the selected slide's shape ID range. Convert to PPTX before adding a shape",
                ));
            }
            let page = editor.source_record(persist).map_err(|_| conflict())?;
            found.claim(persist, page, &[T::Slide]).map_err(|error| match error {
                Error::Refused(_) => shape_error("the selected slide's shape IDs are duplicated or outside its registered range. Convert to PPTX before adding a shape"),
                other => other,
            })?;
        }
        Ok(found)
    }

    fn next(&self) -> Result<Allocation> {
        let drawing_id = self
            .group
            .clusters
            .iter()
            .map(|&(id, _)| id)
            .max()
            .unwrap_or(0)
            .checked_add(1)
            .filter(|&next| next <= MAX_DRAWING_ID)
            .ok_or_else(|| {
                PackageError::ResourceLimit("PPT drawing identifiers are exhausted".into())
            })?;
        let spid_base = self
            .group
            .next_cluster()
            .checked_mul(CLUSTER_SIZE)
            .filter(|base| base.saturating_add(CLUSTER_SIZE) <= MAX_SPID)
            .ok_or_else(|| {
                PackageError::ResourceLimit("PPT shape-identifier clusters are exhausted".into())
            })?;
        // Preserve the writer's next registered drawing and cluster.
        // Never skip over a collision to manufacture a different output.
        if self.drawings.contains(&drawing_id)
            || self.foreign.contains(&drawing_id)
            || self
                .shapes
                .range(spid_base..spid_base + CLUSTER_SIZE)
                .next()
                .is_some()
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
    Inventory::read(snapshot, staged, Check::All)?.next()
}

pub(in crate::slide_order) fn validate(snapshot: &Snapshot) -> Result<()> {
    Inventory::read(snapshot, &BTreeMap::new(), Check::All).map(drop)
}

fn shape_error(reason: &'static str) -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "drawing",
        reason,
    })
}

pub(in crate::slide_order) fn validate_shape(
    snapshot: &Snapshot,
    persist: u32,
    drawing: u32,
) -> Result<()> {
    validate_shapes(snapshot, &[(persist, drawing)])
}

/// Check the drawings of several slides, given by persist and drawing ID.
pub(in crate::slide_order) fn validate_shapes(
    snapshot: &Snapshot,
    slides: &[(u32, u32)],
) -> Result<()> {
    Inventory::read(snapshot, &BTreeMap::new(), Check::Shapes(slides)).map(drop)
}

/// Identifiers for consecutive new slides, after one look at the drawings
/// that exist.
pub(in crate::slide_order) struct Allocator(Inventory);

impl Allocator {
    pub(in crate::slide_order) fn new(
        snapshot: &Snapshot,
        staged: &BTreeMap<u32, Vec<u8>>,
    ) -> Result<Self> {
        Inventory::read(snapshot, staged, Check::Inserting).map(Self)
    }

    pub(in crate::slide_order) fn next(&mut self) -> Result<Allocation> {
        let next = self.0.next()?;
        // Only the owner of the cluster matters for the next one.
        self.0.group.clusters.push((next.drawing_id, 0));
        Ok(next)
    }
}

pub(in crate::slide_order) fn validate_insertions(
    snapshot: &Snapshot,
    inserted: &BTreeMap<u32, Vec<u8>>,
) -> Result<()> {
    Inventory::read(snapshot, inserted, Check::Published).map(drop)
}

#[cfg(test)]
pub(super) fn allocate_fixture(
    document: &[u8],
    staged: &BTreeMap<u32, Vec<u8>>,
) -> Result<Allocation> {
    let group = drawing_group(&register_inserted_drawings(document, staged)?)?;
    let mut found = Inventory::new(group, usize::MAX, Check::All)?;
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
    fn a_free_cluster_is_usable_even_when_an_old_owner_is_missing() {
        use crate::slide_order::Position;
        let source = snapshot(include_bytes!(
            "../../../../../test-data/govdocs1/ppt/213579.ppt"
        ));
        let broken = omit_owner(&source, 1);
        assert!(validate(&broken).is_err());
        let mut edit = broken.edit().unwrap();
        edit.insert_slide(Position::new(0)).unwrap();
        edit.insert_slide(Position::new(1)).unwrap();
        let commit = edit.commit().unwrap();
        assert_eq!(commit.snapshot().slide_count(), source.slide_count() + 2);
        let new = drawing_group(commit.snapshot().document.bytes()).unwrap();
        let old = drawing_group(broken.document.bytes()).unwrap();
        assert_eq!(&new.clusters[..old.clusters.len()], old.clusters);
        assert_eq!(new.clusters.len(), old.clusters.len() + 2);
    }

    #[test]
    fn even_a_non_overlapping_foreign_shape_reserves_the_appended_cluster() {
        let group = DrawingGroup {
            spid_max: 2059,
            csp_saved: 2,
            cdg_saved: 1,
            clusters: vec![(1, 2)],
        };
        let mut inventory = Inventory::new(group, 100, Check::Inserting).unwrap();
        let old = super::super::slide_record(
            0x8000_0000,
            None,
            Allocation {
                drawing_id: 1,
                spid_base: 2057,
            },
        )
        .unwrap();
        inventory.page(1, &old, &[T::Slide], false).unwrap();
        assert!(matches!(inventory.next(), Err(Error::Refused(_))));
    }

    #[test]
    fn repeated_or_unregistered_shape_and_drawing_identifiers_are_ambiguous() {
        let group = DrawingGroup {
            spid_max: 4097,
            csp_saved: 4,
            cdg_saved: 2,
            clusters: vec![(1, 2), (2, 2), (1, 2)],
        };
        let mut inventory = Inventory::new(group, 100, Check::All).unwrap();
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
            Inventory::new(short.clone(), 100, Check::All)
                .unwrap()
                .claim(1, &slide(1, 1024), &[T::Slide]),
            Err(Error::Refused(_))
        ));
        short.clusters[0].1 = CLUSTER_SIZE + 1;
        assert!(matches!(
            Inventory::new(short, 100, Check::All),
            Err(Error::Refused(_))
        ));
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
