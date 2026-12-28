//! Reopen for each transaction to exercise independent part and relationship maps.
use litchi_pptx::{
    Package,
    opened::{Limits, Patch},
};

#[test]
fn new_master_reuses_a_stable_theme() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/shape-soft-edges.pptx");
    let mut expected = None;
    for _ in 0..12 {
        let package = Package::from_bytes(bytes).unwrap();
        let snapshot = package.opened_presentation().unwrap();
        let mut edit = snapshot.edit();
        let master = edit.add_slide_master().unwrap();
        let commit = edit.commit().unwrap();
        let part = commit
            .package()
            .opc()
            .unwrap()
            .get_part(&master.part_name)
            .unwrap();
        assert_eq!(
            part.rels().get("rId1").unwrap().target_ref(),
            "../theme/theme1.xml"
        );
        let saved = commit.package().to_bytes().unwrap();
        let patch = commit.patch().to_bytes().unwrap();
        if let Some((previous, stored)) = &expected {
            assert!(previous == &saved);
            assert!(stored == &patch);
        }
        expected = Some((saved, patch));
    }
}

#[test]
fn slide_copy_reports_the_same_invalid_relationship() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/smartart-linear-rule-vert.pptx");
    let mut previous = None;
    for _ in 0..24 {
        let package = Package::from_bytes(bytes).unwrap();
        let snapshot = package.opened_presentation().unwrap();
        let error = snapshot.plan_slide_copy(0, 1).unwrap_err().to_string();
        if let Some(previous) = previous.replace(error.clone()) {
            assert_eq!(error, previous);
        }
    }
}

#[test]
fn inverse_restores_unused_smartart_declarations() {
    // The producer declared three diagram drawings absent from the ZIP.
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/smartart-autoTxRot.pptx");
    let source = Package::from_reader(bytes.as_slice()).unwrap();
    assert!(source.to_bytes().unwrap() == bytes.as_slice());
    for package in [source, Package::from_bytes(bytes).unwrap()] {
        check_undo(&package);
    }
}

fn check_undo(package: &Package) {
    let before = package.to_bytes().unwrap();
    let snapshot = package.opened_presentation().unwrap();
    for remove in [false, true] {
        let mut edit = snapshot.edit();
        if remove {
            edit.remove_slide(0).unwrap();
        } else {
            edit.add_slide_master().unwrap();
        }
        let commit = edit.commit().unwrap();
        let stored = commit.patch().to_bytes().unwrap();
        let patch = Patch::from_bytes(&stored, Limits::default()).unwrap();
        let replay = package.apply(&patch).unwrap();
        assert!(replay.package().to_bytes().unwrap() == commit.package().to_bytes().unwrap());
        let undo = replay.package().apply(&patch.inverse()).unwrap();
        assert!(undo.package().to_bytes().unwrap() == before);
    }
}

#[test]
fn durable_inverse_preserves_unused_overrides_on_reopen() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/smartart-autoTxRot.pptx");
    let source = Package::from_reader(bytes.as_slice()).unwrap();
    let snapshot = source.opened_presentation().unwrap();
    let mut edit = snapshot.edit();
    edit.remove_slide(0).unwrap();
    let committed = edit.commit().unwrap();
    let saved = committed.package().to_bytes().unwrap();
    let patch =
        Patch::from_bytes(&committed.patch().to_bytes().unwrap(), Limits::default()).unwrap();
    let manifest = source.opc().unwrap().content_types_source_bytes().unwrap();
    for package in [
        Package::from_reader(saved.as_slice()).unwrap(),
        Package::from_bytes(&saved).unwrap(),
    ] {
        let undo = package.apply(&patch.inverse()).unwrap();
        let restored = undo.package().to_bytes().unwrap();
        let reopened = Package::from_reader(restored.as_slice()).unwrap();
        assert!(
            reopened
                .opc()
                .unwrap()
                .content_types_source_bytes()
                .unwrap()
                == manifest
        );
        reopened.apply(&patch).unwrap();
    }
    Package::from_bytes(bytes).unwrap().apply(&patch).unwrap();
}
