//! Drawing allocation must stop at ambiguous live identifiers.
use litchi_ppt::{
    Package,
    package::edit::Error,
    slide_order::{self, Position, Refusal},
};

fn assert_atomic_refusal(source: &Package, from: usize, operation: &str) {
    let mut edit = source.edit().unwrap();
    let result = match operation {
        "dup" => edit.duplicate_slide(Position::new(from), Position::new(0)),
        "notes" => edit.add_notes_page(Position::new(from), "Speaker"),
        "blank" => edit.insert_slide(Position::new(0)),
        _ => unreachable!(),
    };
    assert!(
        matches!(
            result,
            Err(Error::Native(slide_order::Error::Refused(
                Refusal::UnsupportedElement {
                    element: "drawing",
                    ..
                }
            )))
        ),
        "{operation} {from}: {result:?}"
    );
    assert_eq!(edit.operation_count(), 0);
    let commit = edit.commit().unwrap();
    assert!(commit.patch().is_noop());
    assert!(source.to_bytes().unwrap() == commit.patch().after());
}

#[test]
fn inconsistent_master_and_slide_clusters_refuse_blank_insertion() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/slideshow/42520.ppt"
    ))
    .unwrap();
    assert_atomic_refusal(&source, 0, "blank");
}

#[test]
#[ignore = "requires the GovDocs1 decks in LITCHI_PPT_CORPUS"]
fn stale_drawing_directories_reject_all_three_insertions() {
    let directory = std::path::PathBuf::from(std::env::var_os("LITCHI_PPT_CORPUS").unwrap());
    // Source file, original zero-based slide for a copy or notes insertion.
    let cases: &[(&str, &[(&str, usize)])] = &[
        ("028570.ppt", &[("dup", 2)]),
        ("029718.ppt", &[("dup", 8), ("notes", 2)]),
        ("047707.ppt", &[("notes", 4)]),
        ("060029.ppt", &[("dup", 1), ("notes", 0)]),
        ("062964.ppt", &[("dup", 1), ("notes", 0)]),
        ("076282.ppt", &[("dup", 6), ("notes", 2)]),
        ("083434.ppt", &[("dup", 0)]),
        ("116032.ppt", &[("dup", 8), ("notes", 1)]),
        ("126079.ppt", &[("dup", 0)]),
        ("128329.ppt", &[("dup", 0), ("notes", 0)]),
        ("143764.ppt", &[("notes", 0)]),
        ("149795.ppt", &[("dup", 3), ("notes", 6)]),
        ("182539.ppt", &[("dup", 0)]),
        ("215080.ppt", &[("dup", 1), ("notes", 1)]),
        ("220749.ppt", &[("dup", 3), ("notes", 0)]),
        ("224431.ppt", &[("notes", 0)]),
        ("248672.ppt", &[("dup", 0), ("notes", 0)]),
        ("302089.ppt", &[("notes", 2)]),
        ("335027.ppt", &[("dup", 1)]),
        ("341173.ppt", &[("dup", 1), ("notes", 1)]),
        ("501070.ppt", &[("dup", 2)]),
        ("530037.ppt", &[("dup", 0)]),
        ("538743.ppt", &[("dup", 0)]),
        ("573123.ppt", &[("dup", 2)]),
        ("588443.ppt", &[("notes", 1)]),
        ("640680.ppt", &[("dup", 0), ("notes", 1)]),
        ("647034.ppt", &[("dup", 0), ("notes", 0)]),
        ("653791.ppt", &[("dup", 1)]),
        ("670677.ppt", &[("dup", 1), ("notes", 0)]),
        ("683179.ppt", &[("dup", 0), ("notes", 0)]),
        ("695664.ppt", &[("dup", 1), ("notes", 0)]),
        ("711627.ppt", &[("dup", 0)]),
        ("725231.ppt", &[("dup", 0), ("notes", 0)]),
        ("726282.ppt", &[("dup", 2), ("notes", 2)]),
        ("742370.ppt", &[("dup", 1), ("notes", 1)]),
        ("749353.ppt", &[("dup", 1), ("notes", 1)]),
        ("749359.ppt", &[("dup", 6)]),
        ("770352.ppt", &[("dup", 2), ("notes", 0)]),
        ("790905.ppt", &[("dup", 0)]),
        ("823874.ppt", &[("dup", 2), ("notes", 1)]),
        ("853456.ppt", &[("dup", 0), ("notes", 1)]),
        ("883677.ppt", &[("dup", 1), ("notes", 1)]),
        ("907140.ppt", &[("dup", 0), ("notes", 0)]),
    ];
    for (name, cases) in cases {
        let source = Package::from_bytes(&std::fs::read(directory.join(name)).unwrap()).unwrap();
        assert_atomic_refusal(&source, 0, "blank");
        for &(kind, position) in *cases {
            assert_atomic_refusal(&source, position, kind);
        }
    }
}

#[test]
#[ignore = "requires GovDocs1 presentations in LITCHI_PPT_CORPUS"]
fn new_slide_cannot_take_an_unresolved_notes_reference() {
    let directory = std::path::PathBuf::from(std::env::var_os("LITCHI_PPT_CORPUS").unwrap());
    for name in ["423164.ppt", "548081.ppt", "790744.ppt", "417369.ppt"] {
        let source = Package::from_bytes(&std::fs::read(directory.join(name)).unwrap()).unwrap();
        assert_atomic_refusal(&source, 0, "blank");
    }
}

#[test]
fn a_restored_slide_must_own_its_shape_id_range() {
    let source =
        Package::from_bytes(include_bytes!("../../../test-data/ole/ppt/text_shapes.ppt")).unwrap();
    let first = Position::new(0);
    let mut edit = source.edit().unwrap();
    edit.remove_slide(first).unwrap();
    let target = edit.commit().unwrap().into_package();
    let before = target.to_bytes().unwrap();
    let plan = target.plan_transfer_from(&source, first).unwrap();
    let mut edit = target.edit().unwrap();
    edit.insert_transfer(first, &plan).unwrap();
    let error = edit.commit().unwrap_err();
    assert!(
        error
            .to_string()
            .contains("does not own the range of shape IDs"),
        "{error}"
    );
    assert!(target.to_bytes().unwrap() == before);
}
