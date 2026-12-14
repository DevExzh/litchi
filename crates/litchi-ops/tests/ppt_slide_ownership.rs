//! Exercise disagreements between the layout, drawing and text owners.
#![cfg(feature = "ppt")]

use litchi_ops::{Code, OpenOptions, SourceMode, props::wire_entries};
use litchi_ppt::{Package, slide_order::Position};
use std::io::Cursor;

const MASTERS: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/slide_master.ppt");
const BASIC: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt");
const CENTER: &[u8] = include_bytes!("../../../test-data/govdocs1/ppt/213579.ppt");
const PATH: &str = "/slide[1]";
const TITLE: &str = "One title only";

/// Patches are offsets within the PowerPoint Document stream, independent
/// of the CFB sector layout. Check the original scalar before replacing it.
fn patched(input: &[u8], fields: &[(usize, u32, u32)]) -> Vec<u8> {
    let mut source =
        litchi_cfb::OleFile::open(Cursor::new(input), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in source.list_streams() {
        let names = path.iter().map(String::as_str).collect::<Vec<_>>();
        let mut bytes = source.open_stream(&names).unwrap();
        if names == ["PowerPoint Document"] {
            for &(at, old, new) in fields {
                assert_eq!(bytes[at..at + 4], old.to_le_bytes(), "offset {at}");
                bytes[at..at + 4].copy_from_slice(&new.to_le_bytes());
            }
        }
        writer.create_stream(&names, &bytes).unwrap();
    }
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

fn rejected(bytes: Vec<u8>) {
    let package = Package::from_bytes(&bytes).unwrap();
    let mut edit = package.edit().unwrap();
    let result = edit.set_slide_title(Position::new(0), TITLE);
    assert!(
        matches!(
            result,
            Err(litchi_ppt::package::edit::Error::Native(
                litchi_ppt::slide_order::Error::Refused(_)
            ))
        ),
        "{result:?}"
    );
    assert_eq!(edit.operation_count(), 0);
    assert!(edit.commit().unwrap().patch().is_noop());
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let props = || wire_entries(&["title=One title only"][..]);
        assert_eq!(
            file.set(PATH, props()).unwrap_err().code(),
            Code::UnsupportedCapability
        );
        assert!(file.edit(|tx| tx.set(PATH, props())).is_err());
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn title_requires_matching_layout_master_and_text_roles() {
    // The four bytes here are OEPlaceholderAtom.kind, size and unused bytes.
    rejected(patched(
        MASTERS,
        &[(9247, 0xef000d, 0xef000e), (9369, 0xef000e, 0xef000d)],
    ));
    for field in [
        (9243, 0, 1),           // title assigned to the body slot
        (9365, 1, 0),           // another shape claims the title slot
        (9243, 0, u32::MAX),    // no layout position
        (9041, 0x0e0d, 0x0d0e), // conflicting SlideAtom hints
        (9207, 8194, 8195),     // inherits the body shape
        (9207, 8194, 14338),    // title shape of a different master
        (3724, 0, 1),           // master title in the wrong slot
        (9169, 0x220, 0x228),   // deleted shape
        (1339, 0, 1),           // TextHeaderAtom declares body text
    ] {
        rejected(patched(MASTERS, &[field]));
    }
    rejected(patched(MASTERS, &[(9267, 0, 1), (9389, 1, 0)]));
}

#[test]
fn neither_title_nor_sibling_can_alias_the_others_outline() {
    // Both alias directions matter. The selected header still has a valid
    // title role when only the sibling's reference changes.
    for (source, title, sibling) in [
        (BASIC, 5256, 5378),
        (MASTERS, 9267, 9389),
        (CENTER, 15346, 15482),
    ] {
        rejected(patched(source, &[(title, 0, 1)]));
        rejected(patched(source, &[(sibling, 1, 0)]));
    }
}

#[test]
fn editing_a_centered_title_keeps_the_subtitle_and_its_identity() {
    for source in [BASIC, CENTER] {
        let package = Package::from_bytes(source).unwrap();
        let first = Position::new(0);
        let sibling = |file: &Package| {
            let reader = file.presentation().unwrap();
            let slide = reader.slide_at(0).unwrap().unwrap();
            let body = &slide.outline_text_bodies()[1];
            (slide.shapes().unwrap()[1].id(), body.records().to_vec())
        };
        let mut edit = package.edit().unwrap();
        edit.set_slide_title(first, TITLE).unwrap();
        let after = edit.commit().unwrap().into_package().to_bytes().unwrap();
        let reopened = Package::from_bytes(&after).unwrap();
        assert_eq!(sibling(&reopened), sibling(&package));
        let reader = reopened.presentation().unwrap();
        let page = reader.slide_at(0).unwrap().unwrap();
        assert_eq!(
            page.title_placeholder().unwrap().unwrap().1.text().unwrap(),
            TITLE
        );
        let mut repeat = reopened.edit().unwrap();
        repeat.set_slide_title(first, TITLE).unwrap();
        assert!(repeat.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn a_readable_title_is_not_proof_of_exclusive_ownership() {
    let bytes = patched(MASTERS, &[(9389, 1, 0)]);
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let shown = file
        .get(PATH)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == "title")
        .unwrap()
        .value()
        .to_string();
    assert_eq!(shown, "Slide Masters");
    let result = file.edit(|tx| {
        tx.set(PATH, wire_entries(&["transition=wipe"][..]))?;
        tx.set(PATH, wire_entries(&["title=Slide Masters"][..]))
    });
    assert!(result.is_err());
    assert!(file.to_bytes().unwrap() == bytes);
}
