//! Blank-slide insertion through the canonical primary edit.

use litchi_ppt::package::edit::Position;
use litchi_ppt::{Builder, Package};
use std::path::PathBuf;

fn fixture(path: &str) -> Vec<u8> {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(path);
    std::fs::read(path).expect("PPT fixture")
}

/// Every slide's shape texts.
fn texts(package: &Package) -> Vec<Vec<String>> {
    let presentation = package.presentation().unwrap();
    presentation
        .slides()
        .unwrap()
        .iter()
        .map(|slide| {
            slide
                .shapes()
                .unwrap()
                .iter()
                .map(|shape| shape.text().unwrap())
                .collect()
        })
        .collect()
}

const DECKS: &[&str] = &[
    "ole/ppt/SampleShow.ppt",
    "ole/ppt/text_shapes.ppt",
    "poi/test-data/slideshow/basic_test_ppt_file.ppt",
    "poi/test-data/slideshow/41246-1.ppt",
    "poi/test-data/slideshow/45543.ppt",
];

#[test]
fn blank_slides_insert_at_every_position_of_powerpoint_decks() {
    for deck in DECKS {
        let source_bytes = fixture(deck);
        let source = Package::from_bytes(&source_bytes).unwrap();
        let before = texts(&source);
        for position in [0, before.len() / 2, before.len()] {
            let mut edit = source.edit().unwrap();
            edit.insert_slide(Position::new(position)).unwrap();
            let commit = edit.commit().unwrap();
            assert!(commit.diagnostics().changed());

            let mut expected = before.clone();
            expected.insert(position, Vec::new());
            assert_eq!(texts(commit.package()), expected, "{deck} at {position}");
            let published = commit.package().to_bytes().unwrap();
            assert_eq!(
                texts(&Package::from_bytes(&published).unwrap()),
                expected,
                "{deck} reopened"
            );
            assert_eq!(source.to_bytes().unwrap(), source_bytes);
            assert_eq!(
                source
                    .apply(commit.patch())
                    .unwrap()
                    .into_package()
                    .to_bytes()
                    .unwrap(),
                published
            );
            assert_eq!(
                commit
                    .package()
                    .apply(&commit.patch().inverse())
                    .unwrap()
                    .into_package()
                    .to_bytes()
                    .unwrap(),
                source_bytes
            );
        }
    }
}

#[test]
fn appended_text_uses_native_paragraph_marks_and_preserves_soft_breaks() {
    use litchi_ppt::{Anchor, writer::ShapeKind};
    let source = Package::from_bytes(&fixture(DECKS[0])).unwrap();
    let mut edit = source.edit().unwrap();
    let anchor = Anchor::small(10, 20, 500, 400).unwrap();
    let mut append = |text: &str| {
        edit.append_shape(
            Position::new(0),
            ShapeKind::TextBox,
            anchor,
            text.to_owned(),
        )
    };
    for invalid in ["a\nb", "a\r\nb", "a\0b"] {
        assert!(append(invalid).is_err());
    }
    let text = "First\rSecond\twith\u{b}break";
    let target = append(text).unwrap();
    let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(texts(&reopened)[0][target.shape().get()], text);
}

#[test]
fn a_shape_needs_only_its_own_drawing_and_cluster_to_be_exclusive() {
    use litchi_ppt::{Anchor, writer::ShapeKind};
    let source = fixture(DECKS[0]);
    let append = |bytes: &[u8]| {
        let package = Package::from_bytes(bytes).unwrap();
        let mut edit = package.edit().unwrap();
        edit.append_shape(
            Position::new(0),
            ShapeKind::Rectangle,
            Anchor::small(10, 20, 500, 400).unwrap(),
            "Added".into(),
        )?;
        edit.commit()
    };
    // The first slide owns cluster three. Move one notes shape into
    // another cluster, well beyond the used IDs in either case.
    let notes = [0x12, 0, 0x0a, 0xf0, 8, 0, 0, 0, 2, 16, 0, 0];
    let at = source
        .windows(notes.len())
        .position(|h| h == notes)
        .unwrap()
        + 8;
    let mut broken = source.clone();
    broken[at..at + 4].copy_from_slice(&(5 * 1024 + 200u32).to_le_bytes());
    let added = append(&broken).unwrap();
    assert_eq!(texts(added.package())[0].last().unwrap(), "Added");
    broken[at..at + 4].copy_from_slice(&(3 * 1024 + 200u32).to_le_bytes());
    let error = append(&broken).unwrap_err().to_string();
    assert!(
        error.contains("another drawing") && error.contains("PPTX"),
        "{error}"
    );

    let own = [0x12, 0, 0x0a, 0xf0, 8, 0, 0, 0, 2, 12, 0, 0];
    let at = source.windows(own.len()).position(|h| h == own).unwrap() + 8;
    let mut outside = source.clone();
    outside[at..at + 4].copy_from_slice(&(5 * 1024 + 200u32).to_le_bytes());
    let error = append(&outside).unwrap_err().to_string();
    assert!(
        error.contains("outside") && error.contains("PPTX"),
        "{error}"
    );

    // A duplicate drawing ID matters even when the notes shapes are disjoint.
    let fdg = [0x40, 0, 8, 0xf0, 8, 0, 0, 0];
    let at = source.windows(fdg.len()).position(|h| h == fdg).unwrap();
    let mut duplicate = source;
    duplicate[at] = 0x30;
    let error = append(&duplicate).unwrap_err().to_string();
    assert!(
        error.contains("unique drawing ID") && error.contains("PPTX"),
        "{error}"
    );
}

#[test]
fn a_full_shape_cluster_gets_one_new_range_for_repeated_appends() {
    use litchi_ppt::{Anchor, writer::ShapeKind};
    let mut bytes = fixture(DECKS[0]);
    // SampleShow has six clusters. Reserve every unused ID in the
    // first slide's cluster, leaving all live shapes in place.
    let entries = [3u32, 4, 4, 5, 5, 4, 6, 5].map(u32::to_le_bytes).concat();
    let at = bytes
        .windows(entries.len())
        .position(|w| w == entries)
        .unwrap()
        + 4;
    bytes[at..at + 4].copy_from_slice(&1024u32.to_le_bytes());
    let source = Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit().unwrap();
    for text in ["One", "Two"] {
        edit.append_shape(
            Position::new(0),
            ShapeKind::TextBox,
            Anchor::small(20, 30, 400, 200).unwrap(),
            text.into(),
        )
        .unwrap();
    }
    let commit = edit.commit().unwrap();
    let published = commit.package().to_bytes().unwrap();
    let reopened = Package::from_bytes(&published).unwrap();
    let presentation = reopened.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    let shapes = slide.shapes().unwrap();
    assert_eq!(shapes[shapes.len() - 2].id(), 7 * 1024);
    assert_eq!(shapes.last().unwrap().id(), 7 * 1024 + 1);
    let counts = [7 * 1024 + 2u32, 8, 29, 6].map(u32::to_le_bytes);
    let old = [1u32, 7, 2, 8, 3, 1024, 4, 5, 5, 4, 6, 5].map(u32::to_le_bytes);
    let new = [3u32, 2].map(u32::to_le_bytes);
    let directory = [counts.concat(), old.concat(), new.concat()].concat();
    assert!(published.windows(directory.len()).any(|w| w == directory));
    assert_eq!(commit.patch().inverse().after(), bytes);
}

#[test]
fn several_inserted_slides_receive_distinct_drawings() {
    let source = Package::from_bytes(&fixture("ole/ppt/SampleShow.ppt")).unwrap();
    let count = texts(&source).len();
    let mut edit = source.edit().unwrap();
    edit.insert_slide(Position::new(0)).unwrap();
    edit.insert_slide(Position::new(count + 1)).unwrap();
    edit.insert_slide(Position::new(1)).unwrap();
    let commit = edit.commit().unwrap();
    let presentation = commit.package().presentation().unwrap();
    let slides = presentation.slides().unwrap();
    assert_eq!(slides.len(), count + 3);
    let mut ids = slides
        .iter()
        .map(|slide| (slide.slide_id(), slide.persist_id()))
        .collect::<Vec<_>>();
    ids.sort_unstable();
    ids.dedup();
    assert_eq!(ids.len(), count + 3);
    // A later edit can remove an inserted slide and edit the others.
    let mut edit = commit.package().edit().unwrap();
    edit.remove_slide(Position::new(0)).unwrap();
    edit.set_shape_text(
        litchi_ppt::package::edit::Target::new(Position::new(1), Position::new(0)),
        "Still editable",
    )
    .unwrap();
    let after = edit.commit().unwrap();
    assert_eq!(texts(after.package())[1][0], "Still editable");
}

#[test]
fn insertion_composes_with_moves_and_text_in_one_edit() {
    let source =
        Package::from_bytes(&fixture("poi/test-data/slideshow/basic_test_ppt_file.ppt")).unwrap();
    let before = texts(&source);
    let mut edit = source.edit().unwrap();
    edit.set_shape_text(
        litchi_ppt::package::edit::Target::new(Position::new(0), Position::new(0)),
        "Retitled",
    )
    .unwrap();
    edit.insert_slide(Position::new(1)).unwrap();
    edit.move_slide(Position::new(1), Position::new(0)).unwrap();
    let commit = edit.commit().unwrap();
    let mut expected = before.clone();
    expected[0][0] = "Retitled".to_owned();
    expected.insert(0, Vec::new());
    assert_eq!(texts(commit.package()), expected);
}

#[test]
fn builder_and_empty_decks_accept_blank_slides() {
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder.add_textbox(slide, 10, 10, 200, 40, "only").unwrap();
    let package = builder.build().unwrap();
    let mut edit = package.edit().unwrap();
    edit.insert_slide(Position::new(1)).unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(
        texts(commit.package()),
        [vec!["only".to_owned()], Vec::new()]
    );

    let empty = Package::from_bytes(&fixture("ole/ppt/empty.ppt")).unwrap();
    let count = texts(&empty).len();
    let mut edit = empty.edit().unwrap();
    edit.insert_slide(Position::new(count)).unwrap();
    assert_eq!(texts(edit.commit().unwrap().package()).len(), count + 1);
}

#[test]
fn out_of_range_and_signed_insertions_are_refused() {
    let source = Package::from_bytes(&fixture("ole/ppt/SampleShow.ppt")).unwrap();
    let count = texts(&source).len();
    let mut edit = source.edit().unwrap();
    assert!(edit.insert_slide(Position::new(count + 1)).is_err());
    assert!(!edit.commit().unwrap().diagnostics().changed());
}
