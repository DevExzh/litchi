//! Slide object removal, including tables addressed in a different order from their stacking order.

#![cfg(feature = "keynote")]

use litchi_ops::{
    BatchItem, BatchMode, File, ItemResult, Key, NewNode, Placement, open_bytes, props,
};

const FIRST: &str = "/slide[1]/table[1]";
const SECOND: &str = "/slide[1]/table[2]";

fn fixture(name: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/keynote")
        .join(name);
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

fn name(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .into_iter()
        .find(|p| p.key() == "name")
        .unwrap()
        .to_string()
}

#[test]
fn remove_native_and_added_tables_in_either_order() {
    for source in [
        "table-discovery.key",
        "slide-table-read-native.key",
        "slide-table-merges-native.key",
    ] {
        let original = fixture(source);
        let file = original
            .add(
                "/slide[1]",
                NewNode::wire("table")
                    .prop(Key::wire("name"), "Forecast")
                    .prop(Key::wire("data"), "Region,Q1;North,12"),
            )
            .unwrap()
            .file;
        for deck in [&file, &file.move_to(SECOND, Placement::Start).unwrap()] {
            for (path, surviving) in [(FIRST, SECOND), (SECOND, FIRST)] {
                let expected = name(deck, surviving);
                let commit = deck.edit(|edit| edit.remove(path)).unwrap();
                let result = reopen(commit.file());
                assert_eq!(result.query("table").unwrap().count(), 1);
                assert_eq!(name(&result, FIRST), expected);
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    deck.to_bytes().unwrap()
                );
            }
        }
        let mut remove = BatchItem::new("remove");
        remove.path = Some(FIRST.into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch([remove.clone(), remove.clone()], mode).unwrap();
            assert!(
                commit
                    .value()
                    .iter()
                    .all(|item| matches!(item, ItemResult::Applied(_)))
            );
            assert_eq!(reopen(commit.file()).query("table").unwrap().count(), 0);
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn removing_a_commented_table_keeps_the_comment_author() {
    let source = fixture("slide-table-read-native.key");
    let file = source
        .add(
            "/slide[1]",
            NewNode::wire("table")
                .prop(Key::wire("name"), "Forecast")
                .prop(Key::wire("data"), "Region,Q1;North,12"),
        )
        .unwrap()
        .file;
    let removed = file.remove(FIRST).unwrap();
    // A new comment resolves the author list that the old comment used.
    let commented = reopen(&removed)
        .set(
            "/slide[1]/table[1]/tr[1]/tc[1]",
            props! { Key::wire("comment") => "Checked" },
        )
        .unwrap();
    let cell = reopen(&commented);
    let comment = cell
        .get("/slide[1]/table[1]/tr[1]/tc[1]")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .into_iter()
        .find(|p| p.key() == "comment")
        .unwrap()
        .to_string();
    assert!(comment.contains("Checked"));
}

#[test]
fn a_theme_preset_supplies_the_first_or_replacement_table() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Keynote)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file;
    let emptied = |name| reopen(&fixture(name).remove(FIRST).unwrap());
    for file in [
        blank,
        fixture("basic.key"),
        emptied("slide-table-read-native.key"),
        emptied("table-discovery.key"),
        emptied("slide-table-merges-native.key"),
    ] {
        let mut add = BatchItem::new("add");
        add.path = Some("/slide[1]".into());
        add.kind = Some("table".into());
        add.props = Some(litchi_ops::Props::from_wire([
            ("name", "New"),
            ("data", "a,b;c,d"),
        ]));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch([add.clone()], mode).unwrap();
            assert!(
                matches!(commit.value()[0], ItemResult::Applied(_)),
                "{:?}",
                commit.value()
            );
            let result = reopen(commit.file());
            assert_eq!(name(&result, FIRST), "New");
            assert_eq!(
                result
                    .get("/slide[1]/table[1]/tr[2]/tc[2]")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("d")
            );
            assert!(result.validate().unwrap().is_valid());
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
            assert!(
                reopen(&result.remove(FIRST).unwrap())
                    .validate()
                    .unwrap()
                    .is_valid()
            );
        }
    }
}

#[test]
fn hiding_a_placeholder_preserves_other_objects_animations() {
    use litchi_keynote::{Package, SlideSelector};
    let builds = |file: &File| {
        let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let slide = SlideSelector::index(0);
        let drawables = package.slide_drawable_list(slide).unwrap();
        package
            .slide_build_list(slide)
            .unwrap()
            .iter()
            .map(|build| {
                let target = &drawables[build.drawable().as_index()];
                (
                    target.kind(),
                    target.geometry(),
                    build.settings().clone(),
                    build.chunks(),
                )
            })
            .collect::<Vec<_>>()
    };
    let file = fixture("media-comments-baseline-native.key");
    let path = "/slide[1]/placeholder[1]";
    let before = builds(&file);
    assert!(!before.is_empty());
    let commit = file.edit(|edit| edit.remove(path)).unwrap();
    let hidden = reopen(commit.file());
    assert_eq!(builds(&hidden), before);
    let visible = hidden
        .set(path, props! {Key::wire("hidden") => false})
        .unwrap();
    assert_eq!(builds(&reopen(&visible)), before);
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn a_slide_style_override_explains_why_a_placeholder_cannot_be_hidden() {
    let file = fixture("chart-grid-authored-native.key");
    let path = "/slide[1]/placeholder[1]";
    let error = file.remove(path).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    assert!(
        std::error::Error::source(&error)
            .unwrap()
            .to_string()
            .contains("slide style")
    );
    let error = file
        .set(path, props! {Key::wire("hidden") => true})
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("hidden"));
}

#[test]
fn media_can_be_removed_beside_a_table() {
    let file = fixture("media-comments-baseline-native.key")
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), "a,b;c,d"),
        )
        .unwrap()
        .file;
    for path in ["/slide[1]/video[1]", "/slide[1]/audio[1]"] {
        let result = reopen(&file.remove(path).unwrap());
        assert!(result.validate().unwrap().is_valid(), "{path}");
        assert_eq!(name(&result, FIRST), name(&file, FIRST));
    }
}
