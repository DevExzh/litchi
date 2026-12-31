//! Drawing order counts all top-level objects, regardless of their path kind.
#![cfg(feature = "ppt")]

use litchi_ops::{File, OpenOptions, SourceMode, props::wire_entries};
use std::path::Path;

fn zorder(file: &File, path: &str) -> String {
    property(file, path, "zorder")
}

fn property(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .value()
        .to_string()
}

fn ids(file: &File, index: usize) -> Vec<u32> {
    let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = package.presentation().unwrap();
    let slide = reader.slide_at(index).unwrap().unwrap();
    slide
        .shapes()
        .unwrap()
        .iter()
        .map(|shape| shape.id())
        .collect()
}

#[test]
fn stacking_moves_one_complete_record_across_different_shape_kinds() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let objects = "microsoft-office/powerpoint/powerpoint-visual-objects.ppt";
    let media = "microsoft-office/powerpoint/powerpoint-media-objects.ppt";
    for (input, slide, selector, from, to) in [
        ("ole/ppt/text_shapes.ppt", 1, "shape[3]", 3, 1),
        ("ole/ppt/text_shapes.ppt", 1, "placeholder[1]", 1, 2),
        ("ole/ppt/ppt_with_png.ppt", 1, "picture[1]", 1, 2),
        (
            "unified-ops/acceptance-fixtures/elements.ppt",
            1,
            "table[1]",
            2,
            1,
        ),
        (
            "unified-ops/acceptance-fixtures/connectors.ppt",
            1,
            "connector[1]",
            1,
            2,
        ),
        (objects, 5, "group[1]", 2, 1),
        (objects, 4, "chart[1]", 2, 1),
        (objects, 4, "ole[1]", 2, 1),
        (media, 2, "audio[1]", 2, 1),
        (media, 2, "media[1]", 2, 1),
    ] {
        let bytes = std::fs::read(root.join(input)).unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file =
                litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                    .unwrap();
            let path = format!("/slide[{slide}]/{selector}");
            let mut expected = ids(&file, slide - 1);
            let selected = expected.remove(from - 1);
            expected.insert(to - 1, selected);
            assert_eq!(zorder(&file, &path), from.to_string());
            let set = format!("zorder={to}");
            let change = file
                .edit(|tx| tx.set(path.as_str(), wire_entries(&[set.as_str()][..])))
                .unwrap();
            let edited = change.file().to_bytes().unwrap();
            let after = litchi_ops::open_bytes(edited.clone()).unwrap();
            assert_eq!(ids(&after, slide - 1), expected);
            let updated = match selector {
                "shape[3]" => "/slide[1]/shape[1]",
                "connector[1]" => "/slide[1]/connector[2]",
                _ => path.as_str(),
            };
            assert_eq!(zorder(&after, updated), to.to_string());
            assert!(
                after
                    .set(updated, wire_entries(&[set.as_str()][..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == edited
            );
            assert!(
                change
                    .patch()
                    .inverse()
                    .apply(change.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            assert!(file.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn invalid_moves_are_atomic_even_with_other_changes() {
    let bytes = include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/elements.ppt");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    for z in ["zorder=0", "zorder=7", "zorder=bad"] {
        let err = file
            .set("/slide[1]/table[1]", wire_entries(&[z, "name=Table"][..]))
            .unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("zorder"));
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn reorder_and_edit_the_original_drawing_in_either_key_order() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    for (fixture, path, updated, from, to, prop, result) in [
        (
            "ole/ppt/text_shapes.ppt",
            "/slide[1]/shape[3]",
            "/slide[1]/shape[1]",
            3,
            1,
            "name=Back",
            "Back",
        ),
        (
            "unified-ops/acceptance-fixtures/elements.ppt",
            "/slide[1]/chart[1]",
            "/slide[1]/chart[1]",
            3,
            1,
            "gapWidth=75",
            "75",
        ),
        (
            "unified-ops/acceptance-fixtures/elements.ppt",
            "/slide[1]/table[1]",
            "/slide[1]/table[1]",
            2,
            1,
            "x=72pt",
            "2.54cm",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.ppt",
            "/slide[5]/group[1]/shape[1]",
            "/slide[5]/group[1]/shape[2]",
            1,
            2,
            "name=Member",
            "Member",
        ),
    ] {
        let bytes = std::fs::read(root.join(fixture)).unwrap();
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(zorder(&file, path), from.to_string());
        let order = format!("zorder={to}");
        for fields in [[order.as_str(), prop], [prop, order.as_str()]] {
            let change = file
                .edit(|tx| tx.set(path, wire_entries(&fields[..])))
                .unwrap();
            let edited = change.file().to_bytes().unwrap();
            let after = litchi_ops::open_bytes(edited.clone()).unwrap();
            assert_eq!(zorder(&after, updated), to.to_string());
            let key = prop.split_once('=').unwrap().0;
            assert_eq!(property(&after, updated, key), result);
            assert!(
                after
                    .set(updated, wire_entries(&fields[..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == edited
            );
            assert!(
                change
                    .patch()
                    .inverse()
                    .apply(change.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
        }
    }
}

#[test]
fn a_member_moves_within_its_own_group_in_both_batch_modes() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let bytes = include_bytes!(
        "../../../test-data/microsoft-office/powerpoint/powerpoint-visual-objects.ppt"
    );
    let source = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let first = "/slide[5]/group[1]/shape[1]";
    let second = "/slide[5]/group[1]/shape[2]";
    let item = |path: &'static str, order: &'static str, name: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([("name", name), ("zorder", order)]));
        item
    };
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let change = source
            .batch(
                [
                    item(first, "2", "Member"),
                    item(second, "1", "Rounded Rectangle 3"),
                ],
                mode,
            )
            .unwrap();
        let file = change.file();
        assert_eq!(property(file, first, "id"), "6147");
        assert_eq!(property(file, second, "id"), "6148");
        assert_eq!(property(file, first, "name"), "Rounded Rectangle 3");
        assert_eq!(zorder(file, "/slide[5]/group[1]"), "2");
        assert_eq!(zorder(file, "/slide[5]/group[1]/connector[1]"), "3");
    }
}

#[test]
fn warning_keeps_the_supported_member_change() {
    use litchi_ops::{
        BatchItem, BatchMode, ItemResult, Props,
        batch::{Options, Unsupported},
    };
    let file = litchi_ops::open_bytes(
        include_bytes!(
            "../../../test-data/microsoft-office/powerpoint/powerpoint-visual-objects.ppt"
        )
        .to_vec(),
    )
    .unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some("/slide[5]/group[1]/shape[1]".into());
    item.props = Some(Props::from_wire([
        ("LiNk", "https://example.org"),
        ("zorder", "2"),
    ]));
    let warn = Options::new().unsupported(Unsupported::Warn);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch_with([&item], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(applied) = &commit.value()[0] else {
            panic!("the order should change")
        };
        assert_eq!(applied.warnings.len(), 1);
        assert_eq!(applied.warnings[0].property_wire(), Some("LiNk"));
        assert_eq!(
            property(commit.file(), "/slide[5]/group[1]/shape[2]", "id"),
            "6147"
        );
    }
}

#[test]
fn move_edits_the_text_on_the_selected_shape() {
    use litchi_ops::{Key, NewNode};
    let mut file = litchi_ops::create(litchi_core::FileFormat::Ppt)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "blank"),
        )
        .unwrap()
        .file;
    for name in ["A", "B"] {
        let added = NewNode::wire("shape")
            .prop(Key::wire("width"), "1in")
            .prop(Key::wire("height"), "1in")
            .prop(Key::wire("text"), name);
        file = file.add("/slide[1]", added).unwrap().file;
    }
    let change = file
        .set(
            "/slide[1]/shape[1]",
            wire_entries(&["zorder=2", "text=Updated", "name=Label"][..]),
        )
        .unwrap();
    let after = litchi_ops::open_bytes(change.to_bytes().unwrap()).unwrap();
    for (i, expected) in [(1, "B"), (2, "Updated")] {
        let path = format!("/slide[1]/shape[{i}]");
        assert_eq!(
            after
                .get(path.as_str())
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(expected)
        );
    }
    assert_eq!(property(&after, "/slide[1]/shape[2]", "name"), "Label");
}
