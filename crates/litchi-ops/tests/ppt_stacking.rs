//! Drawing order counts all top-level objects, regardless of their path kind.
#![cfg(feature = "ppt")]

use litchi_ops::{File, OpenOptions, SourceMode, props::wire_entries};
use std::path::Path;

fn zorder(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "zorder")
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
fn ambiguous_or_invalid_moves_are_atomic() {
    let bytes = include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/elements.ppt");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    for (target, props) in [
        ("/slide[1]/table[1]", &["zorder=0"][..]),
        ("/slide[1]/table[1]", &["zorder=7"]),
        ("/slide[1]/table[1]", &["zorder=1", "x=72pt"]),
        ("/slide[1]/chart[1]", &["zorder=1"]),
    ] {
        assert!(file.set(target, wire_entries(props)).is_err());
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn grouped_shapes_do_not_claim_a_slide_stacking_position() {
    let bytes = include_bytes!(
        "../../../test-data/microsoft-office/powerpoint/powerpoint-visual-objects.ppt"
    );
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let path = "/slide[5]/group[1]/shape[1]";
    assert!(
        file.get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .all(|p| p.key() != "zorder")
    );
    for set in ["zorder=1", "zorder=2"] {
        assert!(
            file.edit(|tx| tx.set(path, wire_entries(&[set][..])))
                .is_err()
        );
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn each_writable_stacking_position_exposes_its_restrictions() {
    use litchi_ops::capabilities::{Capabilities, Subject};
    let report = Capabilities::of(litchi_core::FileFormat::Ppt);
    let mut count = 0;
    for kind in report.elements() {
        let writable = kind
            .property(litchi_ops::Key::wire("zorder"))
            .is_some_and(|p| p.set());
        let gaps = report
            .gaps()
            .filter(|gap| {
                gap.subject()
                    == Subject::OperationWire {
                        verb: "set",
                        element: kind.name(),
                        context: "stacking-order",
                    }
            })
            .count();
        assert_eq!(gaps, usize::from(writable), "{}", kind.name());
        count += gaps;
    }
    assert_eq!(count, 11);
}
