//! Edits of one drawing while it stays in a group.
use super::{
    BatchItem, BatchMode, File, ItemResult, Key, NewNode, Props, REAL, SLIDE, add, blank, drawings,
    group, property,
};

const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];
const OUTER: &str = "/slide[1]/group[1]";
const INNER: &str = "/slide[1]/group[1]/group[1]";
const CHILD: &str = "/slide[1]/group[1]/group[1]/shape[1]";

fn nested() -> File {
    blank()
        .batch(
            drawings()
                .into_iter()
                .chain([group(), add("group", &[("shapes", "1,2")])]),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file()
}

fn set(path: &'static str, props: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire(props.iter().copied()));
    item
}

fn apply(file: &File, items: &[BatchItem<'_>], mode: BatchMode) -> File {
    let done = file.batch(items, mode).unwrap();
    assert!(
        done.value()
            .iter()
            .all(|i| matches!(i, ItemResult::Applied(_))),
        "{:?}",
        done.value()
    );
    let reopened = litchi_ops::open_bytes(done.file().to_bytes().unwrap()).unwrap();
    assert!(
        done.patch()
            .inverse()
            .apply(&reopened)
            .unwrap()
            .to_bytes()
            .unwrap()
            == file.to_bytes().unwrap()
    );
    reopened
}

#[test]
fn a_transformed_member_moves_on_the_slide_and_keeps_its_neighbours() {
    let file = nested()
        .set(
            OUTER,
            Props::from_wire([
                ("x", "2in"),
                ("y", "3in"),
                ("rotation", "90"),
                ("flipH", "true"),
            ]),
        )
        .unwrap();
    let sibling = "/slide[1]/group[1]/group[1]/shape[2]";
    let stable = ["x", "y", "width", "height", "id"].map(|k| property(&file, sibling, k));
    let id = property(&file, CHILD, "id");
    let props = [
        ("text", "Changed"),
        ("y", "2in"),
        ("width", "2in"),
        ("bold", "true"),
        ("fill", "#225588"),
        ("flipV", "true"),
    ];
    for mode in MODES {
        for mut order in [props, {
            let mut p = props;
            p.reverse();
            p
        }] {
            let edited = apply(&file, &[set(CHILD, &order)], mode);
            assert_eq!(property(&edited, CHILD, "id"), id);
            assert_eq!(property(&edited, CHILD, "y"), "5.08cm");
            assert_eq!(property(&edited, CHILD, "width"), "5.08cm");
            assert_eq!(property(&edited, CHILD, "bold"), "true");
            assert_eq!(property(&edited, CHILD, "fill"), "#225588");
            assert!(edited.text().unwrap().contains("Changed"));
            assert_eq!(
                stable,
                ["x", "y", "width", "height", "id"].map(|k| property(&edited, sibling, k))
            );
            order.reverse();
            let same = edited.set(CHILD, Props::from_wire(order)).unwrap();
            assert!(same.to_bytes().unwrap() == edited.to_bytes().unwrap());
        }
    }
}

#[test]
fn real_member_text_and_frame_follow_the_staged_revision() {
    let file = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let path = "/slide[5]/group[1]/shape[1]";
    let change = set(
        path,
        &[
            ("text", "Updated"),
            ("rotation", "90"),
            ("x", "1in"),
            ("italic", "true"),
        ],
    );
    let restore = set(
        path,
        &[
            ("rotation", "0"),
            ("text", "SOURCE_002"),
            ("x", "1.5in"),
            ("italic", "false"),
        ],
    );
    for mode in MODES {
        let first = apply(&file, std::slice::from_ref(&change), mode);
        assert!(first.text().unwrap().contains("Updated"));
        assert_eq!(property(&first, path, "rotation"), "90");
        let back = apply(&file, &[change.clone(), restore.clone()], mode);
        assert_eq!(file.text().unwrap(), back.text().unwrap());
        for k in ["x", "y", "rotation", "width", "height", "id"] {
            assert_eq!(property(&back, path, k), property(&file, path, k), "{k}");
        }
    }
}

#[test]
fn insert_and_remove_members_inside_a_group() {
    for (file, parent) in [
        (nested(), INNER),
        (litchi_ops::open_bytes(REAL.to_vec()).unwrap(), super::GROUP),
    ] {
        let id = property(&file, parent, "id");
        let mut insert = add(
            "shape",
            &[
                ("x", "1in"),
                ("width", "1in"),
                ("height", "1in"),
                ("name", "Added"),
                ("zorder", "1"),
            ],
        );
        insert.parent = Some(parent.into());
        let mut remove = BatchItem::new("remove");
        remove.path = Some(format!("{parent}/shape[1]").into());
        for mode in MODES {
            let edited = apply(&file, std::slice::from_ref(&insert), mode);
            assert_eq!(
                property(&edited, &format!("{parent}/shape[1]"), "name"),
                "Added"
            );
            let back = apply(&file, &[insert.clone(), remove.clone()], mode);
            assert_eq!(property(&back, parent, "id"), id);
            assert_eq!(back.text().unwrap(), file.text().unwrap());
        }
    }
    let file = nested();
    let survivor = property(&file, &format!("{INNER}/shape[2]"), "id");
    let removed = file.remove(CHILD).unwrap();
    assert!(removed.get(INNER).is_err());
    assert_eq!(
        property(&removed, &format!("{OUTER}/shape[2]"), "id"),
        survivor
    );
}

#[test]
fn pictures_and_connectors_enter_the_selected_group() {
    let mut file = nested();
    for (kind, key, value) in [
        (
            "picture",
            "src",
            concat!(
                env!("CARGO_MANIFEST_DIR"),
                "/../../test-data/equations/x-squared.png"
            ),
        ),
        ("connector", "width", "1in"),
    ] {
        let added = file
            .add(INNER, NewNode::wire(kind).prop(Key::wire(key), value))
            .unwrap();
        let path = format!("{INNER}/{kind}[1]");
        assert_eq!(added.path.to_string(), path);
        file = added.file.remove(path.as_str()).unwrap();
        assert!(file.get(path.as_str()).is_err());
    }
    assert!(file.get(SLIDE).is_ok());
}

#[test]
fn moving_a_newer_preset_preserves_its_design() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/unified-ops/ppt-groups/preset-groups.ppt").to_vec(),
    )
    .unwrap();
    let child = "/slide[1]/group[1]/shape[1]";
    let move_only = file
        .set(child, Props::from_wire([("x", "75pt"), ("width", "250pt")]))
        .unwrap();
    for source in [&file, &move_only] {
        let error = source
            .set(child, Props::from_wire([("FiLl", "#112233")]))
            .unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("FiLl"));
        assert!(error.message().contains("preset"));
    }
    for mode in MODES {
        let options = litchi_ops::batch::Options::new()
            .unsupported(litchi_ops::batch::Unsupported::Warn)
            .mode(mode);
        let item = set(
            child,
            &[("FiLl", "#112233"), ("x", "75pt"), ("width", "250pt")],
        );
        let result = file.batch_with([item], &options).unwrap();
        assert!(result.file().to_bytes().unwrap() == move_only.to_bytes().unwrap());
    }
}

// Unequal scales of the outer group do not commute with the inner turn.
#[test]
fn members_of_a_turned_group_stay_in_place_inside_a_stretched_group() {
    let turned = blank()
        .batch(drawings().into_iter().chain([group()]), BatchMode::Atomic)
        .unwrap()
        .into_file()
        .set(OUTER, Props::from_wire([("rotation", "30")]))
        .unwrap();
    let file = apply(&turned, &[add("group", &[("shapes", "1,2")])], MODES[0])
        .set(OUTER, Props::from_wire([("height", "3in")]))
        .unwrap();
    let place = |file: &File, path: &str| {
        ["x", "y", "width", "height"].map(|k| {
            litchi_ops::value::Length::parse(&property(file, path, k))
                .unwrap()
                .emu()
        })
    };
    let near = |a: [i64; 4], b: [i64; 4]| {
        assert!(
            a.iter().zip(b).all(|(a, b)| a.abs_diff(b) <= 3 * 1588),
            "{a:?} {b:?}"
        );
    };
    let sibling = format!("{INNER}/shape[2]");
    let before = place(&file, &sibling);
    let mut target = place(&file, CHILD);
    target[0] = 914_400;
    for mode in MODES {
        let moved = apply(&file, &[set(CHILD, &[("x", "1in")])], mode);
        near(place(&moved, CHILD), target);
        near(place(&moved, &sibling), before);
    }
    let alone = file.remove(CHILD).unwrap();
    near(place(&alone, &format!("{OUTER}/shape[2]")), before);
}
