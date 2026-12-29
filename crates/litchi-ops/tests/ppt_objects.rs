//! Structural edits of binary PowerPoint drawings and paragraph contents.
#![cfg(feature = "ppt")]

use base64::Engine as _;
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, ItemResult, Key, NewNode, Props};

const SLIDE: &str = "/slide[1]";
const FRAME: &str = "/slide[1]/picture[1]";
const PNG: &[u8] = include_bytes!("../../../test-data/equations/x-squared.png");
const REAL: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");

fn blank() -> File {
    litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
}

fn batch(file: &File, items: &[BatchItem<'_>], check: impl Fn(&File)) {
    let before = file.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(items, mode).unwrap();
        assert!(
            commit
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_))),
            "{:?}",
            commit.value()
        );
        let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        check(&reopened);
        assert!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
    }
}

fn property(file: &File, path: &str, key: &str) -> String {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn picture_source_is_shared_across_frames_and_replay() {
    let src = format!(
        "data:image/png;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(PNG)
    );
    let mut add = BatchItem::new("add");
    add.parent = Some(SLIDE.into());
    add.kind = Some("picture".into());
    add.props = Some(Props::from_wire([
        ("src", src.as_str()),
        ("width", "2in"),
        ("height", "1in"),
        ("x", "1in"),
        ("cropLeft", "12.5"),
        ("alt", "Tea 🍵"),
    ]));
    let mut same = BatchItem::new("set");
    same.path = Some(FRAME.into());
    same.props = Some(Props::from_wire([("cropLeft", "12.5"), ("alt", "Tea 🍵")]));
    let check = |file: &File| {
        let bytes = file.to_bytes().unwrap();
        assert_eq!(bytes.windows(PNG.len()).filter(|b| *b == PNG).count(), 1);
        for path in [FRAME, "/slide[1]/picture[2]"] {
            assert_eq!(property(file, path, "alt"), "Tea 🍵");
            assert_eq!(property(file, path, "cropLeft"), "12.5");
            assert_eq!(property(file, path, "width"), "5.08cm");
        }
    };
    for file in [blank(), litchi_ops::open_bytes(REAL.to_vec()).unwrap()] {
        let items = [add.clone(), same.clone(), add.clone()];
        batch(&file, &items, |file| {
            check(file);
            let dump = file.dump().unwrap();
            assert_eq!(
                serde_json::to_string(&dump)
                    .unwrap()
                    .matches("base64,")
                    .count(),
                1
            );
            batch(
                &litchi_ops::create(FileFormat::Ppt).unwrap(),
                dump.items(),
                check,
            );
        });
    }
}

#[test]
fn invalid_and_conflicting_sources_leave_no_frame() {
    for pair in [
        [
            ("src", "data:image/png;base64,iVBORw0KGgo="),
            ("alt", "Bad"),
        ],
        [("path", "one"), ("src", "two")],
        [("crop", "1,2,3,4"), ("cropTop", "5")],
    ] {
        for order in [pair, [pair[1], pair[0]]] {
            let request = NewNode::wire("picture")
                .with_props(Props::from_wire(order))
                .unwrap();
            assert!(blank().add(SLIDE, request).is_err());
        }
    }
}

#[test]
fn warning_preserves_picture_and_names_the_requested_property() {
    use litchi_ops::batch::{Options, Unsupported};
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/equations/x-squared.png"
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut item = BatchItem::new("add");
        item.parent = Some(SLIDE.into());
        item.kind = Some("picture".into());
        item.props = Some(Props::from_wire([
            ("OpAcItY", "30%"),
            ("path", path),
            ("alt", "Badge"),
        ]));
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let result = blank().batch_with([&item], &options).unwrap();
        let ItemResult::Applied(applied) = &result.value()[0] else {
            panic!("expected a picture")
        };
        assert_eq!(applied.warnings[0].property_wire(), Some("OpAcItY"));
        assert_eq!(property(result.file(), FRAME, "alt"), "Badge");
    }
}

fn remove(file: &File, path: &str) {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    batch(file, &[item], |after| assert!(after.get(path).is_err()));
}

#[test]
fn removal_releases_only_the_last_reference_and_relocates_following_images() {
    let path = format!(
        "{}/../../test-data/equations/x-squared.png",
        env!("CARGO_MANIFEST_DIR")
    );
    let other = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
    let mut file = blank();
    for src in [&*path, other, &*path] {
        file = file
            .add(SLIDE, NewNode::wire("picture").prop(Key::wire("src"), src))
            .unwrap()
            .file;
    }
    let file = file.remove(FRAME).unwrap();
    assert!(
        file.to_bytes()
            .unwrap()
            .windows(PNG.len())
            .any(|b| b == PNG)
    );
    let last = "/slide[1]/picture[2]";
    remove(&file, last);
    let file = file.remove(last).unwrap();
    let bytes = file.to_bytes().unwrap();
    assert!(!bytes.windows(PNG.len()).any(|b| b == PNG));
    let deck = litchi_ppt::Package::from_bytes(&bytes)
        .unwrap()
        .presentation()
        .unwrap();
    assert_eq!(deck.images().unwrap().len(), 1);
    let mut first = BatchItem::new("remove");
    first.path = Some(FRAME.into());
    let mut next = BatchItem::new("add");
    next.parent = Some(SLIDE.into());
    next.kind = Some("picture".into());
    next.props = Some(Props::from_wire([("path", path.as_str()), ("name", "New")]));
    batch(&file, &[first, next], |after| {
        assert_eq!(property(after, FRAME, "name"), "New");
    });
    remove(&file, FRAME);
}

#[test]
fn whole_tables_and_groups_in_office_files() {
    let real = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    remove(&real, "/slide[3]/table[1]");
    let file = litchi_ops::open_bytes(
        include_bytes!(
            "../../../test-data/microsoft-office/powerpoint/powerpoint-visual-objects.ppt"
        )
        .to_vec(),
    )
    .unwrap();
    remove(&file, "/slide[5]/group[1]");
    remove(&file, "/slide[2]/picture[1]");
    let table = blank()
        .add(
            SLIDE,
            NewNode::wire("table").prop(Key::wire("data"), "a,b;c,d"),
        )
        .unwrap()
        .file;
    remove(&table, "/slide[1]/table[1]");
}
