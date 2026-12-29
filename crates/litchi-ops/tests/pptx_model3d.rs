//! A PowerPoint 3D model and its fallback stay together throughout an edit.
#![cfg(feature = "pptx")]
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, Key, NewNode, Props,
    batch::{Options, Unsupported},
    props::wire_entries,
};

const SLIDE: &str = "/slide[1]";
const FIRST: &str = "/slide[1]/model3d[1]";
const GLB: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/microsoft-office/assets/colored-triangle-007.glb"
);
const REAL: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/microsoft-office/powerpoint/powerpoint-modern-media.pptx"
);
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGO4DQAA3QDcEqom6QAAAABJRU5ErkJggg==";

fn new() -> File {
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
}
fn get(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {key} at {path}"))
        .value()
        .to_string()
}
fn model() -> BatchItem<'static> {
    let mut add = BatchItem::new("add");
    add.parent = Some(SLIDE.into());
    add.kind = Some("3dmodel".into());
    add.props = Some(Props::from_wire([
        ("path", GLB),
        ("preview", PNG),
        ("name", "Globe & stand"),
        ("roty", "50"),
        ("rotx", "15"),
    ]));
    add
}
#[test]
fn native_and_new_frames_replay_and_undo() {
    let blank = new();
    let fresh = blank.apply(&model()).unwrap();
    assert!(
        fresh
            .patch()
            .inverse()
            .apply(fresh.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == blank.to_bytes().unwrap()
    );
    let real = litchi_ops::open(REAL).unwrap();
    for (f, path, rotation) in [
        (fresh.file(), FIRST, "15,50,0"),
        (&real, "/slide[6]/model3d[1]", "20,-30,-10"),
    ] {
        assert_eq!(get(f, path, "rotation"), rotation);
        let bytes = f.to_bytes().unwrap();
        let mut same = Props::new();
        for key in ["name", "x", "y", "width", "height", "rotation"] {
            same.push(Key::wire(key), get(f, path, key));
        }
        let back = f.set(path, same.clone()).unwrap();
        assert!(back.to_bytes().unwrap() == bytes, "unchanged {path}");
        let change = Props::from_wire([
            ("left", "1cm"),
            ("top", "2cm"),
            ("width", "6cm"),
            ("height", "4cm"),
            ("rotation", "30,45"),
            ("name", "Triangle"),
            ("src", GLB),
            ("preview", PNG),
        ]);
        let edit = f.edit(|e| e.set(path, change.clone())).unwrap();
        assert_eq!(get(edit.file(), path, "rotation"), "30,45,0");
        assert_eq!(
            get(edit.file(), &path.replace("model3d", "picture"), "width"),
            "6cm"
        );
        let twice = edit.file().set(path, change.clone()).unwrap();
        assert!(twice.to_bytes().unwrap() == edit.file().to_bytes().unwrap());
        assert!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        let removed = f.edit(|e| e.remove(path)).unwrap();
        assert!(removed.file().get(path).is_err());
        assert!(
            removed
                .patch()
                .inverse()
                .apply(removed.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        let dump = f.dump().unwrap().into_items();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = litchi_ops::create(FileFormat::Pptx)
                .unwrap()
                .batch(&dump, mode)
                .unwrap();
            assert_eq!(get(replay.file(), path, "rotation"), rotation);
            let mut a = BatchItem::new("set");
            a.path = Some(path.into());
            a.props = Some(change.clone());
            let mut b = a.clone();
            b.props = Some(same.clone());
            let batch = f.batch([a, b], mode).unwrap();
            for key in ["name", "x", "y", "width", "height", "rotation"] {
                assert_eq!(get(batch.file(), path, key), get(f, path, key));
            }
        }
    }
}

#[test]
fn conflicting_axes_and_invalid_input_are_atomic() {
    let f = new().apply(&model()).unwrap().into_file();
    for keys in [
        ["roty=5", "rotation=0"],
        ["rotation=0", "roty=5"],
        ["x=1cm", "left=1cm"],
        ["left=1cm", "x=1cm"],
    ] {
        assert!(f.set(FIRST, wire_entries(keys)).is_err());
    }
    for bad in [
        "rotation=3,4,5,6",
        "rotation=NaN",
        "rotation=1,",
        "roty=2,5",
        "height=0cm",
        "src=data:application/octet-stream;base64,AAAA",
    ] {
        assert!(f.set(FIRST, wire_entries([bad])).is_err(), "{bad}");
    }
    let mut item = BatchItem::new("set");
    item.path = Some(FIRST.into());
    item.props = Some(Props::from_wire([
        ("PaTh", "https://example.org/model.glb"),
        ("RoTz", "-1.25"),
    ]));
    let options = Options::new().unsupported(Unsupported::Warn);
    let edited = f.apply_with(&item, &options).unwrap();
    assert_eq!(edited.value().warnings[0].property_wire(), Some("PaTh"));
    assert_eq!(get(edited.file(), FIRST, "rotation"), "15,50,-1.25");
    item.props = Some(Props::from_wire([("RoTz", "bad"), ("name", "Other")]));
    assert_eq!(
        f.apply_with(&item, &options).unwrap_err().code(),
        Code::InvalidValue
    );
}

#[test]
fn shared_media_and_fallback_order_survive_both_batch_modes() {
    let blank = new();
    let mut shape = BatchItem::new("add");
    shape.parent = Some(SLIDE.into());
    shape.kind = Some("shape".into());
    shape.props = Some(Props::from_wire([("text", "Caption")]));
    for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
        let mut items = vec![model(); 8];
        items.insert(1, shape.clone());
        let f = blank.batch(&items, mode).unwrap().into_file();
        assert_eq!(f.query("model3d[width=10cm]").unwrap().count(), 8);
        let dump = f.dump().unwrap().into_items();
        for key in ["src", "preview"] {
            let encoded = dump
                .iter()
                .filter_map(|i| i.props.as_ref()?.get(Key::wire(key))?.as_text())
                .filter(|v| v.starts_with("data:"))
                .count();
            assert_eq!(encoded, 1);
        }
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(&dump, mode)
            .unwrap();
        let f = replay.file();
        assert_eq!(get(f, "/slide[1]/shape[1]", "zorder"), "2");
        let changed = f
            .set(
                "/slide[1]/model3d[width=10cm]",
                wire_entries(["rotx=0", "height=6cm"]),
            )
            .unwrap();
        assert_eq!(changed.query("model3d[height=6cm]").unwrap().count(), 8);
        let one_less = changed.remove(FIRST).unwrap();
        assert_eq!(one_less.query("model3d").unwrap().count(), 7);
        assert_eq!(get(&one_less, FIRST, "rotation"), "0,50,0");
    }
}
