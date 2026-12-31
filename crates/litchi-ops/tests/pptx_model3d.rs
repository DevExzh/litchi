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
    let fresh = blank.apply(model()).unwrap();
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
    let f = new().apply(model()).unwrap().into_file();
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
    shape.props = Some(Props::from_wire([
        ("text", "Caption"),
        ("width", "4cm"),
        ("height", "2cm"),
    ]));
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

fn rewrite_slide(file: &File, change: impl FnOnce(&str) -> String) -> File {
    use litchi_opc::{OpcPackage, PackURI};
    let bytes = file.to_bytes().unwrap();
    let mut package = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let part = package
        .get_part_mut(&PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    part.set_blob(change(std::str::from_utf8(part.blob()).unwrap()).into_bytes());
    let mut bytes = vec![];
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

#[test]
fn omitted_angles_and_a_damaged_raster_do_not_hide_a_later_model() {
    let file = new()
        .batch([model(), model()], BatchMode::Atomic)
        .unwrap()
        .into_file();
    let damaged = rewrite_slide(&file, |s| {
        let from = s.find("<m:rot ").unwrap();
        let to = s[from..].find("/>").unwrap() + from + 2;
        let mut xml = s.to_owned();
        xml.replace_range(from..to, "");
        xml.replacen("<m:blip r:embed=", "<m:blip data=", 1)
    });
    assert_eq!(get(&damaged, FIRST, "rotation"), "0,0,0");
    let changed = damaged.set(FIRST, wire_entries(["roty=10"])).unwrap();
    assert_eq!(get(&changed, FIRST, "rotation"), "0,10,0");
    let dump = changed.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.property_wire() == Some("model3d"))
    );
    let items = dump.into_items();
    for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(&items, mode)
            .unwrap();
        assert_eq!(get(replay.file(), FIRST, "rotation"), "15,50,0");
    }
}

#[path = "pptx_model3d/glb.rs"]
mod glb;

#[test]
fn model_alt_text_tracks_both_representations_and_replays() {
    let real = litchi_ops::open(REAL).unwrap();
    let six = "/slide[6]/model3d[1]";
    let original = get(&real, six, "alt");
    assert!(original.contains("synthetic colored triangle"));
    let alt = "A & B <triangle>";
    let fresh = new()
        .add(
            SLIDE,
            NewNode::wire("model3d")
                .prop(Key::wire("src"), GLB)
                .prop(Key::wire("alt"), alt),
        )
        .unwrap()
        .file;
    for (file, path, text) in [(&real, six, original.as_str()), (&fresh, FIRST, alt)] {
        assert_eq!(get(file, path, "alt"), text);
        assert_eq!(get(file, &path.replace("model3d", "picture"), "alt"), text);
        let same = file.set(path, Props::from_wire([("alt", text)])).unwrap();
        assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
        let changed = file
            .edit(|e| e.set(path, Props::from_wire([("alt", "Another")])))
            .unwrap();
        assert_eq!(
            changed
                .file()
                .query("model3d[alt=Another]")
                .unwrap()
                .count(),
            1
        );
        assert_eq!(
            get(changed.file(), &path.replace("model3d", "picture"), "alt"),
            "Another"
        );
        assert!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = litchi_ops::create(FileFormat::Pptx)
                .unwrap()
                .batch(file.dump().unwrap().into_items(), mode)
                .unwrap();
            assert_eq!(get(replay.file(), path, "alt"), text);
        }
    }
    let fallback = rewrite_slide(&fresh, |s| s.replacen("descr=", "other=", 1));
    assert_eq!(get(&fallback, FIRST, "alt"), alt);
    let fixed = fallback
        .set(FIRST, Props::from_wire([("alt", alt)]))
        .unwrap();
    assert!(fixed.to_bytes().unwrap() != fallback.to_bytes().unwrap());
}
