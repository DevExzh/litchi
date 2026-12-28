//! Main-sequence edits on an opened slide and on the result of earlier edits.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::props::wire_entries;
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, NewNode, OpenOptions, Props, SourceMode};

const SHAPE: &str = "/slide[1]/shape[1]";
const FIRST: &str = "/slide[1]/animation[1]";

fn deck() -> File {
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .prop(Key::wire("text"), "hello")
                .prop(Key::wire("width"), "4cm")
                .prop(Key::wire("height"), "2cm"),
        )
        .unwrap()
        .file
}

fn get(file: &File, path: &str, k: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == k)
        .unwrap_or_else(|| panic!("missing {k}"))
        .value()
        .to_string()
}

fn add(file: &File, target: &str, props: &[&str]) -> File {
    file.add(
        target,
        NewNode::wire("animation")
            .with_props(wire_entries(props))
            .unwrap(),
    )
    .unwrap()
    .file
}

#[test]
fn round_trip_edit_remove_and_undo() {
    let file = add(
        &deck(),
        SHAPE,
        &[
            "effect=fly",
            "class=exit",
            "direction=top",
            "duration=600",
            "delay=40",
            "repeat=2",
            "restart=whenNotActive",
            "autoReverse=true",
            "easein=10",
            "easeout=25",
        ],
    );
    let bytes = file.to_bytes().unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        assert_eq!(
            get(&file, "/slide[1]/shape[1]/animation[1]", "direction"),
            "up"
        );
        for (k, v) in [
            ("effect", "fly"),
            ("class", "exit"),
            ("presetId", "2"),
            ("direction", "up"),
            ("trigger", "onClick"),
            ("duration", "600"),
            ("delay", "40"),
            ("repeat", "2"),
            ("restart", "whenNotActive"),
            ("autoReverse", "true"),
            ("easein", "10"),
            ("easeout", "25"),
        ] {
            assert_eq!(get(&file, FIRST, k), v);
            let same = file.set(FIRST, Props::new().with(Key::wire(k), v)).unwrap();
            assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap(), "{k}");
        }
        let change = file
            .edit(|edit| {
                edit.set(FIRST, wire_entries(["duration=100", "effect=fade"]))?;
                edit.set(
                    FIRST,
                    wire_entries(["effect=fly", "direction=up", "duration=600"]),
                )?;
                edit.set(FIRST, wire_entries(["duration=800"]))
            })
            .unwrap();
        assert_eq!(get(change.file(), FIRST, "duration"), "800");
        assert_eq!(
            change
                .patch()
                .inverse()
                .apply(change.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let removed = file.remove(FIRST).unwrap();
        assert!(removed.get(FIRST).is_err());
        assert!(removed.get(SHAPE).is_ok());
        assert!(file.remove(SHAPE).unwrap().get(FIRST).is_err());
    }
}

#[test]
fn chain_targets_and_dump_replay() {
    let file = deck()
        .set(
            SHAPE,
            wire_entries([
                "text=one\ntwo",
                "animation=fade-entrance-400-with-delay=100",
            ]),
        )
        .unwrap();
    let file = add(
        &file,
        "/slide[1]/shape[1]/paragraph[2]",
        &[
            "class=motion",
            "path=arc",
            "direction=right",
            "trigger=afterPrevious",
            "delay=30",
        ],
    );
    let file = add(
        &file,
        SHAPE,
        &["class=emphasis", "effect=spin", "trigger=withPrevious"],
    );
    let file = add(
        &file,
        SHAPE,
        &["class=motion", "path=custom", "d=M 0 0 L 0.2 0.3"],
    );
    let dump = file.dump().unwrap();
    let replay = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(dump.into_items(), BatchMode::Atomic)
        .unwrap();
    for f in [&file, replay.file()] {
        assert_eq!(get(f, FIRST, "delay"), "100");
        assert_eq!(get(f, "/slide[1]/animation[2]", "trigger"), "afterPrevious");
        assert_eq!(get(f, "/slide[1]/animation[2]", "delay"), "30");
        assert_eq!(get(f, "/slide[1]/animation[3]", "effect"), "spin");
        assert_eq!(
            get(f, "/slide[1]/animation[4]", "motionPath"),
            "M 0 0 L 0.2 0.3 E"
        );
    }
}

#[test]
fn named_refusals_and_conflicts() {
    let file = add(&deck(), SHAPE, &["effect=appear"]);
    for values in [
        ["effect=fade", "presetId=1"],
        ["presetId=1", "effect=fade"],
        ["dur=400", "duration=400"],
        ["easein=51", "easeout=50"],
    ] {
        assert_eq!(
            file.set(FIRST, wire_entries(values)).unwrap_err().code(),
            Code::InvalidValue
        );
    }
    for (k, v, code) in [
        ("eFfect", "unknown", Code::UnsupportedProperty),
        ("chartBuild", "series", Code::UnsupportedProperty),
        ("delay", "-1", Code::InvalidValue),
    ] {
        let err = file
            .set(
                FIRST,
                Props::new()
                    .with(Key::wire(k), v)
                    .with(Key::wire("duration"), 300),
            )
            .unwrap_err();
        assert_eq!(err.code(), code);
        assert_eq!(err.property_wire(), Some(k));
    }
    assert_eq!(get(&file, FIRST, "duration"), "500");
}

#[test]
fn consecutive_effects_publish_in_order() {
    let mut item = BatchItem::new("add");
    item.path = Some(SHAPE.into());
    item.kind = Some("animation".into());
    item.props = Some(Props::new().with(Key::wire("effect"), "fade"));
    let batch = deck().batch(vec![item; 500], BatchMode::Atomic).unwrap();
    assert_eq!(
        get(batch.file(), "/slide[1]/animation[500]", "order"),
        "500"
    );
}

#[test]
fn power_point_paragraphs_and_fly_in() {
    for (bytes, effect) in [
        (
            include_bytes!(
                "../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.pptx"
            )
            .as_slice(),
            "appear",
        ),
        (
            include_bytes!(
                "../../../test-data/microsoft-office/powerpoint/powerpoint-master-motion.pptx"
            )
            .as_slice(),
            "fly",
        ),
    ] {
        let original = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let path = "/slide[2]/animation[1]";
        assert_eq!(get(&original, path, "effect"), effect);
        let next = original.set(path, wire_entries(["duration=800"])).unwrap();
        assert_eq!(get(&next, path, "duration"), "800");
        if effect == "appear" {
            assert_eq!(get(&next, "/slide[2]/animation[2]", "duration"), "1");
        } else {
            assert_eq!(get(&next, path, "direction"), "left");
        }
    }
}

#[test]
fn interactive_sequences_are_preserved() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/trigger.pptx");
    let f = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let before = f.to_bytes().unwrap();
    let err = f.set(FIRST, wire_entries(["DuR=777"])).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("DuR"));
    assert_eq!(f.to_bytes().unwrap(), before);
}

#[test]
fn native_copy_remaps_the_shape_target() {
    let file = add(&deck(), SHAPE, &["effect=wipe", "direction=left"]);
    let package = litchi_pptx::Package::from_reader(file.to_bytes().unwrap().as_slice()).unwrap();
    let source = package.opened_presentation().unwrap();
    let mut edit = source.edit();
    let copied = edit
        .transfer_shape(&source, 0usize, 0usize, 0usize)
        .unwrap();
    let saved = edit.commit().unwrap().into_parts().0.to_bytes().unwrap();
    let file = litchi_ops::open_bytes(saved).unwrap();
    assert_eq!(
        get(&file, "/slide[1]/shape[2]/animation[1]", "shapeId"),
        copied.to_string()
    );
    assert_eq!(get(&file, "/slide[1]/animation[2]", "effect"), "wipe");
}

#[test]
fn ink_behavior_accepts_a_timing_only_edit() {
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-ink-replay.pptx");
    let f = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let updated = f.set(FIRST, wire_entries(["DuR=400"])).unwrap();
    assert_eq!(get(&updated, FIRST, "duration"), "400");
    assert_eq!(get(&updated, FIRST, "presetId"), "63");
}

#[path = "pptx_animation/commands.rs"]
mod commands;
#[path = "pptx_animation/timing.rs"]
mod timing;

#[test]
fn custom_path_alias_reads_once_per_spelling_and_replays_once() {
    let a = "M 0 0 L 0.2 0.3 E";
    let b = "M 0 0 L 0.8 0.4 E";
    let file = add(
        &deck(),
        SHAPE,
        &["class=motion", "path=custom", "d=M 0 0 L 0.2 0.3"],
    );
    let file = add(&file, SHAPE, &["class=motion", "path=line"]);
    let bytes = file.to_bytes().unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        assert_eq!(get(&file, FIRST, "d"), a);
        assert_eq!(file.query("animation[d]").unwrap().count(), 1);
        assert_eq!(file.query("animation[motionPath]").unwrap().count(), 2);
        let set = |value| Props::new().with(Key::wire("d"), value);
        assert_eq!(file.set(FIRST, set(a)).unwrap().to_bytes().unwrap(), bytes);
        let changed = file.edit(|edit| edit.set(FIRST, set(b))).unwrap();
        assert_eq!(get(changed.file(), FIRST, "motionPath"), b);
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        assert_eq!(get(&file.remove(FIRST).unwrap(), FIRST, "path"), "line");
        for names in [["d", "motionPath"], ["motionPath", "d"]] {
            let props = Props::new()
                .with(Key::wire(names[0]), a)
                .with(Key::wire(names[1]), b);
            assert_eq!(
                file.set(FIRST, props).unwrap_err().code(),
                Code::InvalidValue
            );
        }
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(file.dump().unwrap().into_items(), mode)
            .unwrap();
        assert_eq!(get(replay.file(), FIRST, "d"), a);
        assert_eq!(get(replay.file(), "/slide[1]/animation[2]", "path"), "line");
    }
}
