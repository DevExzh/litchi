//! Wire aliases, replacement semantics and shared timing edits.
use super::*;

#[test]
fn shorthand_replaces_the_complete_chain_and_clears() {
    let f = add(
        &add(&deck(), SHAPE, &["effect=fly", "delay=900", "repeat=3"]),
        SHAPE,
        &["effect=fade-exit"],
    );
    for input in [
        ["animation=FADE-in-1000-Click", "name=Example"],
        ["name=Example", "animation=fade-in-1000-click"],
    ] {
        let changed = f.set(SHAPE, wire_entries(input)).unwrap();
        assert_eq!(get(&changed, FIRST, "delay"), "0");
        assert_eq!(get(&changed, FIRST, "duration"), "1000");
        assert_eq!(get(&changed, FIRST, "class"), "entrance");
        assert!(
            !changed
                .get(FIRST)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "repeat")
        );
        assert!(changed.get("/slide[1]/animation[2]").is_err());
        let changed = changed
            .set(SHAPE, wire_entries(["animation=fly-in-left-500-after"]))
            .unwrap();
        assert_eq!(get(&changed, FIRST, "trigger"), "afterPrevious");
        assert_eq!(get(&changed, FIRST, "direction"), "left");
        for v in ["animation=false", "animation=none"] {
            assert!(
                changed
                    .set(SHAPE, wire_entries([v]))
                    .unwrap()
                    .get(FIRST)
                    .is_err()
            );
        }
    }
}

#[test]
fn short_and_long_keys_share_validation() {
    let f = add(
        &deck(),
        SHAPE,
        &[
            "effect=fly-out",
            "trigger=with",
            "duration=0",
            "autoReverse=yes",
            "easing=30",
        ],
    );
    for (k, v) in [
        ("duration", "0"),
        ("class", "exit"),
        ("trigger", "withPrevious"),
        ("easein", "30"),
        ("easeout", "30"),
        ("autoReverse", "true"),
    ] {
        assert_eq!(get(&f, FIRST, k), v);
    }
    for values in [
        ["class=exit", "effect=fade-in"],
        ["effect=fade-in", "class=exit"],
        ["easein=1", "easing=1"],
        ["easing=1", "easein=1"],
    ] {
        assert_eq!(
            f.set(FIRST, wire_entries(values)).unwrap_err().code(),
            Code::InvalidValue
        );
    }
    let err = f
        .set(SHAPE, wire_entries(["AnImation=fade-garbage", "name=new"]))
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("AnImation"));
}

#[test]
fn alternating_slides_and_paragraphs_share_a_patch() {
    let f = deck()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
        .add(
            "/slide[2]",
            NewNode::wire("shape")
                .with_props(wire_entries(["text=two", "width=2cm", "height=1cm"]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let commands = (0..500).map(|i| {
        let mut item = BatchItem::new("add");
        item.parent = Some(format!("/slide[{}]/shape[1]/paragraph[1]", i % 2 + 1).into());
        item.kind = Some("animation".into());
        item.props = Some(Props::new().with(Key::wire("effect"), "fade"));
        item
    });
    let b = f.batch(commands, BatchMode::Atomic).unwrap();
    for slide in 1..=2 {
        assert_eq!(
            get(
                b.file(),
                &format!("/slide[{slide}]/animation[250]"),
                "order"
            ),
            "250"
        );
    }
    let dump = b.file().dump().unwrap();
    let replay = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(dump.into_items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        get(replay.file(), "/slide[2]/animation[250]", "effect"),
        "fade"
    );
}

#[test]
fn after_previous_reports_the_trigger_that_overflows() {
    let f = add(&deck(), SHAPE, &["duration=1000000", "repeat=100000"]);
    let e = f
        .add(
            SHAPE,
            NewNode::wire("animation")
                .with_props(wire_entries(["effect=fade", "TrIgGer=after"]))
                .unwrap(),
        )
        .unwrap_err();
    assert_eq!(e.code(), Code::UnsupportedProperty);
    assert_eq!(e.property_wire(), Some("TrIgGer"));
}

#[test]
fn shorthand_names_the_interactive_effects_it_cannot_replace() {
    let bytes = include_bytes!("../../../../test-data/ooxml/pptx/trigger.pptx");
    let original = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    // Also with a main effect that could be replaced.
    let mixed = add(&original, SHAPE, &["effect=fade"]);
    for file in [&original, &mixed] {
        let effects = file.query("animation").unwrap().count();
        for value in ["none", "false", "fade"] {
            let props = || {
                Props::new()
                    .with(Key::wire("AniMation"), value)
                    .with(Key::wire("name"), "renamed")
            };
            let e = file.set(SHAPE, props()).unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedProperty);
            assert_eq!(e.property_wire(), Some("AniMation"));

            let mut item = BatchItem::new("set");
            item.path = Some(SHAPE.into());
            item.props = Some(props());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = litchi_ops::batch::Options::new()
                    .mode(mode)
                    .unsupported(litchi_ops::batch::Unsupported::Warn);
                let change = file.batch_with(vec![item.clone()], &options).unwrap();
                assert_eq!(get(change.file(), SHAPE, "name"), "renamed");
                assert_eq!(change.file().query("animation").unwrap().count(), effects);
            }
        }
    }
}
