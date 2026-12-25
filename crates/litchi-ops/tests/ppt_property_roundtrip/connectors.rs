use super::{CONNECTORS, Code, SHAPES, open, props, same, set, wire_entries};

#[test]
fn attached_connector_refuses_layout_changes_but_keeps_line_formatting() {
    // Keep the slide extent fixed. Trade the background shape's optional
    // property table for a solver binding the first line to the other two.
    let mut bytes = open(CONNECTORS).to_bytes().unwrap();
    let bg = [
        15, 0, 4, 240, 72, 0, 0, 0, 18, 0, 10, 240, 8, 0, 0, 0, 1, 8, 0, 0,
    ];
    let i = bytes.windows(bg.len()).position(|w| w == bg).unwrap();
    bytes[i + 4] = 16;
    let solver: [u32; 14] = [
        0xf005002f, 48, 0xf0120001, 24, 1, 2051, 2052, 2050, 0, 1, 0xf0140000, 8, 2, 2051,
    ];
    for (word, field) in solver.iter().zip(bytes[i + 24..i + 80].chunks_exact_mut(4)) {
        field.copy_from_slice(&word.to_le_bytes());
    }
    let f = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let p = "/slide[1]/connector[1]";
    let before = props(&f, p);
    for (key, value) in [
        ("id", "2050"),
        ("startShape", "2051"),
        ("endShape", "2052"),
        ("startIdx", "0"),
        ("endIdx", "1"),
    ] {
        assert_eq!(before[key], value);
    }
    for request in [
        &[
            "x=22pt",
            "y=66pt",
            "width=120pt",
            "height=40pt",
            "rotation=0",
        ][..],
        &["rotation=30"],
        &["flipV=true"],
        &["flipH=true"],
        &["color=#DE1012", "x=100pt"],
    ] {
        let err = f.set(p, wire_entries(request)).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty, "{request:?} {err}");
        let key = err.property_wire().unwrap();
        assert!(request.iter().any(|entry| entry.starts_with(key)), "{key}");
        assert_eq!(f.to_bytes().unwrap(), bytes);
    }
    same(&f, p, &[&format!("x={}", before["x"])]);
    let changed = set(&f, p, &["color=#DE1012", "lineWidth=5pt"]);
    assert_eq!(props(&changed, p)["color"], "#DE1012");
    assert_eq!(props(&changed, p)["x"], before["x"]);
    let free = set(&open(CONNECTORS), p, &["x=22pt"]);
    assert_eq!(props(&free, p)["x"], "22pt");

    // A solver entry can outlive one or both connections. Shape ID zero
    // leaves the corresponding endpoint free, regardless of its site ID.
    for (start, end) in [(0u32, 2052u32), (2051, 0), (0, 0)] {
        bytes[i + 44..i + 48].copy_from_slice(&start.to_le_bytes());
        bytes[i + 48..i + 52].copy_from_slice(&end.to_le_bytes());
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let attached = props(&file, p);
        assert_eq!(attached.contains_key("startIdx"), start != 0);
        assert_eq!(attached.contains_key("endShape"), end != 0);
        if start == 0 && end == 0 {
            let changed = set(
                &file,
                p,
                &["x=22pt", "y=66pt", "width=120pt", "height=40pt"],
            );
            assert_eq!(props(&changed, p)["x"], "22pt");
        } else {
            let err = file.set(p, wire_entries(&["x=22pt"][..])).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("x"));
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn adds_unattached_connectors_with_strokes_and_generated_ids() {
    use litchi_ops::{Key, NewNode};
    let file = open(SHAPES);
    let authored = |preset, height| {
        NewNode::wire("connector")
            .prop(Key::wire("shape"), preset)
            .prop(Key::wire("x"), "24pt")
            .prop(Key::wire("y"), "36pt")
            .prop(Key::wire("width"), "144pt")
            .prop(Key::wire("height"), height)
            .prop(Key::wire("name"), "Link")
            .prop(Key::wire("lineWidth"), "2pt")
            .prop(Key::wire("lineDash"), "lgDash")
            .prop(Key::wire("tailEnd"), "triangle")
            .prop(Key::wire("color"), "889900")
    };
    let first = file
        .edit(|edit| {
            edit.add("/slide[1]", authored("straight", "0pt"))?;
            Ok(())
        })
        .unwrap();
    assert!(
        first
            .patch()
            .inverse()
            .apply(first.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == file.to_bytes().unwrap()
    );
    let next = first
        .file()
        .add("/slide[1]", authored("elbow", "72pt"))
        .unwrap();
    let reopened = litchi_ops::open_bytes(next.file.to_bytes().unwrap()).unwrap();
    assert_eq!(next.path.to_string(), "/slide[1]/connector[2]");
    let first = props(&reopened, "/slide[1]/connector[1]");
    let second = props(&reopened, "/slide[1]/connector[2]");
    assert_ne!(first["id"], second["id"]);
    assert_eq!(first["shape"], "straightConnector1");
    assert_eq!(second["shape"], "bentConnector3");
    for got in [first, second] {
        assert_eq!(got["name"], "Link");
        assert_eq!(got["color"], "#889900");
        assert_eq!(got["lineDash"], "lgDash");
        assert_eq!(got["tailEnd"], "triangle");
        assert!(!got.contains_key("startShape"));
    }
    assert!(
        file.add(
            "/slide[1]",
            authored("straight", "1pt").prop(Key::wire("from"), "123")
        )
        .is_err()
    );
}

fn boxes() -> litchi_ops::File {
    use litchi_ops::{Key, NewNode};
    let file = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let mut file = file.add("/", NewNode::wire("slide")).unwrap().file;
    for (x, y, name) in [("20pt", "10pt", "Left"), ("200pt", "60pt", "Right")] {
        file = file
            .add(
                "/slide[1]",
                NewNode::wire("shape")
                    .prop(Key::wire("name"), name)
                    .prop(Key::wire("x"), x)
                    .prop(Key::wire("y"), y)
                    .prop(Key::wire("width"), "40pt")
                    .prop(Key::wire("height"), "20pt"),
            )
            .unwrap()
            .file;
    }
    file
}

const LINK: &str = "/slide[1]/connector[1]";

#[test]
fn attached_ends_follow_moves_resizes_swaps_and_removal() {
    use litchi_ops::{Key, NewNode};
    let file = boxes();
    let add = file
        .edit(|e| {
            e.add(
                "/slide[1]",
                NewNode::wire("connection")
                    .prop(Key::wire("from"), "/slide[1]/shape[@name=Left]")
                    .prop(Key::wire("to"), "2")
                    .prop(Key::wire("shape"), "curve")
                    .prop(Key::wire("line.width"), "2pt")
                    .prop(Key::wire("tailEnd"), "arrow"),
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        add.patch()
            .inverse()
            .apply(add.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let file = litchi_ops::open_bytes(add.file().to_bytes().unwrap()).unwrap();
    let original = props(&file, LINK);
    for (key, expected) in [
        ("startIdx", "3"),
        ("endIdx", "1"),
        ("x", "60pt"),
        ("y", "20pt"),
        ("width", "140pt"),
        ("height", "50pt"),
        ("shape", "curvedConnector3"),
        ("tailEnd", "arrow"),
    ] {
        assert_eq!(original[key], expected, "{key}");
    }
    same(&file, LINK, &["shape=curve", "fromIdx=3", "endSide=left"]);
    let moved = set(&file, "/slide[1]/shape[1]", &["x=30pt", "width=60pt"]);
    assert_eq!(props(&moved, LINK)["width"], "110pt");
    let flipped = set(
        &moved,
        LINK,
        &[
            "to=1",
            "from=2",
            "startSide=left",
            "toSide=right",
            "shape=elbow",
        ],
    );
    let values = props(&flipped, LINK);
    assert_eq!(values["startShape"], original["endShape"]);
    assert_eq!(values["endShape"], original["startShape"]);
    assert_eq!(values["flipH"], "true");
    assert_eq!(values["flipV"], "true");
    assert_eq!(values["shape"], "bentConnector3");
    same(
        &flipped,
        LINK,
        &["from=2", "to=1", "shape=elbow", "fromIdx=1", "toIdx=3"],
    );
    let free = set(&flipped, LINK, &["from=clear"]);
    assert!(!props(&free, LINK).contains_key("startShape"));
    let moved = set(&free, "/slide[1]/shape[1]", &["y=30pt"]);
    assert_eq!(props(&moved, LINK)["height"], "30pt");
    let removed = moved.remove("/slide[1]/shape[1]").unwrap();
    assert!(!props(&removed, LINK).contains_key("endShape"));
    let removed = removed.remove(LINK).unwrap();
    assert!(removed.get(LINK).is_err());
}

#[test]
fn site_conflicts_and_detached_sites_name_the_requested_key() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, BatchMode, NewNode, Props};
    let file = boxes()
        .add("/slide[1]", NewNode::wire("connector"))
        .unwrap()
        .file;
    let options = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [("StartSide", "top"), ("TOidx", "1")] {
        let mut item = BatchItem::new("set");
        item.path = Some(LINK.into());
        item.props = Some(Props::from_wire([(key, value), ("color", "#AABBCC")]));
        assert_eq!(
            file.apply(&item).unwrap_err().code(),
            Code::UnsupportedProperty
        );
        let change = file.apply_with(&item, &options).unwrap();
        assert_eq!(change.value().warnings[0].property_wire(), Some(key));
        assert_eq!(props(change.file(), LINK)["color"], "#AABBCC");
    }
    for request in [
        &["from=1", "fromSide=left", "fromIdx=1"][..],
        &["fromIdx=1", "startSide=left", "from=1"],
    ] {
        assert_eq!(
            file.set(LINK, wire_entries(request)).unwrap_err().code(),
            Code::UnsupportedProperty
        );
    }
    let first = set(
        &file,
        LINK,
        &["from=1", "fromSide=right", "to=2", "toSide=left"],
    );
    for (key, next, original) in [
        ("fromIdx", "0", "3"),
        ("toIdx", "2", "1"),
        ("fromSide", "top", "right"),
        ("toSide", "bottom", "left"),
        ("shape", "curve", "straight"),
    ] {
        let items = [next, original].map(|v| {
            let mut item = BatchItem::new("set");
            item.path = Some(LINK.into());
            item.props = Some(Props::from_wire([(key, v)]));
            item
        });
        let result = first.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(props(result.file(), LINK), props(&first, LINK), "{key}");
    }
}

#[test]
fn connectors_use_the_child_coordinates_of_a_powerpoint_group() {
    use litchi_ops::{Key, NewNode};
    let file = open(super::VISUAL);
    let page = "/slide[5]";
    let path = "/slide[5]/connector[1]";
    let reference = props(&file, "/slide[5]/group[1]/connector[1]");
    let linked = file
        .add(
            page,
            NewNode::wire("connector")
                .prop(Key::wire("shape"), "elbow")
                .prop(Key::wire("from"), "/slide[5]/group[1]/shape[1]")
                .prop(Key::wire("to"), "/slide[5]/group[1]/shape[2]"),
        )
        .unwrap()
        .file;
    let frame = props(&linked, path);
    for key in ["x", "y", "width", "height", "shape"] {
        assert_eq!(frame[key], reference[key], "{key}");
    }
    assert_eq!(frame["startIdx"], "3");
    assert_eq!(frame["endIdx"], "2");
    let scaled = set(&linked, "/slide[5]/group[1]", &["x=0pt", "width=12.7cm"]);
    let frame = props(&scaled, path);
    assert_eq!(frame["x"], "3.81cm");
    assert_eq!(frame["width"], "5.08cm");
    assert_eq!(frame["height"], reference["height"]);
}

#[test]
fn unrelated_animations_do_not_block_the_removal_of_a_connector() {
    use litchi_ops::{Key, NewNode};
    for name in ["45543.ppt", "44770.ppt", "datetime.ppt"] {
        let file = open(&format!("poi/test-data/slideshow/{name}"));
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("connector").prop(Key::wire("width"), "72pt"),
            )
            .unwrap();
        let path = added.path.to_string();
        let removed = added.file.remove(path.as_str()).unwrap();
        assert!(removed.get(path.as_str()).is_err(), "{name}");
        assert_eq!(
            removed.query("shape").unwrap().count(),
            file.query("shape").unwrap().count(),
            "{name}"
        );
    }
    // The timing of the slide names this shape.
    let file = open("unified-ops/ppt-lazy-native-fixture.ppt");
    let error = file.remove("/slide[1]/shape[2]").unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let mut source = std::error::Error::source(&error);
    let mut reason = String::new();
    while let Some(e) = source {
        reason.push_str(&e.to_string());
        source = e.source();
    }
    assert!(reason.contains("animations"), "{reason}");
}
