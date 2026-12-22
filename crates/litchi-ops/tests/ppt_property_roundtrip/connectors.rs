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
        assert_eq!(err.code(), Code::UnsupportedCapability, "{request:?} {err}");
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
            assert_eq!(err.code(), Code::UnsupportedCapability);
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
