use super::{File, RECT, SHADE, gradient, source, wire_entries};
use litchi_ops::{
    Code,
    batch::{self, Options, Unsupported},
};

fn value(file: &File, key: &str) -> Option<String> {
    file.get(RECT)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

#[test]
fn unsupported_shades_leave_supported_assignments_in_warning_mode() {
    let file = source();
    for input in [
        "FF0000-00FF00-0000FF-angle=45.5",
        "radial:FF0000-0000FF",
        "FF0000-0000FF-450",
        "FF0000@10,0000FF@90",
        "linear;ABC;DEF;32.5",
    ] {
        let json = format!(
            r#"[{{"command":"set","path":"{RECT}","props":{{"gradient":"{input}","name":"Q"}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let error = file.apply(&items[0]).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("gradient"));
        let result = file
            .batch_with(&items, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(value(result.file(), "name").as_deref(), Some("Q"));
        assert_eq!(value(result.file(), "fill"), value(&file, "fill"));
    }
}

#[test]
fn clearing_and_replacing_gradients_removes_the_old_shade() {
    let shaded = source().set(RECT, wire_entries(&[SHADE][..])).unwrap();
    for clear in ["fill=none", "gradient=none", "fill=00FF00"] {
        let cleared = shaded.set(RECT, wire_entries(&[clear][..])).unwrap();
        assert_eq!(gradient(&cleared, RECT), None);
        let bytes = cleared.to_bytes().unwrap();
        assert!(
            cleared
                .set(RECT, wire_entries(&[clear][..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        let solid = cleared
            .set(RECT, wire_entries(&["fill=00FF00"][..]))
            .unwrap();
        assert_eq!(value(&solid, "fill").as_deref(), Some("#00FF00"));
        assert!(
            solid
                .set(RECT, wire_entries(&["gradient=none"][..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == solid.to_bytes().unwrap()
        );
    }
    for props in [
        ["fill=00FF00", "gradient=none"],
        ["gradient=none", "fill=00FF00"],
    ] {
        let solid = shaded.set(RECT, wire_entries(&props[..])).unwrap();
        assert_eq!(value(&solid, "fill").as_deref(), Some("#00FF00"));
    }
}

#[test]
fn one_transparent_end_is_neither_a_uniform_opacity_nor_a_plain_shade() {
    let mut bytes = source()
        .set(RECT, wire_entries(&[SHADE][..]))
        .unwrap()
        .to_bytes()
        .unwrap();
    // The fillBackOpacity descriptor immediately precedes fillAngle.
    let at = bytes
        .windows(8)
        .rposition(|b| b == [0x84, 1, 0, 0, 1, 0, 0x8b, 1])
        .unwrap();
    bytes[at + 4] = 0;
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert_eq!(gradient(&file, RECT), None);
    assert_eq!(value(&file, "opacity"), None);
    let err = file
        .set(
            RECT,
            wire_entries(&["gradient=linear;F01852;041BD3;90"][..]),
        )
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("gradient"));
    assert!(err.message().contains("opacities"));
    assert!(file.to_bytes().unwrap() == bytes);
    // The foreground already has the requested value, the background does not.
    let fields = ["opacity=100%"];
    let opaque = file.set(RECT, wire_entries(&fields[..])).unwrap();
    assert_eq!(value(&opaque, "opacity").as_deref(), Some("100%"));
    assert!(gradient(&opaque, RECT).is_some());
    assert!(opaque.to_bytes().unwrap() != bytes);
    assert!(
        opaque
            .set(RECT, wire_entries(&fields[..]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == opaque.to_bytes().unwrap()
    );
    let solid = file.set(RECT, wire_entries(&["fill=114488"][..])).unwrap();
    assert_eq!(value(&solid, "fill").as_deref(), Some("#114488"));
}

#[test]
fn paired_gradient_and_opacity_writes_compare_both_attributes() {
    let file = source();
    let apply = |file: &File| {
        file.edit(|edit| {
            edit.set(RECT, wire_entries(&["opacity=50%", SHADE][..]))?;
            edit.set(super::ELLIPSE, wire_entries(&[SHADE, "opacity=75%"][..]))
        })
        .unwrap()
    };
    let edited = apply(&file);
    assert!(apply(edited.file()).patch().is_noop());
    assert_eq!(value(edited.file(), "opacity").as_deref(), Some("50%"));
    let changed = edited
        .file()
        .edit(|edit| edit.set(RECT, wire_entries(&[SHADE, "opacity=75%"][..])))
        .unwrap();
    assert_eq!(value(changed.file(), "opacity").as_deref(), Some("75%"));
    assert_eq!(
        gradient(changed.file(), RECT),
        gradient(edited.file(), RECT)
    );
}

#[test]
fn warning_batch_can_replace_a_gradient_with_a_solid_fill() {
    let items = batch::from_bytes(
        br#"[
      {"command":"set","path":"/slide[1]/shape[3]","props":{"gradient":"FF0000-0000FF-0"}},
      {"command":"set","path":"/slide[1]/shape[3]","props":{"fill":"00FF00"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let edited = source()
        .batch_with(&items, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(value(edited.file(), "fill").as_deref(), Some("#00FF00"));
    assert!(gradient(edited.file(), RECT).is_none());
}

#[test]
fn a_master_stop_list_precludes_a_two_endpoint_projection() {
    let mut bytes =
        include_bytes!("../../../../test-data/poi/test-data/slideshow/41246-1.ppt").to_vec();
    // Reuse equal-length FOPT records so that the compound-file chains and
    // presentation persist offsets need no changes.
    let start = |prefix: &[u8]| {
        bytes
            .windows(prefix.len())
            .position(|w| w == prefix)
            .unwrap()
    };
    let master = start(&[
        0xc3, 0, 11, 240, 72, 0, 0, 0, 127, 0, 1, 0, 5, 0, 128, 0, 248, 60, 32, 5,
    ]);
    let shape = start(&[0x73, 0, 11, 240, 42, 0, 0, 0, 0x44, 1, 4, 0, 0, 0, 0x7f, 1]);
    bytes[shape + 22] = 16;
    bytes[shape + 44..shape + 50].copy_from_slice(&[1, 3, 1, 4, 0, 0]); // hspMaster = 1025
    bytes[master] = 0x73;
    let mut body = Vec::new();
    for (id, value) in [
        (0x180u16, 7u32),
        (0x181, 255),
        (0x183, 0xff0000),
        (0x18b, 90 << 16),
        (0x18c, 100),
        (0xc197, 30),
        (0x1bf, 0x100010),
    ] {
        body.extend(id.to_le_bytes());
        body.extend(value.to_le_bytes());
    }
    body.extend([3, 0, 3, 0, 8, 0]);
    for value in [255u32, 0, 0xff00, 32768, 0xff0000, 65536] {
        body.extend(value.to_le_bytes());
    }
    bytes[master + 8..master + 80].copy_from_slice(&body);
    let path = "/slide[18]/shape[5]";
    let inherited = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert!(gradient(&inherited, path).is_none());
    assert!(
        inherited
            .get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .any(|p| p.key() == "opacity" && p.value().to_string() == "100%")
    );
    // With the same payload in an unrelated complex field the two master
    // colors and the angle are sufficient.
    bytes[master + 38] = 0x9d;
    assert_eq!(
        gradient(&litchi_ops::open_bytes(bytes).unwrap(), path).as_deref(),
        Some("linear;FF0000;0000FF;0")
    );
}
