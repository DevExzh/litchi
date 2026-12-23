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
    for (key, change) in [
        ("opacity", "opacity=100%"),
        ("gradient", "gradient=linear;F01852;041BD3;90"),
    ] {
        let err = file.set(RECT, wire_entries(&[change][..])).unwrap_err();
        assert_eq!(err.property_wire(), Some(key));
        assert!(err.message().contains("opacities"));
        assert!(file.to_bytes().unwrap() == bytes);
    }
    let solid = file.set(RECT, wire_entries(&["fill=114488"][..])).unwrap();
    assert_eq!(value(&solid, "fill").as_deref(), Some("#114488"));
}
