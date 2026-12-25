//! Bevels, depth, material and lighting of a shape.
use super::shape_effects::{painted_shape, replay_paint};
use super::*;
use litchi_ops::PropValue::Null;

const VALUES: [(&str, &str, &str); 5] = [
    ("bevel", "circle", "coolSlant-8-4"),
    ("bevelBottom", "angle-3", "circle-0-1.5"),
    ("depth", "10", "0.00008"),
    ("lighting", "threePt", "brightRoom"),
    ("material", "metal", "legacyWireframe"),
];

/// The slide without the line break a rewritten part leaves out.
pub(super) fn content(file: &File) -> String {
    slide_xml(file).replace("\r\n", "")
}

#[test]
fn each_key_is_written_read_and_removed_again() {
    let bytes = fixture(SHAPES);
    for file in owners(&bytes) {
        let before = file.to_bytes().unwrap();
        for (key, first, second) in VALUES {
            let set = file.set(SHAPE, props! { Key::wire(key) => first }).unwrap();
            assert_eq!(value(&set, SHAPE, key).as_deref(), Some(first));
            assert_reapply(&set.to_bytes().unwrap(), SHAPE, key);
            let again = set.set(SHAPE, props! { Key::wire(key) => second }).unwrap();
            assert_eq!(value(&again, SHAPE, key).as_deref(), Some(second));
            for gone in [Null, "none".into()] {
                let removed = again.set(SHAPE, props! { Key::wire(key) => gone }).unwrap();
                assert_eq!(content(&removed), content(&file), "{key}");
            }
            let none = file
                .set(SHAPE, props! { Key::wire(key) => "none" })
                .unwrap();
            assert!(none.to_bytes().unwrap() == before, "{key}");
        }
    }
}

#[test]
fn the_markup_has_the_order_and_the_defaults_of_powerpoint() {
    let mut assigned = litchi_ops::Props::new();
    for (key, value, _) in VALUES.into_iter().rev() {
        assigned.push(Key::wire(key), value);
    }
    let file = painted_shape("<a:noFill/><a:extLst/>");
    let edited = file.set(SHAPE, assigned).unwrap();
    assert!(slide_xml(&edited).contains(concat!(
        r#"<a:noFill/><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>"#,
        r#"<a:sp3d extrusionH="127000" prstMaterial="metal"><a:bevelT/><a:bevelB w="38100" h="38100" prst="angle"/></a:sp3d><a:extLst/>"#
    )), "{}", slide_xml(&edited));
    let replayed = replay_paint(&edited, false);
    for (key, value, _) in VALUES {
        assert_eq!(super::value(&replayed, SHAPE, key).as_deref(), Some(value));
    }
}

#[test]
fn other_words_for_the_same_value_are_accepted() {
    for (key, input, expected) in [
        ("bevel", "CIRCLE;6pt;6pt", "circle"),
        ("bevel", "softround-4-4", "softRound-4"),
        ("depth", "0.5cm", "14.17323"),
        ("depth", "10pt", "10"),
        ("lighting", "3pt", "threePt"),
        ("lighting", "TWOPT", "twoPt"),
        ("material", "darkEdge", "dkEdge"),
        ("material", "wire", "legacyWireframe"),
        ("material", "softMetal", "softmetal"),
    ] {
        let file = painted_shape("");
        let edited = file.set(SHAPE, props! { Key::wire(key) => input }).unwrap();
        assert_eq!(
            value(&edited, SHAPE, key).as_deref(),
            Some(expected),
            "{input}"
        );
    }
    for (key, input) in [
        ("bevel", "round"),
        ("bevel", "circle--1"),
        ("bevel", "circle-1-1-1"),
        ("depth", "deep"),
        ("depth", "-1"),
        ("lighting", "bright"),
        ("material", "wood"),
    ] {
        let error = painted_shape("")
            .set(SHAPE, props! { Key::wire(key) => input })
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key}={input}");
        assert_eq!(error.property_wire(), Some(key));
    }
}

#[test]
fn an_edit_keeps_the_rest_of_the_scene() {
    let scene = r#"<a:scene3d><a:camera prst="isometricTopUp"/><a:lightRig rig="soft" dir="tl"><a:rot lat="0" lon="0" rev="600000"/></a:lightRig></a:scene3d><a:sp3d z="5" contourW="12700"><a:bevelT w="076200" prst="circle"/><a:contourClr><a:srgbClr val="00FF00"/></a:contourClr></a:sp3d>"#;
    let file = painted_shape(scene);
    let bytes = file.to_bytes().unwrap();
    assert_reapply(&bytes, SHAPE, "bevel");
    assert_reapply(&bytes, SHAPE, "lighting");
    let edited = file
        .set(
            SHAPE,
            props! { Key::wire("lighting") => "harsh", Key::wire("depth") => "1" },
        )
        .unwrap();
    let xml = slide_xml(&edited);
    let expected = scene
        .replace(r#"rig="soft" dir="tl""#, r#"dir="tl" rig="harsh""#)
        .replace(
            r#"contourW="12700">"#,
            r#"contourW="12700" extrusionH="12700">"#,
        );
    assert!(xml.contains(&expected), "{xml}");
    let warned = replay_paint(&file, true);
    assert_eq!(value(&warned, SHAPE, "lighting").as_deref(), Some("soft"));
}

#[test]
fn a_light_rig_a_camera_needs_is_named_and_skipped() {
    use litchi_ops::{
        BatchItem, Props,
        batch::{Options, Unsupported},
    };
    let file = painted_shape(
        r#"<a:scene3d><a:camera prst="isometricTopUp"/><a:lightRig rig="soft" dir="t"/></a:scene3d>"#,
    );
    let mut item = BatchItem::new("set");
    item.path = Some(SHAPE.into());
    item.props = Some(Props::from_wire([
        ("LightRig", "none"),
        ("bevelTop", "slope"),
    ]));
    let error = file.apply(&item).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("LightRig"));
    let warn = Options::new().unsupported(Unsupported::Warn);
    let saved = file.apply_with(&item, &warn).unwrap();
    assert_eq!(saved.value().warnings[0].property_wire(), Some("LightRig"));
    assert_eq!(
        value(saved.file(), SHAPE, "bevel").as_deref(),
        Some("slope")
    );
    assert_eq!(
        value(saved.file(), SHAPE, "lighting").as_deref(),
        Some("soft")
    );
}

#[test]
fn a_batch_returns_to_the_first_value() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    for (key, first, second) in VALUES {
        let start = painted_shape("")
            .set(SHAPE, props! { Key::wire(key) => first })
            .unwrap();
        let items: Vec<_> = [second, first]
            .into_iter()
            .map(|value| {
                let mut item = BatchItem::new("set");
                item.path = Some(SHAPE.into());
                item.props = Some(Props::from_wire([(key, value)]));
                item
            })
            .collect();
        let done = start.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(value(done.file(), SHAPE, key).as_deref(), Some(first));
    }
}

fn warped(body: &str) -> File {
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
        let start = xml.find("<a:bodyPr").unwrap();
        let end = start + xml[start..].find("</a:bodyPr>").unwrap() + "</a:bodyPr>".len();
        format!("{}{body}{}", &xml[..start], &xml[end..])
    });
    open_bytes(bytes).unwrap()
}

#[test]
fn a_text_warp_is_the_first_part_of_the_text_frame() {
    let body = r#"<a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr>"#;
    let file = warped(body);
    for (input, expected) in [
        ("wave", "textWave1"),
        ("ARCH", "textArchUp"),
        ("textInflate", "textInflate"),
        ("slantUp", "textSlantUp"),
    ] {
        let set = file
            .set(SHAPE, props! { Key::wire("wordArt") => input })
            .unwrap();
        assert_eq!(value(&set, SHAPE, "textWarp").as_deref(), Some(expected));
        assert!(slide_xml(&set).contains(&format!(
            r#"<a:bodyPr wrap="square"><a:prstTxWarp prst="{expected}"><a:avLst/></a:prstTxWarp><a:spAutoFit/></a:bodyPr>"#
        )));
        assert_reapply(&set.to_bytes().unwrap(), SHAPE, "textWarp");
        let back = set
            .set(SHAPE, props! { Key::wire("textWarp") => "none" })
            .unwrap();
        assert_eq!(content(&back), content(&file));
    }
    let error = file
        .set(SHAPE, props! { Key::wire("textWarp") => "spiral" })
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn another_text_warp_drops_the_adjustments_and_a_dump_names_them() {
    let warp = r#"<a:prstTxWarp prst="textWave1"><a:avLst><a:gd name="adj1" fmla="val 20000"/></a:avLst></a:prstTxWarp>"#;
    let file = warped(&format!("<a:bodyPr>{warp}</a:bodyPr>"));
    assert_reapply(&file.to_bytes().unwrap(), SHAPE, "textWarp");
    let count = |file: &File| {
        let dump = file.dump().unwrap();
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("shape paint"))
            .count()
    };
    let other = file
        .set(SHAPE, props! { Key::wire("textWarp") => "textWave2" })
        .unwrap();
    assert!(slide_xml(&other).contains(r#"prst="textWave2"><a:avLst/>"#));
    assert_eq!(count(&file), count(&other) + 1);
}
