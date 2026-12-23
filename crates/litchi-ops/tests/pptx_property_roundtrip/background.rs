//! Background overrides and replay of existing slides.
use super::*;
use litchi_ops::BatchMode;

const PATH: &str = "/slide[1]";

fn blank() -> File {
    litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap()
}

fn with_fill(fill: &str) -> Vec<u8> {
    let deck = blank()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file;
    edit_part(&deck.to_bytes().unwrap(), SLIDE, |xml| {
        replace(
            xml,
            "<p:spTree",
            &format!("<p:bg><p:bgPr>{fill}<a:effectLst/></p:bgPr></p:bg><p:spTree"),
        )
    })
}

#[test]
fn no_fill_is_distinct_from_inheritance() {
    let bytes = with_fill("<a:noFill/>");
    assert_reapply(&bytes, PATH, "background");
    for file in owners(&bytes) {
        assert_eq!(value(&file, PATH, "background").as_deref(), Some("noFill"));
        let dump = file.dump().unwrap();
        assert_eq!(dump.warnings().len(), 1);
        blank().batch(dump.items(), BatchMode::Atomic).unwrap();
        let inherited = file
            .set(PATH, props! {Key::wire("background")=>"none"})
            .unwrap();
        assert!(!slide_xml(&inherited).contains("<p:bg>"));
        assert_eq!(value(&inherited, PATH, "background"), None);
    }
}

#[test]
fn stretched_image_keeps_offsets() {
    let rect = r#"<a:fillRect l="12000" t="3000"/>"#;
    let bytes = with_fill(&format!(
        "<a:blipFill><a:blip/><a:stretch>{rect}</a:stretch></a:blipFill>"
    ));
    assert_reapply(&bytes, PATH, "background.mode");
    for file in owners(&bytes) {
        assert_eq!(
            value(&file, PATH, "background.mode").as_deref(),
            Some("stretch")
        );
        let changed = file
            .set(
                PATH,
                props! {Key::wire("background.mode")=>"stretch",Key::wire("background.alpha")=>30},
            )
            .unwrap();
        assert!(slide_xml(&changed).contains(rect));
        assert_eq!(
            value(&changed, PATH, "background.alpha").as_deref(),
            Some("30")
        );
    }
}

#[test]
fn unrepresentable_colors_are_refused() {
    let bytes = fixture(SHAPES);
    let file = open_bytes(bytes.clone()).unwrap();
    for (path, key) in [
        (PATH, "background"),
        (SHAPE, "gradient"),
        (SHAPE, "lineGradient"),
    ] {
        for input in [
            "00FF0080-0000FF-45",
            "linear;#FF000080;0000FF;45",
            "80FF0000-0000FF",
            "80FF0000@0,FF0000@100,angle=40deg",
        ] {
            assert!(
                file.set(path, props! {Key::wire(key)=>input}).is_err(),
                "{key}={input}"
            );
        }
    }
    for input in ["phClr", "FF0000-phClr-45"] {
        assert!(
            file.set(PATH, props! {Key::wire("background")=>input})
                .is_err()
        );
    }
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn opaque_argb_stops_are_only_supported_on_shapes() {
    let file = open_bytes(fixture(SHAPES)).unwrap();
    for (argb, rgb) in [
        ("FFFF0000-FF0000FF-45", "FF0000-0000FF-45"),
        (
            "FF000080@0,FF0000@100,angle=40deg",
            "000080@0,FF0000@100,angle=40deg",
        ),
    ] {
        for key in ["gradient", "lineGradient"] {
            let set = |paint: &str| file.set(SHAPE, props! {Key::wire(key)=>paint}).unwrap();
            assert!(set(argb).to_bytes().unwrap() == set(rgb).to_bytes().unwrap());
        }
        assert!(
            file.set(PATH, props! {Key::wire("background")=>argb})
                .is_err()
        );
    }
}

#[test]
fn unscaled_gradient_replays_with_its_angle_and_scaling() {
    let bytes = with_fill(
        r#"<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="0"/></a:gradFill>"#,
    );
    let file = open_bytes(bytes.clone()).unwrap();
    let paint = value(&file, PATH, "background");
    assert_eq!(paint.as_deref(), Some("linear;FF0000;0000FF;45;scaled=0"));
    assert_reapply(&bytes, PATH, "background");
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty());
    let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(value(replay.file(), PATH, "background"), paint);
    assert!(slide_xml(replay.file()).contains(r#"scaled="0""#));
}

#[test]
fn alternate_transitions_keep_their_effects_and_share_advance_settings() {
    let bytes = fixture("microsoft-office/powerpoint/powerpoint-text-table.pptx");
    for file in owners(&bytes) {
        let changed = file
            .set(
                PATH,
                props! {Key::wire("advanceClick")=>false,Key::wire("advanceTime")=>4321},
            )
            .unwrap();
        let xml = slide_xml(&changed);
        assert_eq!(xml.matches(r#"advClick="0""#).count(), 2);
        assert_eq!(xml.matches(r#"advTm="4321""#).count(), 2);
        assert_eq!(xml.matches("<p:fade").count(), 2);
        assert!(xml.contains(r#"p14:dur="700""#));
        let cleared = changed
            .set(PATH, props! {Key::wire("advanceTime")=>"none"})
            .unwrap();
        let xml = slide_xml(&cleared);
        assert_eq!(xml.matches(r#"advClick="0""#).count(), 2);
        assert!(!xml.contains("advTm="));
    }
}

#[path = "background/warnings.rs"]
mod warnings;
