//! When a fill or timing control cannot be written, warning mode still renames the owner.
use super::*;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, Props};

fn check(file: &File, path: &str, key: &str, input: &str, expected: Code) {
    let warn = Options::new().unsupported(Unsupported::Warn);
    for fields in [
        [("name", "zz"), (key, input)],
        [(key, input), ("name", "zz")],
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire(fields));
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.code(), expected, "{path} {key}={input}: {err}");
        let result = file.apply_with(&item, &warn);
        if expected != Code::UnsupportedProperty {
            assert_eq!(result.unwrap_err().code(), expected);
            continue;
        }
        assert_eq!(err.property_wire(), Some(key));
        let changed = result.unwrap();
        let warnings = &changed.value().warnings;
        assert_eq!(warnings.len(), 1);
        assert_eq!(warnings[0].property_wire(), Some(key));
        assert_eq!(warnings[0].code(), expected);
        assert_eq!(value(changed.file(), path, "name").as_deref(), Some("zz"));
        assert_eq!(value(changed.file(), path, key), value(file, path, key));
    }
}

#[test]
fn background_warnings_preserve_other_edits_on_all_owners() {
    let bytes = fixture(SHAPES);
    for file in owners(&bytes) {
        for path in [PATH, "/slidelayout[1]", "/slidemaster[1]"] {
            for (key, input) in [
                ("background", "radial:FF0000-0000FF"),
                ("background", "Radial:FF0000-0000FF"),
                ("background", "GRADIENT:RADIAL:FF0000-0000FF"),
                ("background", "noFill"),
                ("background", "image"),
                ("background", "phClr"),
                ("background", "path:FF0000-0000FF"),
                ("background", "accent1+lumMod50"),
                ("background", "accent1+lumMod50-FF0000-45"),
                ("background.mode", "center"),
                ("background.mode", "tile"),
                ("background.alpha", "50"),
                ("background.scale", "75"),
            ] {
                check(&file, path, key, input, Code::UnsupportedProperty);
            }
            check(&file, path, "background.scale", "0", Code::InvalidValue);
            check(&file, path, "background", "bad-paint", Code::InvalidValue);
            if path != PATH {
                check(&file, path, "advanceTime", "5", Code::UnsupportedProperty);
                check(
                    &file,
                    path,
                    "advanceClick",
                    "false",
                    Code::UnsupportedProperty,
                );
            }
        }
        check(&file, PATH, "advanceTime", "abc", Code::InvalidValue);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn missing_slide_layout_list_is_named() {
    let bytes = edit_part(&fixture(SHAPES), "/ppt/presentation.xml", |xml| {
        let start = xml.find("<p:sldMasterIdLst").unwrap();
        let end = xml.find("</p:sldMasterIdLst>").unwrap() + "</p:sldMasterIdLst>".len();
        format!("{}{}", &xml[..start], &xml[end..])
    });
    let file = open_bytes(bytes).unwrap();
    let err = file
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap_err();
    assert!(err.to_string().contains("layout"), "{err}");
}

#[test]
fn transition_warnings_only_skip_timing() {
    for extra in [
        "<p:sndAc><p:endSnd/></p:sndAc>",
        r#"<p:extLst><p:ext uri="urn:test"><q:future xmlns:q="urn:test"/></p:ext></p:extLst>"#,
    ] {
        let transition = format!(
            r#"<p:transition advTm="1234" advClick="1"><p:push dir="u"/>{extra}</p:transition>"#
        );
        let bytes = edit_part(&fixture(SHAPES), SLIDE, |xml| {
            replace(xml, "</p:sld>", &format!("{transition}</p:sld>"))
        });
        for file in owners(&bytes) {
            let dump = file.dump().unwrap();
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|w| w.property_wire() == Some("transition"))
                    .count(),
                1
            );
            check(&file, PATH, "advanceTime", "5", Code::UnsupportedProperty);
            check(
                &file,
                PATH,
                "advanceClick",
                "false",
                Code::UnsupportedProperty,
            );
            check(
                &file,
                PATH,
                "transition",
                "fade",
                Code::UnsupportedCapability,
            );
            assert!(file.to_bytes().unwrap() == bytes);
        }
        assert_reapply(&bytes, PATH, "advanceTime");
        assert_reapply(&bytes, PATH, "advanceClick");
    }
}

#[test]
fn reported_color_transforms_can_be_reapplied() {
    let bytes = with_fill(
        r#"<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:solidFill>"#,
    );
    for file in owners(&bytes) {
        assert_eq!(
            value(&file, PATH, "background").as_deref(),
            Some("accent1+lumMod50")
        );
        let changed = file
            .set(
                PATH,
                props! {Key::wire("background")=>"accent1+lumMod50", Key::wire("name")=>"zz"},
            )
            .unwrap();
        assert!(slide_xml(&changed).contains(r#"<a:lumMod val="50000"/>"#));
    }
    assert_reapply(&bytes, PATH, "background");
}

#[test]
fn placement_warning_keeps_valid_opacity() {
    let bytes = with_fill(r#"<a:solidFill><a:srgbClr val="112233"/></a:solidFill>"#);
    let file = open_bytes(bytes).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for fields in [
        [("background.mode", "tile"), ("background.alpha", "50")],
        [("background.alpha", "50"), ("background.mode", "tile")],
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(PATH.into());
        item.props = Some(Props::from_wire(fields));
        let changed = file.apply_with(&item, &warn).unwrap();
        assert_eq!(changed.value().warnings.len(), 1);
        assert_eq!(
            changed.value().warnings[0].property_wire(),
            Some("background.mode")
        );
        assert_eq!(
            value(changed.file(), PATH, "background.alpha").as_deref(),
            Some("50")
        );
    }
}
