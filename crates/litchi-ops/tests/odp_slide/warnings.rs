//! Keep supported assignments in warning mode, including in grouped edits.
use super::{FIRST, FLAT, SECOND, check, presentations};
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Props,
    batch::{Options, Unsupported},
};

const PICTURE: &str = "/slide[1]/picture[1]";
const SHAPE: &str = "/slide[1]/shape[1]";

fn item<'a>(path: &'a str, fields: &[(&'a str, &'a str)]) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire(fields.iter().copied()));
    item
}

#[test]
fn warning_mode_preserves_only_supported_assignments() {
    use Code::{InvalidValue as Invalid, UnsupportedProperty as Skip};
    const LINE: &str = "/slide[1]/connector[1]";
    let data=FLAT.replace("<p:notes>", r#"<d:line svg:x1="0cm" svg:y1="0cm" svg:x2="4cm" svg:y2="4cm"/><d:frame d:name="Pic"><d:image xlink:href="Pictures/test.png"/></d:frame><d:rect/><p:notes>"#);
    for file in presentations(&data) {
        for (path, key, value, expected) in [
            (FIRST, "LayOut", "invalid layout", Invalid),
            (FIRST, "LayOut", "Missing", Skip),
            (SHAPE, "PlaceHolderType", "nonsense", Invalid),
            (SHAPE, "PlaceHolderType", "chart", Skip),
            ("/slide[1]/shape[2]", "PlaceholderType", "title", Skip),
            (FIRST, "transition", "bogus", Invalid),
            (FIRST, "transition", "morph", Skip),
            (FIRST, "transition", "fade-garbage", Invalid),
            (FIRST, "transition", "push-in", Invalid),
            (FIRST, "transition", "morph-garbage", Invalid),
            (FIRST, "transition", "fade-2147483648", Invalid),
            (FIRST, "Transition", "fade-thru-black", Skip),
            (FIRST, "transition", "fade-through-black", Skip),
            (FIRST, "transition", "fade-thruBlack", Skip),
            (FIRST, "transition", "fade-throughBlack", Skip),
            (FIRST, "transition", "fade-thrublk", Skip),
            (FIRST, "transition", "FADE-THRU-BLACK-MED", Skip),
            (FIRST, "transition", "fade-left", Skip),
            (FIRST, "transition", "dissolve-in", Skip),
            (FIRST, "transition", "wipe-med", Skip),
            (FIRST, "transition", "push-left-med", Skip),
            (FIRST, "transition", "split-h-out-medium", Skip),
            (FIRST, "background", "bogus", Invalid),
            (FIRST, "background", "FF0000@bad-0000FF", Invalid),
            (FIRST, "background", "FF0000@101-0000FF", Invalid),
            (FIRST, "background", "FF0000@-1-0000FF", Invalid),
            (FIRST, "background", "FF0000@30-0000FF", Skip),
            (FIRST, "background", "linear-FF0000-0000FF-90", Skip),
            (FIRST, "background", "gradient:LINEAR,red@20,blue,45", Skip),
            (FIRST, "Background", "FF0000-0000FF@75%", Skip),
            (
                FIRST,
                "background",
                "gradient:FF0000@0-0000FF@100-120",
                Skip,
            ),
            (
                FIRST,
                "background",
                "linear;FF0000@0;red@30;blue@100;45;scaled=0",
                Skip,
            ),
            (
                FIRST,
                "background",
                "accent1@20,accent2@90,angle=45deg",
                Skip,
            ),
            (FIRST, "Background", "accent1", Skip),
            (FIRST, "background", "80ff0000", Skip),
            (FIRST, "advanceTime", "-1", Invalid),
            (FIRST, "advanceTime", "5000000000", Invalid),
            (FIRST, "advanceTime", "x", Invalid),
            (FIRST, "advanceClick", "zz", Invalid),
            (FIRST, "hidden", "maybe", Invalid),
            (PICTURE, "opacity", "2", Skip),
            (PICTURE, "opacity", "50%", Skip),
            (PICTURE, "opacity", "101", Invalid),
            (PICTURE, "alt", " x ", Skip),
            (PICTURE, "Link", "slide[99]", Skip),
            (PICTURE, "link", "javascript:x", Invalid),
            (PICTURE, "link", "", Skip),
            (SHAPE, "link", "slide[99]", Skip),
            (SHAPE, "GrAdient", "linear;FF0000;00FF00;0000FF;90", Skip),
            (SHAPE, "GrAdient", "linear;FF0000;0000FF;90", Skip),
            (
                SHAPE,
                "GrAdient",
                "linear;FF0000;0000FF;90;border=101",
                Invalid,
            ),
            (SHAPE, "Gradient", "red@15-blue", Skip),
            (SHAPE, "Gradient", "red@120-blue", Invalid),
            (SHAPE, "Gradient", "linear;accent1;00FF00;45", Skip),
            (SHAPE, "Gradient", "radial;FF0000;00FF00;45", Skip),
            (SHAPE, "Gradient", "nonsense", Invalid),
            (SHAPE, "PATtern", "diagBrick", Skip),
            (SHAPE, "pattern", "bad", Invalid),
            (SHAPE, "FillRECT", "0,100,0,0", Skip),
            (SHAPE, "FillRECT", "0,0,0,0", Skip),
            (SHAPE, "FillRECT", "garbage", Invalid),
            (SHAPE, "ImageFill", "true", Skip),
            ("/slide[1]/group[1]", "UnGroup", "true", Skip),
            ("/slide[1]/group[1]", "UnGroup", "bad", Invalid),
            (LINE, "FromSide", "left", Skip),
            (LINE, "ToSide", "center", Skip),
            (LINE, "FromSide", "bad", Invalid),
            (LINE, "LiNeJoIn", "miter:5", Skip),
            (LINE, "Color", "accent1", Skip),
            (LINE, "Color", "#112233:2pt:dash", Skip),
            (LINE, "LineDash", "dash", Skip),
            (LINE, "LineDashPattern", "450%,200%", Skip),
            (LINE, "HeadEnd", "arrow", Skip),
            (LINE, "HeadEndWidth", "2pt", Skip),
            (LINE, "TailEndWidth", "-1pt", Invalid),
            (LINE, "LineDashPattern", "bad", Invalid),
            (LINE, "LineOpacity", "101%", Invalid),
            (SHAPE, "LineDash", "dash", Skip),
            (SHAPE, "HeadEnd", "oval", Skip),
            (SHAPE, "TailEnd", "stealth", Skip),
            (SHAPE, "LineColor", "accent1", Skip),
            (SHAPE, "LineDash", "bogus", Invalid),
            (SHAPE, "TailEnd", "bogus", Invalid),
            (PICTURE, "lineColor", "garbage", Invalid),
            (PICTURE, "lineJoin", "bogus", Invalid),
            (PICTURE, "LineOpacity", "50%", Skip),
            (SHAPE, "link", "file:///x", Invalid),
            (SHAPE, "link", "", Skip),
            ("/slide[1]/shape[2]", "link", "nextslide", Skip),
        ] {
            let case = format!("{path} {key}={value}");
            let cmd = item(path, &[("name", "N"), (key, value)]);
            let error = file.apply(&cmd).unwrap_err();
            assert_eq!(error.code(), expected, "{case}: {error}");
            assert_eq!(error.property_wire(), Some(key), "{case}");
            let warn = Options::new().unsupported(Unsupported::Warn);
            let single = file.apply_with(&cmd, &warn);
            if expected == Skip {
                let commit = single.unwrap();
                check(commit.file(), path, "name", "N");
                assert_eq!(commit.value().warnings[0].property_wire(), Some(key));
            } else {
                assert_eq!(single.unwrap_err().code(), expected);
            }
            let batch = [item(SECOND, &[("name", "Z")]), cmd];
            let atomic = file.batch_with(&batch, &warn);
            if expected == Skip {
                check(atomic.unwrap().file(), path, "name", "N");
            } else {
                assert_eq!(atomic.unwrap_err().item(), Some(1), "{case}");
            }
            let best = file
                .batch_with(&batch, &warn.mode(BatchMode::BestEffort))
                .unwrap();
            check(best.file(), SECOND, "name", "Z");
            if expected == Skip {
                check(best.file(), path, "name", "N");
                assert!(
                    matches!(&best.value()[1],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some(key))
                );
            } else {
                assert!(matches!(&best.value()[1], ItemResult::Failed(_)));
            }
        }
    }
}

#[test]
fn manual_and_timed_advance_refuse_the_conflicting_assignment() {
    for file in presentations(FLAT) {
        for (first, second) in [
            (("advanceTime", "5"), ("advanceClick", "true")),
            (("advanceClick", "true"), ("advanceTime", "5")),
            (("advanceClick", "false"), ("advanceTime", "none")),
            (("advanceTime", "none"), ("advanceClick", "false")),
        ] {
            let cmd = item(FIRST, &[first, ("name", "N"), second]);
            assert_eq!(
                file.apply(&cmd).unwrap_err().code(),
                Code::UnsupportedProperty
            );
            let commit = file
                .apply_with(&cmd, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(commit.value().warnings[0].property_wire(), Some(second.0));
            check(commit.file(), FIRST, "name", "N");
            check(
                commit.file(),
                FIRST,
                first.0,
                if first.1 == "none" { "0" } else { first.1 },
            );
        }
    }
}

#[test]
fn default_settings_do_not_require_a_style_binding() {
    let bytes = include_bytes!(
        "../../../../test-data/libreoffice-core/sd/qa/unit/data/draw-image-link.fodp"
    );
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let settings = item(
        FIRST,
        &[
            ("background", "none"),
            ("transition", "none"),
            ("hidden", "false"),
            ("advanceTime", "0"),
            ("advanceClick", "true"),
        ],
    );
    assert!(file.apply(&settings).unwrap().file().to_bytes().unwrap() == bytes);
    let cmd = item(FIRST, &[("name", "N"), ("Hidden", "true")]);
    let commit = file
        .apply_with(&cmd, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    check(commit.file(), FIRST, "name", "N");
    assert_eq!(commit.value().warnings[0].property_wire(), Some("Hidden"));
}

#[test]
fn clearing_the_timer_restores_manual_advance_and_preserves_the_effect() {
    use litchi_ops::{Key, PropValue, props};
    for file in presentations(FLAT) {
        for delay in [0, 2500] {
            let timed=file.set(FIRST,props!{Key::wire("transition")=>"fade",Key::wire("advanceClick")=>false,Key::wire("advanceTime")=>delay}).unwrap();
            for value in [
                PropValue::from("none"),
                "".into(),
                " fALSe ".into(),
                false.into(),
                PropValue::Null,
            ] {
                let mut cmd = item(FIRST, &[("name", "N")]);
                cmd.props
                    .as_mut()
                    .unwrap()
                    .push(Key::wire("AdvanceTime"), value);
                let cleared = timed.apply(&cmd).unwrap();
                let after = cleared.file();
                check(after, FIRST, "advanceTime", "0");
                check(after, FIRST, "advanceClick", "true");
                check(after, FIRST, "transition", "fade");
                check(after, FIRST, "name", "N");
                check(after, SECOND, "name", "Two");
                assert!(
                    after.apply(&cmd).unwrap().file().to_bytes().unwrap()
                        == after.to_bytes().unwrap()
                );
                assert!(
                    cleared
                        .patch()
                        .inverse()
                        .apply(after)
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == timed.to_bytes().unwrap()
                );
                let warn = Options::new().unsupported(Unsupported::Warn);
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let batch = timed
                        .batch_with(std::slice::from_ref(&cmd), &warn.mode(mode))
                        .unwrap();
                    check(batch.file(), FIRST, "advanceClick", "true");
                    check(batch.file(), FIRST, "advanceTime", "0");
                    check(batch.file(), FIRST, "name", "N");
                    assert!(
                        matches!(&batch.value()[0],ItemResult::Applied(a) if a.warnings.is_empty())
                    );
                }
            }
        }
    }
}

#[test]
fn skip_unavailable_crop_without_losing_the_picture_name() {
    let bytes = include_bytes!(
        "../../../../test-data/libreoffice-core/sd/qa/unit/data/draw-image-link.fodp"
    );
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let change = item(PICTURE, &[("name", "New"), ("crop.left", "1cm")]);
    let commit = file
        .apply_with(&change, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    check(commit.file(), PICTURE, "name", "New");
    assert_eq!(
        commit.value().warnings[0].property_wire(),
        Some("crop.left")
    );
}

#[test]
fn crop_errors_are_attributed_before_the_batch_is_committed() {
    let xml = FLAT.replace(
        "<p:notes>",
        r#"<d:frame d:name="Pic"><d:image xlink:href="Pictures/test.png"/></d:frame><p:notes>"#,
    );
    for file in presentations(&xml) {
        for (key, value, code) in [
            ("Crop.Top", "5%", Code::UnsupportedProperty),
            ("cropLeft", "10", Code::UnsupportedProperty),
            ("CROP", "1%,2%,3%,4%", Code::UnsupportedProperty),
            ("CrOp.Bottom", "101%", Code::InvalidValue),
            ("cropRight", "bad", Code::InvalidValue),
            ("crop", "1cm,2cm,3cm", Code::InvalidValue),
            ("crop", "10%,bad", Code::InvalidValue),
        ] {
            let command = item(PICTURE, &[(key, value), ("name", "N")]);
            let error = file.apply(&command).unwrap_err();
            assert_eq!(error.code(), code);
            assert_eq!(error.property_wire(), Some(key));
            let warnings = Options::new().unsupported(Unsupported::Warn);
            let one = file.apply_with(&command, &warnings);
            let batch = [item(SECOND, &[("name", "Z")]), command];
            let atomic = file.batch_with(&batch, &warnings);
            let best = file
                .batch_with(&batch, &warnings.mode(BatchMode::BestEffort))
                .unwrap();
            check(best.file(), SECOND, "name", "Z");
            if code == Code::UnsupportedProperty {
                let single = one.unwrap();
                check(single.file(), PICTURE, "name", "N");
                assert_eq!(single.value().warnings[0].property_wire(), Some(key));
                check(atomic.unwrap().file(), PICTURE, "name", "N");
                check(best.file(), PICTURE, "name", "N");
            } else {
                assert_eq!(one.unwrap_err().code(), code);
                assert_eq!(atomic.unwrap_err().item(), Some(1));
                check(best.file(), PICTURE, "name", "Pic");
            }
        }
    }
}

#[test]
fn paragraph_paint_can_mix_drawing_prefixes_on_one_element() {
    let source = FLAT
        .replace("</office:automatic-styles>", r##"
         <style:style style:name="G" style:family="graphic"><style:graphic-properties d:fill="solid" d:fill-color="#abcdef" d:opacity="60%"/></style:style>
         <style:style style:name="P" style:family="paragraph"><ext:graphic-properties xmlns:ext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:alias="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" alias:fill="solid" d:fill-color="#123456" d:opacity="40%"/></style:style>
         </office:automatic-styles>"##)
        .replace(r#"<d:frame p:class="title">"#,r#"<d:frame d:style-name="G" d:text-style-name="P">"#);
    for file in presentations(&source) {
        check(&file, SHAPE, "fill", "#123456");
        check(&file, SHAPE, "opacity", "0.4");
        let cmd = item(
            SHAPE,
            &[("Fill", "112233"), ("Opacity", "0.8"), ("name", "New")],
        );
        let changed = file.apply(&cmd).unwrap();
        check(changed.file(), SHAPE, "name", "New");
        check(changed.file(), SHAPE, "fill", "#112233");
        check(changed.file(), SHAPE, "opacity", "0.8");
    }
}

#[test]
fn an_unavailable_svg_prefix_does_not_block_a_name_or_a_solid_stroke() {
    let source = FLAT.replace(
        r#"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0""#,
        "",
    );
    for file in presentations(&source) {
        let cmd = item(
            SHAPE,
            &[
                ("name", "Kept"),
                ("LineWidth", "3pt"),
                ("lineDash", "solid"),
            ],
        );
        let warn = Options::new().unsupported(Unsupported::Warn);
        let edit = file.apply_with(&cmd, &warn).unwrap();
        assert_eq!(edit.value().warnings[0].property_wire(), Some("LineWidth"));
        check(edit.file(), SHAPE, "name", "Kept");
        check(edit.file(), SHAPE, "lineDash", "solid");
    }
}

#[test]
fn dump_checks_comment_elements_in_their_namespace() {
    for (body, expected) in [
        (
            r#"<annotation xmlns="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><text:p>A</text:p></annotation>"#,
            true,
        ),
        (
            r#"<u:annotation xmlns:u="http://openoffice.org/2009/office"/>"#,
            true,
        ),
        (r#"<u:annotation xmlns:u="urn:other"/>"#, false),
        (
            "<d:frame><d:text-box><text:p>word:annotation</text:p></d:text-box></d:frame>",
            false,
        ),
    ] {
        for file in presentations(&FLAT.replace("</d:page>", &format!("{body}</d:page>"))) {
            let dump = file.dump().unwrap();
            assert_eq!(
                dump.warnings()
                    .iter()
                    .any(|w| w.to_string().contains("comments on /slide[1]")),
                expected,
                "{body}"
            );
        }
    }
}
