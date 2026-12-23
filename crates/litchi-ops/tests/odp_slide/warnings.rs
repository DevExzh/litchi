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
    let data=FLAT.replace("<p:notes>", r#"<d:frame d:name="Pic"><d:image xlink:href="Pictures/test.png"/></d:frame><d:rect/><p:notes>"#);
    for file in presentations(&data) {
        for (path, key, value, expected) in [
            (FIRST, "transition", "bogus", Invalid),
            (FIRST, "transition", "morph", Skip),
            (FIRST, "background", "bogus", Invalid),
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
            check(commit.file(), FIRST, first.0, first.1);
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
        for (key, value) in [("Fill", "112233"), ("Opacity", "0.8")] {
            let cmd = item(SHAPE, &[(key, value), ("name", "New")]);
            let commit = file
                .apply_with(&cmd, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(commit.value().warnings[0].property_wire(), Some(key));
            check(commit.file(), SHAPE, "name", "New");
            check(commit.file(), SHAPE, "fill", "#123456");
        }
    }
}
