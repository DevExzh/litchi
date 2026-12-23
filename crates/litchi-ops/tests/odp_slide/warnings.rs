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
