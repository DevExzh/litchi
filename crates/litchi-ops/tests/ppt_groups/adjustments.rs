use super::BatchMode;
use super::{File, Props};
use litchi_core::FileFormat;
use litchi_ppt::odraw::Native;
use litchi_ppt::writer::{Builder, ShapeOptions, ShapeProperties};

use std::io::Cursor;

fn stretched(kind: u16, adjust: Vec<i32>) -> File {
    let mut writer = Builder::new();
    let s = writer.add_slide().unwrap();
    writer
        .begin_group(s, 0, 0, 360, 120, 0, 0, 180 * 12700, 120 * 12700)
        .unwrap();
    writer
        .add_shape_with(
            s,
            ShapeProperties {
                width: 180 * 12700,
                height: 60 * 12700,
                adjust_values: adjust,
                ..Default::default()
            },
            ShapeOptions::new().officeart_type(Native::from_raw(kind)),
        )
        .unwrap();
    writer.add_textbox(s, 0, 60, 180, 60, "Body").unwrap();
    writer.end_group(s).unwrap();
    let mut buf = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut buf).unwrap();
    litchi_ops::open_bytes(buf.into_inner()).unwrap()
}

fn adjustment(file: &File, grouped: bool, index: u16) -> Option<i32> {
    let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = package.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let art = slide.officeart_drawing().unwrap().unwrap();
    let shape = &art.shapes()[0];
    let shape = if grouped { &shape.children()[0] } else { shape };
    shape
        .props()
        .get_int(litchi_ppt::odraw::prop::Id::from(327 + index))
}

#[test]
fn ungroup_converts_explicit_and_implicit_handles() {
    for (kind, adj, index, expected) in [
        (13, vec![18000], 0, 19800),
        (13, vec![], 0, 18900),
        (2, vec![2592], 0, 2592),
        (78, vec![14035, 5400, 19800], 2, 20700),
        (66, vec![3600], 0, 1800),
    ] {
        let src = stretched(kind, adj);
        let after = src
            .set(
                "/slide[1]/group[1]",
                Props::from_wire([("ungroup", "true")]),
            )
            .unwrap();
        assert_eq!(
            adjustment(&after, false, index),
            Some(expected),
            "kind {kind}"
        );
    }
}

#[test]
fn uncertain_adjustments_name_the_affected_drawing() {
    let src = stretched(203, vec![4500]);
    let before = src.to_bytes().unwrap();
    let dump = src.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("203") && w.message().contains("adjustment"))
    );
    assert!(
        !dump
            .items()
            .iter()
            .any(|it| it.kind.as_deref() == Some("group"))
    );
    let err = src
        .set(
            "/slide[1]/group[1]",
            Props::from_wire([("UnGroup", "true")]),
        )
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("UnGroup"));
    assert_eq!(before, src.to_bytes().unwrap());
    assert!(
        err.message().contains("203") && err.message().contains("adjustment"),
        "{err}"
    );
}

#[test]
fn replay_uses_the_same_adjustment_as_ungroup() {
    for (kind, original, expected) in [(13, 18000, 19800), (2, 2592, 2592), (66, 3600, 1800)] {
        let src = stretched(kind, vec![original]);
        let dump = src.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let copy = litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(
                adjustment(copy.file(), true, 0),
                Some(expected),
                "kind {kind}"
            );
        }
    }
}

#[test]
fn curved_arrow_second_handle_uses_the_rounded_first_handle() {
    let source = stretched(104, vec![])
        .set("/slide[1]/group[1]", Props::from_wire([("width", "378pt")]))
        .unwrap();
    let promoted = source
        .set(
            "/slide[1]/group[1]",
            Props::from_wire([("ungroup", "true")]),
        )
        .unwrap();
    assert_eq!(adjustment(&promoted, false, 0), Some(17486));
    assert_eq!(adjustment(&promoted, false, 1), Some(20572));
    let copy = litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .batch(source.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(adjustment(copy.file(), true, 1), Some(20572));
}

#[test]
fn stretched_newer_presets_keep_their_powerpoint_shape() {
    let bytes = include_bytes!("../../../../test-data/unified-ops/ppt-groups/preset-groups.ppt");
    let source = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let ungroup = || Props::from_wire([("UnGroup", "true")]);
    for slide in [1, 3] {
        let path = format!("/slide[{slide}]/group[1]");
        let err = source.set(&path, ungroup()).unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("UnGroup"));
        assert!(
            err.message().contains("Ring") && err.message().contains("PowerPoint"),
            "{err}"
        );
        assert!(!err.message().contains("OfficeArt"));
        assert_eq!(source.to_bytes().unwrap(), &bytes[..]);
    }
    for slide in [2, 4] {
        let path = format!("/slide[{slide}]/group[1]");
        source.set(&path, ungroup()).unwrap();
    }
    assert!(
        source
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("Ring"))
    );
}

#[test]
fn dump_locates_groups_it_cannot_rebuild() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/unified-ops/ppt-groups/preset-groups.ppt").to_vec(),
    )
    .unwrap();
    let dump = file.dump().unwrap();
    for slide in [1, 3, 4] {
        let path = format!("groups on /slide[{slide}]");
        assert!(
            dump.warnings().iter().any(|w| w.message().contains(&path)),
            "{path}"
        );
    }
}
