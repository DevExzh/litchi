use super::{layout::replay, open_bytes, prop, reopen};
use litchi_ops::{Key, Props, create};

const FIRST: &str = "/section[1]";

#[test]
fn section_layout_is_local_and_preserves_the_other_section() {
    let bytes = include_bytes!("../../../../test-data/poi/test-data/document/Bug53453Section.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let mut assignments = [
        ("pgBorders.left", "single;8;123456;2"),
        ("pgBorders.top", "double;12;FF0000;8"),
        ("pgBorders.offsetFrom", "page"),
        ("pgBorders.zOrder", "back"),
        ("pgBorders.display", "notFirstPage"),
        ("paperSrc.first", "2"),
        ("paperSrc.other", "4"),
        ("lineNumbers", "restartSection"),
        ("lineNumberCountBy", "4"),
        ("lineNumberDistance", "360"),
        ("textDirection", "tbRl"),
        ("formProt", "false"),
        ("footnotePr.pos", "beneath"),
        ("footnotePr.numFmt", "upperRoman"),
        ("footnotePr.numRestart", "eachPage"),
        ("endnotePr.numFmt", "lowerLetter"),
        ("endnotePr.numRestart", "eachSect"),
    ];
    for _ in 0..2 {
        assignments.reverse();
        let result = file
            .edit(|tx| {
                tx.set(FIRST, Props::from_wire(assignments))?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let saved = reopen(result.file());
        for (key, value) in assignments {
            assert_eq!(prop(&saved, FIRST, key).as_deref(), Some(value), "{key}");
            assert_eq!(
                prop(&saved, "/section[2]", key),
                prop(&file, "/section[2]", key),
                "{key}"
            );
        }
        assert_eq!(
            saved
                .set(FIRST, Props::from_wire(assignments))
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved.to_bytes().unwrap()
        );
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn section_edges_and_line_number_enabling_replay_without_duplicates() {
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let saved = reopen(
        &file
            .set(
                FIRST,
                Props::from_wire([
                    ("pgBorders", "box"),
                    ("lineNumbers", "page"),
                    ("lineNumberDistance", "200"),
                    ("formProt", "true"),
                ]),
            )
            .unwrap(),
    );
    let back = replay(&saved);
    assert_eq!(
        prop(&back, FIRST, "lineNumberCountBy").as_deref(),
        Some("1")
    );
    assert_eq!(
        prop(&back, FIRST, "lineNumbers").as_deref(),
        Some("restartPage")
    );
    assert_eq!(prop(&back, FIRST, "formProt").as_deref(), Some("true"));
    for key in [
        "pgBorders.top",
        "pgBorders.bottom",
        "pgBorders.left",
        "pgBorders.right",
    ] {
        assert_eq!(prop(&back, FIRST, key).as_deref(), Some("single;4;;0"));
    }
    let cleared = back
        .set(
            FIRST,
            Props::from_wire([("pgBorders", "none"), ("lineNumberCountBy", "0")]),
        )
        .unwrap();
    assert!(prop(&cleared, FIRST, "lineNumbers").is_none());
    assert!(prop(&cleared, FIRST, "pgBorders.left").is_none());
}

#[test]
fn overlapping_and_invalid_section_settings_refuse_the_whole_call() {
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let before = file.to_bytes().unwrap();
    for (a, x, b, y) in [
        ("pgBorders", "box", "pgBorders.left", "single"),
        ("lineNumbers", "section", "lineNumberCountBy", "0"),
        ("lineNumberCountBy", "101", "paperSrc.first", "5"),
        ("lineNumberDistance", "31681", "formProt", "true"),
        ("paperSrc.other", "1", "paperSrc.other", "2"),
        ("pgBorders.zOrder", "front", "pgBorders.zOrder", "back"),
    ] {
        for ((left, x), (right, y)) in [((a, x), (b, y)), ((b, y), (a, x))] {
            let attrs = Props::new()
                .with(Key::wire(left), x)
                .with(Key::wire(right), y);
            assert!(file.set(FIRST, attrs).is_err(), "{left}, {right}");
        }
    }
    assert_eq!(file.to_bytes().unwrap(), before);
}
