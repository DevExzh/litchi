//! Direct settings of binary Word styles.
use super::{
    BatchMode, FileFormat, HEADING, NORMAL, P, Props, add, check, create, fixture, open_bytes,
    read, set, sheet,
};
use litchi_ops::PropValue;

#[test]
fn gallery_settings_keep_holes_links_and_reserved_bits() {
    let original = fixture();
    let before = sheet(&original);
    let item = set(
        HEADING,
        &[
            ("qFormat", "false"),
            ("uiPriority", "37"),
            ("semiHidden", "true"),
            ("unhideWhenUsed", "true"),
            ("locked", "true"),
        ],
    );
    let result = original.apply(&item).unwrap();
    let changed = open_bytes(result.file().to_bytes().unwrap()).unwrap();
    let after = sheet(&changed);
    assert_eq!(after.stshi_tail(), before.stshi_tail());
    for (slot, entry) in before.styles().iter().enumerate() {
        if slot != 1 {
            assert_eq!(entry, &after.styles()[slot]);
        }
    }
    let mut bytes = before.get(1).unwrap().raw_std.clone();
    bytes[9] = (bytes[9] & !0x10) | 0x0b;
    bytes[16] = bytes[16] & 15 | 0x50;
    bytes[17] = 2;
    assert_eq!(after.get(1).unwrap().raw_std, bytes);
    check(&changed, HEADING, "linked", "Heading1Char");
    check(&changed, HEADING, "uiPriority", "37");
    assert_eq!(
        changed.apply(&item).unwrap().file().to_bytes().unwrap(),
        changed.to_bytes().unwrap()
    );
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(&changed)
            .unwrap()
            .to_bytes()
            .unwrap(),
        original.to_bytes().unwrap()
    );
}

#[test]
fn priority_extends_short_prefixes_and_flags_alone_survive_dump() {
    let blank = create(FileFormat::Doc).unwrap();
    assert_eq!(sheet(&blank).header().stdf_size, 10);
    let settings = [
        ("qFormat", "true"),
        ("uiPriority", "42"),
        ("semiHidden", "true"),
        ("unhideWhenUsed", "true"),
        ("locked", "true"),
    ];
    let mut props = vec![("name", "Title Text")];
    props.extend(settings);
    let result = blank
        .batch(
            &[
                add(&props),
                set(P, &settings),
                set(NORMAL, &[("locked", "true")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let doc = result.file();
    assert_eq!(sheet(doc).header().stdf_size, 18);
    let dump = doc.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let back = blank.batch(dump.items(), mode).unwrap().into_file();
        check(&back, NORMAL, "locked", "true");
        check(&back, P, "customStyle", "true");
        for (key, value) in settings {
            check(&back, P, key, value);
        }
    }
}

#[test]
fn zero_priority_alone_survives_template_replay() {
    let blank = create(FileFormat::Doc).unwrap();
    let result = blank.apply(set(NORMAL, &[("uiPriority", "0")])).unwrap();
    let dump = result.file().dump().unwrap();
    let back = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    check(back.file(), NORMAL, "uiPriority", "0");
    assert_eq!(back.file().dump().unwrap().items(), dump.items());
}

#[test]
fn alias_upgrade_preserves_a_template_with_only_a_next_style() {
    let blank = create(FileFormat::Doc).unwrap();
    let doc = blank
        .batch(
            &[
                add(&[("name", "lower case"), ("id", "LowerCase")]),
                set(NORMAL, &[("next", "LowerCase")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let dump = doc.file().dump().unwrap();
    let back = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    check(back.file(), NORMAL, "next", "LowerCase");
    assert_eq!(back.file().dump().unwrap().items(), dump.items());
}

#[test]
fn direct_settings_are_staged_and_reversible() {
    let blank = create(FileFormat::Doc).unwrap();
    let props = [
        ("qFormat", "true"),
        ("uiPriority", "7"),
        ("locked", "true"),
        ("unhideWhenUsed", "true"),
        ("semiHidden", "true"),
        ("lineSpacing", "15pt"),
        ("lineRule", "atLeast"),
        ("snapToGrid", "false"),
        ("bidi", "true"),
        ("shading", "#445566"),
        ("vertAlign", "baseline"),
    ];
    let second = [
        ("qFormat", "false"),
        ("uiPriority", "99"),
        ("locked", "false"),
        ("unhideWhenUsed", "false"),
        ("semiHidden", "false"),
        ("lineSpacing", "1.5x"),
        ("lineRule", "auto"),
        ("snapToGrid", "true"),
        ("direction", "ltr"),
        ("shading", "#FFCC00"),
        ("vertAlign", "subscript"),
    ];
    let mut add_props = vec![("name", "Title Text"), ("basedOn", "Normal")];
    add_props.extend(props);
    let doc = blank
        .batch(
            &[
                set(NORMAL, &[("vertAlign", "superscript")]),
                add(&add_props),
                set("/body/p[1]", &[("text", "Example"), ("style", "TitleText")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    check(&doc, P, "direction", "rtl");
    check(&doc, "/body/p[1]", "lineSpacing", "15pt");
    let original = doc.to_bytes().unwrap();
    let mut reversed = props;
    reversed.reverse();
    for values in [props, reversed] {
        assert_eq!(
            doc.apply(set(P, &values))
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            original
        );
        let result = doc
            .batch(&[set(P, &second), set(P, &values)], BatchMode::Atomic)
            .unwrap();
        let reopened = open_bytes(result.file().to_bytes().unwrap()).unwrap();
        let replay = blank
            .batch(reopened.dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
        for (k, v) in values {
            check(&reopened, P, k, v);
            check(replay.file(), P, k, v);
        }
    }
    let mut item = set(P, &[]);
    item.props = Some(Props::from_wire(
        [
            "vertAlign",
            "shading",
            "lineSpacing",
            "direction",
            "snapToGrid",
        ]
        .map(|k| (k, PropValue::Null)),
    ));
    let cleared = doc.apply(&item).unwrap();
    for key in [
        "vertAlign",
        "shading",
        "lineSpacing",
        "lineRule",
        "snapToGrid",
        "direction",
        "bidi",
    ] {
        assert_eq!(read(cleared.file(), P, key), None, "{key}");
    }
    check(cleared.file(), "/body/p[1]/r[1]", "superscript", "true");
}

#[test]
fn character_shading_preserves_pattern_and_vertical_position() {
    let blank = create(FileFormat::Doc).unwrap();
    let path = "/styles/Label";
    let result = blank
        .batch(
            &[
                add(&[
                    ("type", "character"),
                    ("name", "Label"),
                    ("vertAlign", "subscript"),
                    ("shading", "pct25;123456;FF0000"),
                ]),
                set(path, &[("shading", "ABCDEF")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let replay = blank
        .batch(result.file().dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    check(replay.file(), path, "shading", "pct25;ABCDEF;FF0000");
    check(replay.file(), path, "vertAlign", "subscript");
}

#[test]
fn baseline_run_overrides_superscript_through_replay() {
    let blank = create(FileFormat::Doc).unwrap();
    let path = "/body/p[1]/r[1]";
    let result = blank
        .batch(
            &[
                add(&[("name", "Raised"), ("vertAlign", "superscript")]),
                set("/body/p[1]", &[("text", "Sample"), ("style", "Raised")]),
                set(path, &[("vertAlign", "baseline")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    check(result.file(), path, "vertAlign", "baseline");
    let replay = blank
        .batch(result.file().dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    check(replay.file(), path, "vertAlign", "baseline");
}
