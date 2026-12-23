//! Direct character formatting over original UTF-16 spans.

#[path = "run_format/mixed.rs"]
mod mixed;

use super::{layout, open_bytes, prop, reopen, rich_doc};
use litchi_doc::Builder;
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Key, NewNode, Props,
    batch::{Options, Unsupported},
};

const RUN: &str = "/body/p[2]/r[2]";
const VALUES: &[(&str, &str)] = &[
    ("font.ascii", "Arial"),
    ("font.hAnsi", "Courier New"),
    ("font.hint", "eastAsia"),
    ("lang.latin", "fr-FR"),
    ("lang.ea", "ja-JP"),
    ("lang.cs", "ar-SA"),
    ("underline", "wavyDouble"),
    ("underline.color", "#1155BB"),
    ("scale", "124"),
    ("shading", "pct25;FFFFFF;112233"),
    ("bdr", "single;8;112233;2"),
    ("em", "underDot"),
    ("snapToGrid", "false"),
];

#[test]
fn character_properties_are_local_and_reversible() {
    let bytes = rich_doc();
    let file = open_bytes(bytes.clone()).unwrap();
    for reverse in [false, true] {
        let mut values = VALUES.to_vec();
        if reverse {
            values.reverse()
        }
        let props = Props::from_wire(values);
        let edit = file
            .edit(|tx| {
                tx.set(RUN, props.clone())?;
                Ok(())
            })
            .unwrap();
        let saved = reopen(edit.file());
        for &(k, v) in VALUES {
            assert_eq!(prop(&saved, RUN, k).as_deref(), Some(v), "{k}");
            for other in ["/body/p[2]/r[1]", "/body/p[2]/r[3]", "/body/p[3]/r[1]"] {
                assert_eq!(prop(&saved, other, k), prop(&file, other, k), "{k} {other}");
            }
        }
        assert_eq!(prop(&saved, RUN, "shading.val").as_deref(), Some("pct25"));
        assert!(saved.to_bytes().unwrap() == saved.set(RUN, props).unwrap().to_bytes().unwrap());
        assert!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn character_add_and_replay() {
    let mut builder = Builder::new();
    builder.add_paragraph("one").unwrap();
    let file = layout::built(builder);
    let props = Props::from_wire(VALUES.iter().copied().skip(2));
    let file = file.set("/body/p[1]/r[1]", props).unwrap();
    let file = file
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(Key::wire("text"), "two")
                .prop(Key::wire("underline.color"), "123456")
                .prop(Key::wire("lang.ea"), "zh-CN"),
        )
        .unwrap()
        .file;
    let copy = layout::replay(&file);
    for &(k, v) in &VALUES[2..] {
        assert_eq!(prop(&copy, "/body/p[1]/r[1]", k).as_deref(), Some(v), "{k}");
    }
    assert_eq!(
        prop(&copy, "/body/p[2]/r[1]", "underline").as_deref(),
        Some("single")
    );
}

#[test]
fn paragraph_shortcuts_format_every_run() {
    let file = open_bytes(rich_doc()).unwrap();
    let values = [
        ("font.latin", "Arial"),
        ("font.cs", "Courier New"),
        ("bold.cs", "true"),
        ("strike", "true"),
        ("highlight", "yellow"),
        ("underline.color", "#553311"),
    ];
    let props = Props::from_wire(values);
    let after = reopen(&file.set("/body/p[2]", props.clone()).unwrap());
    for (k, v) in values {
        for n in 1..=3 {
            assert_eq!(
                prop(&after, &format!("/body/p[2]/r[{n}]"), k).as_deref(),
                Some(v),
                "{k} {n}"
            );
        }
        assert_eq!(
            prop(&after, "/body/p[1]/r[1]", k),
            prop(&file, "/body/p[1]/r[1]", k)
        );
    }
    assert!(
        after.to_bytes().unwrap() == after.set("/body/p[2]", props).unwrap().to_bytes().unwrap()
    );
}

#[test]
fn unsupported_values_skip_only_the_named_key() {
    let file = open_bytes(rich_doc()).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    for (key, value, expected) in [
        ("Lang.EA", "en-XX", Code::UnsupportedProperty),
        ("Underline.Color", "accent1", Code::UnsupportedProperty),
        ("BDR", "outset;8", Code::UnsupportedProperty),
        ("font.hAnsi", "missing typeface", Code::UnsupportedProperty),
        ("HighLight", "garbage", Code::InvalidValue),
        ("STRIKE", "maybe", Code::InvalidValue),
        ("UnderLine", "garbage", Code::InvalidValue),
        ("scale", "601", Code::InvalidValue),
        ("bdr", "double;119", Code::InvalidValue),
        ("underline.color", "garbage", Code::InvalidValue),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(RUN.into());
        item.props = Some(Props::from_wire([(key, value), ("italic", "true")]));
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), expected, "{key} {error}");
        assert_eq!(error.property_wire(), Some(key));
        if expected == Code::UnsupportedProperty {
            let single = file.apply_with(&item, &options).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some(key));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file.batch_with([&item], &options.mode(mode)).unwrap();
                let ItemResult::Applied(applied) = &result.value()[0] else {
                    panic!("{key}")
                };
                assert_eq!(applied.warnings[0].property_wire(), Some(key));
                assert_eq!(prop(result.file(), RUN, "italic").as_deref(), Some("true"));
            }
        } else {
            assert_eq!(
                file.apply_with(&item, &options).unwrap_err().code(),
                expected
            );
            assert_eq!(
                file.batch_with([&item], &options).unwrap_err().code(),
                expected
            );
            let result = file
                .batch_with([&item], &options.mode(BatchMode::BestEffort))
                .unwrap();
            assert_eq!(
                prop(result.file(), RUN, "italic"),
                prop(&file, RUN, "italic")
            );
        }
    }
}

#[test]
fn paired_modifiers_match_word_records() {
    let file = open_bytes(rich_doc()).unwrap();
    let edited = file
        .set(
            RUN,
            Props::from_wire([
                ("lang.ea", "ja-JP"),
                ("lang.latin", "en-CA"),
                ("bdr", "single;4;auto;0"),
                ("shading", "#C0C0C0"),
                ("underline", "wave"),
                ("underline.color", "#006FEE"),
                ("font.hint", "eastAsia"),
                ("em", "circle"),
                ("snapToGrid", "false"),
            ]),
        )
        .unwrap();
    let saved = edited.to_bytes().unwrap();
    // [MS-DOC] 2.6.1. Compatibility operands precede their full-color
    // and current-language counterparts.
    for record in [
        &[0x6e, 0x48, 0x11, 4, 0x74, 0x48, 0x11, 4][..],
        &[0x6d, 0x48, 9, 0x10, 0x73, 0x48, 9, 0x10],
        &[
            0x65, 0x68, 4, 1, 0, 0, 0x72, 0xca, 8, 0, 0, 0, 255, 4, 1, 0, 0,
        ],
        &[
            0x66, 0x48, 0, 2, 0x71, 0xca, 10, 0, 0, 0, 255, 192, 192, 192, 0, 0, 0,
        ],
        &[0x3e, 0x2a, 11],
        &[0x77, 0x68, 0, 0x6f, 0xee, 0],
        &[0x6f, 0x28, 1],
        &[0x34, 0x2a, 3],
        &[0x68, 8, 0],
    ] {
        assert!(
            saved.windows(record.len()).any(|w| w == record),
            "{record:x?}"
        );
    }
}

#[test]
fn script_conflicts_and_fill_preserve_independent_values() {
    let file = open_bytes(rich_doc()).unwrap();
    for [a, b] in [
        [("font.latin", "Arial"), ("font.ascii", "Courier New")],
        [("hidden", "true"), ("vanish", "false")],
        [("scale", "150"), ("scale", "125")],
        [("fill", "221133"), ("shading", "solid;224433;AAAABB")],
    ] {
        for pair in [[a, b], [b, a]] {
            assert_eq!(
                file.set(RUN, Props::from_wire(pair)).unwrap_err().code(),
                Code::UnsupportedProperty
            );
        }
    }
    let pattern = file
        .set(RUN, Props::from_wire([("shading", "pct25;FFFFFF;112233")]))
        .unwrap();
    let changed = pattern
        .set(RUN, Props::from_wire([("fill", "332211")]))
        .unwrap();
    assert_eq!(
        prop(&changed, RUN, "shading").as_deref(),
        Some("pct25;332211;112233")
    );
}

#[test]
fn note_and_cell_shortcuts_exclude_marks_and_neighbors() {
    for (bytes, path, other) in [
        (
            rich_doc(),
            "/body/tbl[1]/tr[1]/tc[1]",
            "/body/tbl[1]/tr[1]/tc[2]",
        ),
        (
            include_bytes!("../../../../test-data/ole/doc/footnote.doc").to_vec(),
            "/footnote[1]",
            "/endnote[1]",
        ),
        (
            include_bytes!("../../../../test-data/ole/doc/3endnotes.doc").to_vec(),
            "/endnote[2]",
            "/endnote[1]",
        ),
    ] {
        let source = open_bytes(bytes.clone()).unwrap();
        let values = Props::from_wire([
            ("bold", "true"),
            ("size", "15pt"),
            ("color", "#224466"),
            ("underline", "wave"),
        ]);
        let commit = source
            .edit(|tx| {
                tx.set(path, values.clone())?;
                Ok(())
            })
            .unwrap_or_else(|e| panic!("{path}: {e}"));
        let saved = reopen(commit.file());
        assert_eq!(prop(&saved, path, "bold").as_deref(), Some("true"));
        assert_eq!(prop(&saved, path, "size").as_deref(), Some("15pt"));
        assert_eq!(prop(&saved, path, "color").as_deref(), Some("#224466"));
        let mark = format!("{path}/p[1]/r[1]");
        if !path.starts_with("/body") {
            assert_eq!(prop(&saved, &mark, "color"), prop(&source, &mark, "color"));
        }
        assert_eq!(prop(&saved, other, "size"), prop(&source, other, "size"));
        assert!(saved.to_bytes().unwrap() == saved.set(path, values).unwrap().to_bytes().unwrap());
        assert!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn protected_underline_is_a_named_refusal() {
    let file = open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-document-protection.doc")
            .to_vec(),
    )
    .unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some("/body/p[1]/r[1]".into());
    item.props = Some(Props::from_wire([
        ("UnderLine", "dashLongHeavy"),
        ("lang.cs", "ar-SA"),
    ]));
    let result = file
        .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(result.value().warnings.len(), 1);
    assert_eq!(
        result.value().warnings[0].property_wire(),
        Some("UnderLine")
    );
    assert_eq!(result.value().warnings[0].code(), Code::UnsupportedProperty);
    assert!(file.to_bytes().unwrap() == result.file().to_bytes().unwrap());
}

fn set<'a>(path: &'a str, props: Props<'a>) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    item
}

#[test]
fn run_border_clears_and_replays_without_a_loss_warning() {
    let mut builder = Builder::new();
    builder.add_paragraph("plain").unwrap();
    let file = layout::built(builder);
    let path = "/body/p[1]/r[1]";
    let border = |style| Props::from_wire([("bdr", style)]);
    let line = "single;8;112233;2";
    let framed = reopen(&file.set(path, border(line)).unwrap());
    assert_eq!(prop(&framed, path, "bdr").as_deref(), Some(line));
    let cleared = reopen(&framed.set(path, border("none")).unwrap());
    assert_eq!(prop(&cleared, path, "bdr"), None);
    let bytes = cleared.to_bytes().unwrap();
    assert!(bytes.windows(6).any(|b| b == [0x65, 0x68, 0, 0, 0, 0]));
    assert!(
        cleared
            .set(path, border("none"))
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    let dump = cleared.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|e| e.property_wire() == Some("bdr"))
    );
    assert_eq!(prop(&layout::replay(&cleared), path, "bdr"), None);
    for (base, a, b) in [(&framed, line, "none"), (&cleared, "none", line)] {
        let items = [set(path, border(b)), set(path, border(a))];
        let result = base.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(
            prop(&reopen(result.file()), path, "bdr"),
            prop(base, path, "bdr")
        );
        assert!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == base.to_bytes().unwrap()
        );
    }
    let added = framed
        .add(
            "/body/p[1]",
            NewNode::wire("run")
                .prop(Key::wire("text"), " tail")
                .prop(Key::wire("bdr"), "none"),
        )
        .unwrap()
        .file;
    assert_eq!(prop(&added, path, "bdr").as_deref(), Some(line));
    assert_eq!(prop(&added, "/body/p[1]/r[2]", "bdr"), None);
}

#[test]
fn clear_word_character_border() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/ole/doc/FloatingPictures.doc").to_vec())
            .unwrap();
    let path = "/body/p[84]/r[2]";
    assert_eq!(prop(&file, path, "bdr").as_deref(), Some("single;4;;0"));
    let cleared = reopen(&file.set(path, Props::from_wire([("bdr", "none")])).unwrap());
    assert_eq!(prop(&cleared, path, "bdr"), None);
    assert_eq!(super::text(&file, path), super::text(&cleared, path));
}

#[test]
fn unavailable_paragraph_shortcuts_leave_other_assignments_in_warn_mode() {
    let options = Options::new().unsupported(Unsupported::Warn);
    let path = "/body/p[1]";
    for bytes in [
        include_bytes!("../../../../test-data/ole/doc/footnote.doc").as_slice(),
        include_bytes!("../../../../test-data/ole/doc/hyperlink.doc").as_slice(),
    ] {
        let file = open_bytes(bytes.to_vec()).unwrap();
        let aligned = file
            .set(path, Props::from_wire([("align", "center")]))
            .unwrap()
            .to_bytes()
            .unwrap();
        assert_ne!(prop(&file, path, "align").as_deref(), Some("center"));
        for (key, value) in [
            ("HighLight", "yellow"),
            ("STRIKE", "true"),
            ("Bold.CS", "true"),
            ("iTalic.cs", "true"),
            ("Size.Cs", "17pt"),
            ("Font.Latin", "DejaVu Sans"),
            ("font.EA", "Times New Roman"),
            ("font.CS", "Times New Roman"),
            ("Underline.Color", "112233"),
        ] {
            let single = set(path, Props::from_wire([(key, value)]));
            let err = file.apply(&single).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty, "{key} {err}");
            assert_eq!(err.property_wire(), Some(key));
            let item = set(path, Props::from_wire([(key, value), ("align", "center")]));
            let check = |warnings: &[litchi_ops::Error]| {
                assert_eq!(warnings.len(), 1, "{key}");
                assert_eq!(warnings[0].property_wire(), Some(key));
                assert_eq!(warnings[0].code(), Code::UnsupportedProperty);
            };
            let result = file.apply_with(&item, &options).unwrap();
            check(&result.value().warnings);
            assert!(result.file().to_bytes().unwrap() == aligned, "{key}");
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file.batch_with([&item], &options.mode(mode)).unwrap();
                let ItemResult::Applied(applied) = &result.value()[0] else {
                    panic!("{key}")
                };
                check(&applied.warnings);
                assert!(result.file().to_bytes().unwrap() == aligned, "{key}");
            }
        }
    }
}

#[test]
fn note_defaults_cover_both_scripts_and_explicit_slots_win() {
    let bytes = include_bytes!("../../../../test-data/ole/doc/footnote.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let plain = [("bold", "true"), ("italic", "true"), ("size", "20pt")];
    let slots = [
        ("bold.cs", "false"),
        ("italic.cs", "false"),
        ("size.cs", "14pt"),
    ];
    for path in ["/footnote[1]", "/endnote[1]"] {
        let text = format!("{path}/p[1]/r[2]");
        let mark = format!("{path}/p[1]/r[1]");
        for reverse in [false, true] {
            let mut values = plain.to_vec();
            values.extend(slots);
            if reverse {
                values.reverse();
            }
            let explicit = Props::from_wire(values);
            let overridden = reopen(&file.set(path, explicit.clone()).unwrap());
            for (key, value) in plain.into_iter().chain(slots) {
                assert_eq!(
                    prop(&overridden, &text, key).as_deref(),
                    Some(value),
                    "{key}"
                );
                assert_eq!(prop(&overridden, &mark, key), prop(&file, &mark, key));
            }
            let defaults = Props::from_wire(plain);
            // The plain values still match, but each complex slot needs an edit.
            let both = reopen(&overridden.set(path, defaults.clone()).unwrap());
            for ((key, _), (_, expected)) in slots.into_iter().zip(plain) {
                assert_eq!(prop(&both, &text, key).as_deref(), Some(expected));
            }
            assert!(
                both.set(path, defaults.clone())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == both.to_bytes().unwrap()
            );
            let result = overridden
                .batch(
                    [set(path, defaults), set(path, explicit)],
                    BatchMode::Atomic,
                )
                .unwrap();
            for (key, value) in slots {
                assert_eq!(prop(result.file(), &text, key).as_deref(), Some(value));
            }
            assert!(
                result
                    .patch()
                    .inverse()
                    .apply(result.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == overridden.to_bytes().unwrap()
            );
        }
    }
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    let run = format!("{cell}/p[1]/r[1]");
    let file = open_bytes(rich_doc()).unwrap();
    let saved = file.set(cell, Props::from_wire(plain)).unwrap();
    for (key, _) in slots {
        assert_eq!(prop(&saved, &run, key), prop(&file, &run, key));
    }
}

#[test]
fn equal_run_assignments_share_one_edit_in_either_order() {
    let file = open_bytes(rich_doc()).unwrap();
    for [a, b] in [
        [("kern", "20"), ("KERN", "20")],
        [("underline", "single"), ("Underline", "single")],
        [("fill", "AABBCC"), ("Shading", "#aabbcc")],
        [("scale", "150"), ("scale", "150")],
        [("strike", "true"), ("Strike", "1")],
        [("bold.cs", "true"), ("BOLD.cs", "true")],
        [("size", "14pt"), ("Size", "14pt")],
        [("font.latin", "Arial"), ("font.ascii", "Arial")],
        [("font.latin", "Arial"), ("Font", "Arial")],
        [("font.latin", "Arial"), ("font.hAnsi", "Arial")],
        [("hidden", "true"), ("vanish", "true")],
        [("vertAlign", "super"), ("superscript", "true")],
        [("rtl", "true"), ("direction", "rtl")],
        [("lang.latin", "fr-FR"), ("lang.LATIN", "fr-fr")],
        [("bdr", "single;8;112233;2"), ("BDR", "single;1pt;112233;2")],
    ] {
        let expected = file
            .set(RUN, Props::from_wire([a]))
            .unwrap()
            .to_bytes()
            .unwrap();
        for pair in [[a, b], [b, a]] {
            let saved = file
                .set(RUN, Props::from_wire(pair))
                .unwrap_or_else(|e| panic!("{pair:?}: {e}"));
            assert!(saved.to_bytes().unwrap() == expected, "{pair:?}");
        }
    }
}

#[test]
fn conflicts_name_the_second_spelling_and_warn_keeps_independent_keys() {
    let file = open_bytes(rich_doc()).unwrap();
    for [a, b] in [
        [("kern", "20"), ("Kern", "10")],
        [("underline", "single"), ("Underline", "double")],
        [("fill", "112233"), ("sHading", "FF0000")],
        [("hidden", "false"), ("Vanish", "true")],
        [("bold", "true"), ("BOLD", "false")],
        [("rtl", "true"), ("Direction", "ltr")],
        [("scale", "125"), ("Scale", "150")],
        [("font.latin", "Arial"), ("FoNt.ascii", "Courier New")],
    ] {
        for pair in [[a, b], [b, a]] {
            let item = set(
                RUN,
                Props::from_wire([pair[0], pair[1], ("italic", "true")]),
            );
            let err = file.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(pair[1].0));
            let result = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(prop(result.file(), RUN, "italic").as_deref(), Some("true"));
            assert_eq!(result.value().warnings[0].property_wire(), Some(pair[1].0));
        }
    }
}
