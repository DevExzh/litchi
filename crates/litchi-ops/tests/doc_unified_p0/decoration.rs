#[path = "decoration/warnings.rs"]
mod warnings;

use super::{
    ParagraphFormatting,
    layout::{built, replay},
    layout_doc, prop, reopen,
};
use litchi_doc::{Builder, StyleKind, writer::StyleDefinition};
use litchi_ops::{BatchItem, BatchMode, Key, Props, props};

const SECOND: &str = "/body/p[2]";

#[test]
fn paragraph_decoration_replays_and_undo_restores_source() {
    let file = layout_doc(2, ParagraphFormatting::default());
    let original = file.to_bytes().unwrap();
    let mut settings = Props::new()
        .with(Key::wire("tabs"), vec!["1440:right:dot", "720:center"])
        .with(Key::wire("snapToGrid"), false)
        .with(Key::wire("adjustRightInd"), true)
        .with(Key::wire("shd"), "pct20;DDEEFF;123456");
    let edges = ["top", "left", "bottom", "right", "between", "bar"];
    for (i, side) in edges.iter().enumerate() {
        settings.push(
            Key::wire(format!("pbdr.{side}")),
            format!("double;8;345678;{i}"),
        );
    }
    let mut set = BatchItem::new("set");
    set.path = Some(SECOND.into());
    set.props = Some(settings.clone());
    let commit = file.batch(&[set], BatchMode::Atomic).unwrap();
    let edited = reopen(commit.file());
    let back = replay(&edited);
    for f in [&edited, &back] {
        for (i, side) in edges.iter().enumerate() {
            for prefix in ["border", "pbdr"] {
                let key = format!("{prefix}.{side}");
                assert_eq!(prop(f, SECOND, &key), Some(format!("double;8;345678;{i}")));
                assert_eq!(prop(f, "/body/p[1]", &key), None);
                assert_eq!(prop(f, "/body/p[3]", &key), None);
            }
        }
        for (key, expected) in [
            ("shd", "pct20;DDEEFF;123456"),
            ("shading.val", "pct20"),
            ("shading.fill", "#DDEEFF"),
            ("shading.color", "#123456"),
            ("snapToGrid", "false"),
            ("adjustRightInd", "true"),
        ] {
            assert_eq!(prop(f, SECOND, key).as_deref(), Some(expected), "{key}");
        }
        assert!(prop(f, SECOND, "tabs").unwrap().contains("1440:right:dot"));
    }
    assert_eq!(
        edited.set(SECOND, settings).unwrap().to_bytes().unwrap(),
        edited.to_bytes().unwrap()
    );
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), original);
}

#[test]
fn style_changes_and_explicit_channels_are_order_independent() {
    let mut builder = Builder::new();
    builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Tint")
                .with_base_style(0)
                .with_property_sets(vec![
                    vec![
                        0x4d, 0xc6, 10, 1, 2, 3, 0, 4, 5, 6, 0, 5, 0, 0x0d, 0xc6, 5, 0, 1, 208, 2,
                        0, 0x47, 0x24, 1,
                    ],
                    vec![],
                ]),
        )
        .unwrap();
    builder.add_paragraph("plain").unwrap();
    builder.add_paragraph("tinted").unwrap();
    // Use the PAPX style index. A builder style override writes sprmPIstd,
    // which deliberately takes precedence over a new header style.
    let file = reopen(
        &built(builder)
            .set(
                SECOND,
                props! {Key::wire("style")=>"Tint", Key::wire("keepNext")=>true},
            )
            .unwrap(),
    );
    let equal = props! {Key::wire("shd")=>"pct25;040506;010203", Key::wire("tabs")=>"720",Key::wire("snapToGrid")=>true};
    assert_eq!(
        file.set(SECOND, equal).unwrap().to_bytes().unwrap(),
        file.to_bytes().unwrap()
    );
    for reverse in [false, true] {
        let mut props = Props::new();
        if reverse {
            props.push(Key::wire("style"), "Normal");
        }
        props.push(Key::wire("shading.fill"), "040506");
        props.push(Key::wire("shading.val"), "pct25");
        props.push(Key::wire("tabs"), "720");
        props.push(Key::wire("snapToGrid"), true);
        if !reverse {
            props.push(Key::wire("style"), "Normal");
        }
        let changed = reopen(&file.set(SECOND, props).unwrap_or_else(|e| panic!("{e}")));
        assert_eq!(
            prop(&changed, SECOND, "shd").as_deref(),
            Some("pct25;040506")
        );
        assert_eq!(
            prop(&changed, SECOND, "snapToGrid").as_deref(),
            Some("true")
        );
        assert_eq!(prop(&changed, SECOND, "tabs"), prop(&file, SECOND, "tabs"));
    }
    let changed = reopen(
        &file
            .set(
                SECOND,
                props! {Key::wire("shading.val")=>"clear",Key::wire("tabs")=>Vec::<String>::new()},
            )
            .unwrap(),
    );
    assert_eq!(
        prop(&changed, SECOND, "shd").as_deref(),
        Some("clear;040506;010203")
    );
    assert_eq!(prop(&changed, SECOND, "tabs"), None);
}

#[test]
fn overlapping_aliases_and_invalid_stops_fail_atomically() {
    let file = layout_doc(1, ParagraphFormatting::default());
    let bytes = file.to_bytes().unwrap();
    for (a, x, b, y) in [
        ("shd", "010203", "shading.val", "solid"),
        ("shading.fill", "010203", "fill", "010203"),
        ("shading.color", "010203", "shading.foreground", "ABABAB"),
        ("pbdr.top", "thin", "border.top", "double"),
        ("pbdr.bar", "1pt thin #FF0000", "tabs", "1440,1440:center"),
        ("pbdr.top", "single;8;112233;5;bogus", "snapToGrid", "false"),
    ] {
        for ((left, x), (right, y)) in [((a, x), (b, y)), ((b, y), (a, x))] {
            let props = Props::new()
                .with(Key::wire(left), x)
                .with(Key::wire(right), y);
            assert!(file.set(SECOND, props).is_err(), "{left} {right}");
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn word_paragraph_edit_keeps_table_and_unrelated_layout() {
    let source =
        include_bytes!("../../../../test-data/microsoft-office/word/word-layout-extensions.doc");
    let file = super::open_bytes(source.to_vec()).unwrap();
    let before = super::body_texts(&file);
    let row = "/body/tbl[1]/tr[1]/tc[1]";
    let cell = super::text(&file, row);
    let path = "/body/p[1]";
    let result = file.set(path, props!{Key::wire("pbdr.left")=>"1pt thin #123456",Key::wire("shd")=>"pct25;00FF00;0000FF"}).unwrap();
    let saved = reopen(&result);
    assert_eq!(
        prop(&saved, path, "border.left").as_deref(),
        Some("single;8;123456;0")
    );
    assert_eq!(super::body_texts(&saved), before);
    assert_eq!(super::text(&saved, row), cell);
    let bytes = result.to_bytes().unwrap();
    // Word 97 reads the nearest palette colours before the full RGB records.
    for pair in [
        &[0x25, 0x64, 8, 1][..],
        &[0x4f, 0xc6, 8, 0x12, 0x34, 0x56, 0, 8, 1, 0, 0],
        &[
            0x2d, 0x44, 0x82, 0x14, 0x4d, 0xc6, 10, 0, 0, 0xff, 0, 0, 0xff, 0, 0, 5, 0,
        ],
    ] {
        assert!(bytes.windows(pair.len()).any(|b| b == pair), "{pair:?}");
    }
}

#[test]
fn many_distinct_paragraph_layouts_share_one_commit() {
    let mut builder = Builder::new();
    let mut commands = Vec::new();
    for i in 1..=2001 {
        builder.add_paragraph("word").unwrap();
        let mut set = BatchItem::new("set");
        set.path = Some(format!("/body/p[{i}]").into());
        set.props = Some(
            Props::new()
                .with(Key::wire("shading.fill"), format!("#{i:06X}"))
                .with(Key::wire("tabs"), "720:right"),
        );
        commands.push(set);
    }
    let file = built(builder);
    let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    let back = replay(&reopen(commit.file()));
    for i in [1, 2, 599, 1023, 2001] {
        assert_eq!(
            prop(&back, &format!("/body/p[{i}]"), "shading.fill"),
            Some(format!("#{i:06X}"))
        );
    }
}

#[test]
fn huge_paragraph_keeps_the_original_data_record() {
    use litchi_cfb::{OleFile, OleFileLimits};
    let data = |bytes: &[u8]| {
        OleFile::open(std::io::Cursor::new(bytes), OleFileLimits::default())
            .unwrap()
            .open_stream(&["Data"])
            .unwrap()
    };
    let file = layout_doc(
        1,
        ParagraphFormatting {
            tab_stops_to_delete: (1..=256).map(|i| i * 90).collect(),
            ..Default::default()
        },
    );
    let initial = data(&file.to_bytes().unwrap());
    let settings = Props::from_wire([
        ("shd", "pct20;112233;FF0000"),
        ("pbdr.bottom", "double;8;FFFF00"),
    ]);
    let edited = reopen(&file.set(SECOND, settings.clone()).unwrap());
    let bytes = edited.to_bytes().unwrap();
    let stored = data(&bytes);
    assert!(stored.starts_with(&initial) && stored.len() > initial.len());
    assert_eq!(
        prop(&edited, SECOND, "shd").as_deref(),
        Some("pct20;112233;FF0000")
    );
    assert_eq!(
        edited.set(SECOND, settings).unwrap().to_bytes().unwrap(),
        bytes
    );
    let changed = reopen(
        &edited
            .set(SECOND, props! {Key::wire("tabs")=>"1440:center"})
            .unwrap(),
    );
    assert!(
        prop(&changed, SECOND, "tabs")
            .unwrap()
            .contains("1440:center")
    );
    assert_eq!(prop(&changed, SECOND, "shd"), prop(&edited, SECOND, "shd"));
}

#[test]
fn replaced_text_and_its_mark_both_carry_the_new_layout() {
    let file = litchi_ops::create(litchi_core::FileFormat::Doc).unwrap();
    let path = "/body/p[1]";
    let edited = file
        .set(path, props! { Key::wire("text") => "split text" })
        .unwrap();
    let saved = reopen(
        &edited
            .set(path, props! {Key::wire("pbdr.top")=>"double;8;123456"})
            .unwrap(),
    );
    let bytes = saved.to_bytes().unwrap();
    let current = [0x4e, 0xc6, 8, 0x12, 0x34, 0x56, 0, 8, 3, 0, 0];
    assert_eq!(
        bytes
            .windows(current.len())
            .filter(|b| *b == current)
            .count(),
        2
    );
    assert_eq!(super::text(&saved, path), "split text");
    assert_eq!(
        prop(&saved, path, "pbdr.top").as_deref(),
        Some("double;8;123456;0")
    );
}

#[test]
fn batch_names_the_paragraph_without_private_layout_coverage() {
    use litchi_ops::ItemResult;
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/word/word-master-native.doc");
    // A section break behind its text divides the third paragraph.
    let bytes = super::open_bytes(bytes.to_vec())
        .unwrap()
        .add("/body/p[3]", litchi_ops::NewNode::wire("section"))
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    for (key, value) in [("fill", "ABCDEF"), ("pbdr.top", "single;8;ABCDEF;0")] {
        let file = super::open_bytes(bytes.to_vec()).unwrap();
        let mut items = Vec::new();
        for i in 1..=3 {
            let mut item = BatchItem::new("set");
            item.path = Some(format!("/body/p[{i}]").into());
            item.props = Some(Props::new().with(Key::wire(key), value));
            items.push(item);
        }
        let err = file.batch(&items, BatchMode::Atomic).unwrap_err();
        assert_eq!(err.item(), Some(2), "{key}");
        assert_eq!(file.to_bytes().unwrap(), bytes);
        let result = file.batch(&items, BatchMode::BestEffort).unwrap();
        let [
            ItemResult::Applied(_),
            ItemResult::Applied(_),
            ItemResult::Failed(error),
        ] = result.value()
        else {
            panic!("unexpected results for {key}")
        };
        assert_eq!(error.item(), Some(2));
        let path = "/body/p[3]";
        assert_eq!(prop(result.file(), path, key), prop(&file, path, key));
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
fn replay_keeps_the_lines_and_warns_once_for_unrepresented_border_effects() {
    use litchi_doc::parts::pap::{Border, BorderStyle, Borders};
    let mut builder = Builder::new();
    for (shadow, frame) in [(true, false), (false, true)] {
        let line = Border {
            style: BorderStyle::Double,
            width: 8,
            color: Some((1, 2, 3)),
            spacing: 2,
            shadow,
            frame,
        };
        builder
            .add_paragraph_with_format(
                "decorated",
                Default::default(),
                ParagraphFormatting {
                    borders: Borders {
                        top: Some(line),
                        left: Some(line),
                        ..Default::default()
                    },
                    ..Default::default()
                },
            )
            .unwrap();
    }
    let doc = built(builder);
    let dump = doc.dump().unwrap();
    let mut effects = dump
        .warnings()
        .iter()
        .filter(|w| w.message().contains("shadow") && w.message().contains("frame"));
    assert_eq!(effects.next().unwrap().property_wire(), Some("pbdr.top"));
    assert!(effects.next().is_none());
    let saved = replay(&doc);
    for path in ["/body/p[1]", SECOND] {
        for key in ["pbdr.top", "pbdr.left"] {
            assert_eq!(
                prop(&saved, path, key).as_deref(),
                Some("double;8;010203;2")
            );
        }
    }
}

#[test]
fn paragraph_fill_reports_the_background_of_a_pattern() {
    let doc = layout_doc(1, ParagraphFormatting::default());
    let shaded = doc
        .set(SECOND, props! {Key::wire("shd")=>"pct25;AABBCC;112233"})
        .unwrap();
    let changed = reopen(
        &shaded
            .set(SECOND, props! {Key::wire("fill")=>"ABCDEF"})
            .unwrap(),
    );
    assert_eq!(prop(&changed, SECOND, "fill").as_deref(), Some("#ABCDEF"));
    assert_eq!(
        prop(&changed, SECOND, "shd").as_deref(),
        Some("pct25;ABCDEF;112233")
    );
    assert_eq!(
        changed
            .set(SECOND, props! {Key::wire("fill")=>"#ABCDEF"})
            .unwrap()
            .to_bytes()
            .unwrap(),
        changed.to_bytes().unwrap()
    );
    assert_eq!(
        prop(&replay(&changed), SECOND, "fill").as_deref(),
        Some("#ABCDEF")
    );
}

#[test]
fn invalid_decoration_names_the_authored_property_and_reason() {
    let file = layout_doc(1, ParagraphFormatting::default());
    for (key, value, reason) in [
        ("shd", "foo;AABBCC", "pattern"),
        ("shd", "accent1", "RGB"),
        ("shading.fill", "accent1", "RGB"),
        ("pbdr.left", "inset;4", "Word 97"),
        ("border.top", "outset;4", "Word 97"),
        ("tabs", "720:bar:dot", "leader"),
        ("tabs", "720,720", "distinct"),
    ] {
        let err = file
            .set(SECOND, Props::from_wire([(key, value)]))
            .unwrap_err();
        assert_eq!(err.property_wire(), Some(key), "{err}");
        assert!(err.message().contains(reason), "{err}");
    }
    for (first, other) in [
        (("pbdr.top", "single"), ("border.top", "double")),
        (("shd", "ABCDEF"), ("shading.fill", "FF0000")),
    ] {
        for pair in [[first, other], [other, first]] {
            let err = file.set(SECOND, Props::from_wire(pair)).unwrap_err();
            assert_eq!(err.property_wire(), Some(pair[1].0));
            assert!(err.message().contains(pair[0].0), "{err}");
        }
    }
}

#[test]
fn equal_rgb_repairs_only_the_requested_stale_word_97_fallback() {
    let doc = litchi_ops::create(litchi_core::FileFormat::Doc).unwrap();
    let path = "/body/p[1]";
    let border = Props::from_wire([("pbdr.top", "double;8;FF0000;2")]);
    let shade = Props::from_wire([("shd", "pct25;00FF00;0000FF")]);
    let mut bytes = doc
        .set(path, border.clone())
        .unwrap()
        .set(path, shade.clone())
        .unwrap()
        .to_bytes()
        .unwrap();
    let old_border = [0x24, 0x64, 8, 3, 6, 2, 0x4e, 0xc6, 8];
    let old_shade = [0x2d, 0x44, 0x82, 0x14, 0x4d, 0xc6, 10];
    let at = |record: &[u8]| {
        bytes
            .windows(record.len())
            .rposition(|w| w == record)
            .unwrap()
    };
    let (edge, fill) = (at(&old_border), at(&old_shade));
    // Change only the palette border type and the palette shading pattern.
    bytes[edge + 3] = 1;
    bytes[fill + 3] = 0x18;
    let file = super::open_bytes(bytes.clone()).unwrap();
    assert_eq!(
        prop(&file, path, "pbdr.top").as_deref(),
        Some("double;8;FF0000;2")
    );
    assert_eq!(
        prop(&file, path, "shd").as_deref(),
        Some("pct25;00FF00;0000FF")
    );
    let once = reopen(&file.set(path, border.clone()).unwrap());
    let b = once.to_bytes().unwrap();
    assert!(b.windows(old_border.len()).any(|w| w == old_border));
    assert!(!b.windows(old_shade.len()).any(|w| w == old_shade));
    assert_eq!(once.set(path, border).unwrap().to_bytes().unwrap(), b);
    let twice = reopen(&once.set(path, shade.clone()).unwrap());
    let b = twice.to_bytes().unwrap();
    assert!(b.windows(old_shade.len()).any(|w| w == old_shade));
    assert_eq!(twice.set(path, shade).unwrap().to_bytes().unwrap(), b);
}

#[test]
fn word_palette_choices_and_compatible_line_types_survive_equal_sets() {
    let path = "/body/p[1]";
    let doc = litchi_ops::create(litchi_core::FileFormat::Doc).unwrap();
    let settings = Props::from_wire([("pbdr.top", "double;8;FFCC99;2"), ("fill", "FFCC99")]);
    let original = doc.set(path, settings).unwrap().to_bytes().unwrap();
    let offset = |code: &[u8]| {
        original
            .windows(code.len())
            .rposition(|w| w == code)
            .unwrap()
    };
    let edge = offset(&[0x24, 0x64, 8, 3]);
    let shade = offset(&[0x4d, 0xc6, 10, 0, 0, 0, 0xff, 0xff, 0xcc, 0x99]) - 4;
    assert_eq!(original[shade..shade + 2], [0x2d, 0x44]);
    for (current, legacy, name) in [
        (3, 3, "double"),
        (0x1a, 0x12, "outset"),
        (0x1b, 0x11, "inset"),
    ] {
        let mut bytes = original.clone();
        bytes[edge + 3] = legacy;
        bytes[edge + 4] = 0; // Automatic instead of the nearest palette entry.
        bytes[edge + 14] = current;
        bytes[shade + 2..shade + 4].copy_from_slice(&0x00e0_u16.to_le_bytes());
        let doc = super::open_bytes(bytes.clone()).unwrap();
        let line = prop(&doc, path, "pbdr.top").unwrap();
        assert_eq!(line, format!("{name};8;FFCC99;2"));
        assert_eq!(prop(&doc, path, "fill").as_deref(), Some("#FFCC99"));
        let same = doc
            .set(
                path,
                props! {Key::wire("pbdr.top")=>line,Key::wire("fill")=>"FFCC99"},
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), bytes);
    }
}
