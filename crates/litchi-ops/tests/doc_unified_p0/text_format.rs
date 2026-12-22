//! DOC text direction, script formatting and property combinations.

use super::layout::{built, replay};
use super::{
    CharacterFormatting, ParagraphFormatting, body_texts, layout_doc, open_bytes, prop, reopen,
    rich_doc,
};
use litchi_doc::{Builder, StyleKind, writer::StyleDefinition};
use litchi_ops::{File, Key, Props, props};

#[test]
fn script_slots_and_offsets_are_local_reversible_and_validated() {
    let source = rich_doc();
    let file = open_bytes(source.clone()).unwrap();
    let run = "/body/p[2]/r[2]";
    let settings = [
        ("rtl", "true"),
        ("bold.cs", "false"),
        ("italic.cs", "true"),
        ("size.cs", "15.5pt"),
        ("font.latin", "Arial"),
        ("font.ea", "Courier New"),
        ("font.cs", "Arial"),
        ("position", "-1.5pt"),
        ("kern", "24"),
        ("fill", "#30B090"),
        ("noproof", "true"),
    ];
    let props = || {
        settings
            .into_iter()
            .map(|(key, value)| (Key::wire(key), value))
            .collect::<Props<'_>>()
    };
    let commit = file
        .edit(|tx| {
            tx.set(run, props())?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let edited = reopen(commit.file());
    assert_eq!(body_texts(&file), body_texts(&edited));
    assert_eq!(prop(&edited, run, "direction").as_deref(), Some("rtl"));
    for (key, value) in settings {
        assert_eq!(prop(&edited, run, key).as_deref(), Some(value), "{key}");
        for other in ["/body/p[2]/r[1]", "/body/p[2]/r[3]"] {
            assert_eq!(prop(&edited, other, key), prop(&file, other, key));
        }
    }
    assert_eq!(
        edited.set(run, props()).unwrap().to_bytes().unwrap(),
        edited.to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
    for (key, bad) in [
        ("kern", "3277"),
        ("size.cs", "12.25pt"),
        ("position", "0.1pt"),
        ("direction", "vertical"),
        ("font.cs", "Missing font"),
        ("font.asciiTheme", "minorAscii"),
        ("w14glow", "true"),
        ("specVanish", "true"),
    ] {
        assert!(
            file.set(run, props! {Key::wire(key)=>bad}).is_err(),
            "{key}"
        );
    }
}

#[test]
fn paragraph_direction_and_line_rule_are_independent_of_run_formatting() {
    use litchi_doc::writer::LineSpacing;
    use litchi_ops::{BatchMode, create};
    let file = layout_doc(
        2,
        ParagraphFormatting {
            line_spacing: Some(LineSpacing::one_and_half()),
            ..Default::default()
        },
    );
    let path = "/body/p[2]";
    let run = "/body/p[2]/r[1]";
    let a = file
        .set(
            path,
            props! {Key::wire("direction")=>"rtl",Key::wire("lineRule")=>"exact",Key::wire("fill")=>"#AA5533"},
        )
        .unwrap();
    let edited = reopen(
        &a.set(
            run,
            props! {
                Key::wire("direction") => "ltr",
                Key::wire("size.cs") => "14pt",
                Key::wire("shading") => "FFFF00",
                Key::wire("noproof") => true,
            },
        )
        .unwrap(),
    );
    assert_eq!(prop(&edited, path, "lineSpacing").as_deref(), Some("18pt"));
    assert_eq!(prop(&edited, path, "fill").as_deref(), Some("#AA5533"));
    assert_eq!(prop(&edited, run, "fill").as_deref(), Some("#FFFF00"));
    assert_eq!(prop(&edited, path, "rtl").as_deref(), Some("true"));
    assert_eq!(prop(&edited, run, "rtl").as_deref(), Some("false"));
    assert_eq!(
        prop(&edited, "/body/p[3]", "direction"),
        prop(&file, "/body/p[3]", "direction")
    );
    assert_eq!(
        edited
            .set(
                path,
                props! {Key::wire("rtl")=>true,Key::wire("lineRule")=>"exact",Key::wire("fill")=>"#AA5533"}
            )
            .unwrap()
            .to_bytes()
            .unwrap(),
        edited.to_bytes().unwrap()
    );
    let dump = edited.dump().unwrap();
    let rebuilt = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    let copy = reopen(&rebuilt);
    for (target, key) in [
        (path, "direction"),
        (path, "lineRule"),
        (path, "fill"),
        (run, "fill"),
        (run, "direction"),
        (run, "size.cs"),
        (run, "noproof"),
    ] {
        assert_eq!(
            prop(&copy, target, key),
            prop(&edited, target, key),
            "{target} {key}"
        );
    }
}

fn physical_layout(alignment: bool, rtl: bool) -> File {
    use litchi_doc::parts::pap::PhysicalJustification;
    let file = layout_doc(
        1,
        ParagraphFormatting {
            physical_justification: alignment.then_some(PhysicalJustification::Right),
            left_indent: (!alignment).then_some(288),
            bidi: Some(rtl),
            ..Default::default()
        },
    );
    if alignment {
        return file;
    }
    // Keep just sprmPDxaLeft80 by replacing its logical companion with
    // a same-width spacing operand in the generated PAPX.
    let mut bytes = file.to_bytes().unwrap();
    let pos = bytes
        .windows(4)
        .position(|b| b == [0x5e, 0x84, 0x20, 1])
        .unwrap();
    bytes[pos..pos + 2].copy_from_slice(&[0x14, 0xa4]);
    open_bytes(bytes).unwrap()
}

#[test]
fn rtl_layout_writes_logical_operands_in_either_order() {
    let path = "/body/p[2]";
    for (alignment, key, value, operand) in [
        (true, "align", "right", &[0x61, 0x24, 2][..]),
        (false, "indent", "14.4pt", &[0x5e, 0x84, 0x20, 1][..]),
    ] {
        let file = physical_layout(alignment, false);
        let rtl = Key::wire("rtl");
        for props in [
            Props::new()
                .with(rtl.clone(), true)
                .with(Key::wire(key), value),
            Props::new()
                .with(Key::wire(key), value)
                .with(rtl.clone(), true),
            Props::new().with(rtl, true),
        ] {
            let edited = reopen(&file.set(path, props.clone()).unwrap());
            let bytes = edited.to_bytes().unwrap();
            assert!(bytes.windows(operand.len()).any(|b| b == operand), "{key}");
            assert_eq!(prop(&edited, path, key).as_deref(), Some(value));
            assert_eq!(edited.set(path, props).unwrap().to_bytes().unwrap(), bytes);
            assert_eq!(prop(&replay(&edited), path, key).as_deref(), Some(value));
        }
    }
}

#[test]
fn rtl_layout_reads_physical_sides_and_accepts_logical_edits() {
    let path = "/body/p[2]";
    for (alignment, key, value) in [(true, "align", "left"), (false, "rightIndent", "14.4pt")] {
        let file = physical_layout(alignment, true);
        assert_eq!(prop(&file, path, key).as_deref(), Some(value));
        assert_eq!(prop(&replay(&file), path, key).as_deref(), Some(value));
        let edited = file
            .set(
                path,
                props! {Key::wire("align")=>"right",Key::wire("indent")=>"12pt"},
            )
            .unwrap();
        assert_eq!(
            prop(&reopen(&edited), path, "align").as_deref(),
            Some("right")
        );
        assert_eq!(prop(&edited, path, "indent").as_deref(), Some("12pt"));
    }
}

#[test]
fn rtl_layout_promotes_inherited_physical_settings() {
    let mut builder = Builder::new();
    let index = builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Physical")
                .with_base_style(0)
                .with_property_sets(vec![
                    vec![
                        0x03, 0x24, 2, 0x0f, 0x84, 0x20, 1, 0x0e, 0x84, 80, 0, 0x11, 0x84, 40, 0,
                    ],
                    vec![],
                ]),
        )
        .unwrap();
    builder
        .add_paragraph_with_format(
            "Styled",
            CharacterFormatting::default(),
            ParagraphFormatting {
                style_index: Some(index),
                ..Default::default()
            },
        )
        .unwrap();
    let file = built(builder);
    let path = "/body/p[1]";
    assert_eq!(prop(&file, path, "indent").as_deref(), Some("14.4pt"));
    let request = props! {Key::wire("rtl")=>true,Key::wire("align")=>"right",Key::wire("indent")=>"14.4pt",Key::wire("rightIndent")=>"4pt",Key::wire("firstLineIndent")=>"2pt"};
    let edited = file.set(path, request.clone()).unwrap();
    let bytes = edited.to_bytes().unwrap();
    for op in [0x2461u16, 0x845e, 0x845d, 0x8460] {
        assert!(bytes.windows(2).any(|b| b == op.to_le_bytes()), "{op:x}");
    }
    assert_eq!(
        reopen(&edited)
            .set(path, request)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

fn switch_style(key: &'static str) {
    let path = "/body/p[3]/r[1]";
    let file = open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-text-structure.doc")
            .to_vec(),
    )
    .unwrap()
    .set(path, props! {Key::wire("rStyle")=>"IntenseReference"})
    .unwrap();
    assert_eq!(prop(&file, path, key).as_deref(), Some("true"));
    for props in [
        props! {Key::wire("rStyle")=>"Hyperlink", Key::wire(key)=>true},
        props! {Key::wire(key)=>true, Key::wire("rStyle")=>"Hyperlink"},
    ] {
        let edited = reopen(&file.set(path, props.clone()).unwrap());
        assert_eq!(prop(&edited, path, "rStyle").as_deref(), Some("Hyperlink"));
        assert_eq!(prop(&edited, path, key).as_deref(), Some("true"));
        assert_eq!(
            edited.set(path, props).unwrap().to_bytes().unwrap(),
            edited.to_bytes().unwrap()
        );
    }
}

#[test]
fn run_style_switch_preserves_requested_complex_bold() {
    switch_style("bold.cs");
}

#[test]
fn run_style_switch_preserves_requested_bold() {
    switch_style("bold");
}

#[test]
fn conflicting_format_keys_are_named() {
    let file = rich_doc();
    let source = open_bytes(file.clone()).unwrap();
    for (a, x, b, y) in [
        ("direction", "ltr", "rtl", "true"),
        ("fill", "FF0000", "shading", "00FF00"),
        ("kern", "10", "kern", "20"),
        ("font.latin", "Arial", "font", "Courier New"),
        ("kern", "20", "text", "abc"),
    ] {
        let e = source
            .set("/body/p[2]/r[1]", props! {Key::wire(a)=>x,Key::wire(b)=>y})
            .unwrap_err();
        assert!(e.message().contains(a) && e.message().contains(b), "{e}");
    }
    let e = source
        .set("/body/p[1]", props! {Key::wire("noproof")=>true})
        .unwrap_err();
    assert!(e.message().contains("noproof"), "{e}");
    assert_eq!(source.to_bytes().unwrap(), file);
}

#[test]
fn agreeing_direction_keys_share_one_paragraph_setting() {
    let file = layout_doc(1, ParagraphFormatting::default());
    for path in ["/body/p[2]", "/body/p[2]/r[1]"] {
        let both = props! {Key::wire("rtl")=>true,Key::wire("direction")=>"rtl"};
        let edited = file.set(path, both.clone()).unwrap();
        assert_eq!(prop(&edited, path, "direction").as_deref(), Some("rtl"));
        assert_eq!(
            reopen(&edited).set(path, both).unwrap().to_bytes().unwrap(),
            edited.to_bytes().unwrap()
        );
    }
}

#[test]
fn rtl_replay_keeps_explicit_leading_alignment() {
    use litchi_doc::body_text::ParagraphValue;
    use litchi_doc::parts::pap::Justification;

    let path = "/body/p[2]";
    let file = physical_layout(false, false);
    let source = file.to_bytes().unwrap();
    let commit = file
        .edit(|tx| {
            tx.set(
                path,
                props! { Key::wire("align") => "left", Key::wire("rtl") => true },
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
    let copy = replay(commit.file());
    let bytes = copy.to_bytes().unwrap();
    let doc = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
    let p = doc
        .paragraph_at(litchi_core::Position::new(1))
        .unwrap()
        .unwrap();
    assert!(ParagraphValue::Alignment(Justification::Left).matches(p.properties()));
    assert_eq!(prop(&copy, path, "indent").as_deref(), Some("14.4pt"));
}

#[test]
fn run_style_switch_reapplies_identical_direct_modifiers() {
    let path = "/body/p[3]/r[1]";
    let file = open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-text-structure.doc")
            .to_vec(),
    )
    .unwrap();
    let bold = file
        .set(
            path,
            props! {Key::wire("bold")=>true,Key::wire("bold.cs")=>true},
        )
        .unwrap();
    let request = props! {Key::wire("bold")=>true,Key::wire("rStyle")=>"Hyperlink",Key::wire("bold.cs")=>true};
    let saved = reopen(&bold.set(path, request.clone()).unwrap());
    for key in ["bold", "bold.cs"] {
        assert_eq!(prop(&saved, path, key).as_deref(), Some("true"));
    }
    assert_eq!(
        saved.to_bytes().unwrap(),
        saved.set(path, request).unwrap().to_bytes().unwrap()
    );
}

#[test]
fn paragraph_and_mark_direction_have_distinct_keys() {
    use litchi_ops::keys::paragraph;

    assert_eq!(paragraph::RTL.name(), "markRPr.rtl");
    assert_eq!(paragraph::LAYOUT_RTL.name(), "rtl");
}

fn directional_styles(rtl: bool, physical: bool) -> File {
    use litchi_doc::parts::pap::PhysicalJustification;
    let mut builder = Builder::new();
    for (name, bidi) in [("RtlRight", true), ("LtrRight", false)] {
        let pap = vec![
            0x41,
            0x24,
            u8::from(bidi),
            0x61,
            0x24,
            2,
            0x5e,
            0x84,
            120,
            0,
        ];
        builder
            .add_style(
                StyleDefinition::new(StyleKind::Paragraph, name)
                    .with_base_style(0)
                    .with_property_sets(vec![pap, vec![]]),
            )
            .unwrap();
    }
    builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "RtlPhysical")
                .with_base_style(0)
                .with_property_sets(vec![
                    vec![0x41, 0x24, 1, 0x0f, 0x84, 120, 0, 0x0e, 0x84, 80, 0],
                    vec![],
                ]),
        )
        .unwrap();
    builder
        .add_paragraph_with_format(
            "Sample",
            CharacterFormatting::default(),
            ParagraphFormatting {
                physical_justification: physical.then_some(PhysicalJustification::Right),
                left_indent: physical.then_some(1440),
                right_indent: physical.then_some(432),
                ..Default::default()
            },
        )
        .unwrap();
    let mut bytes = built(builder).to_bytes().unwrap();
    if physical {
        // Replace the builder's logical companions with Word 97 physical indents.
        for (logical, old, value) in [(0x5e, 0x0f, 1440u16), (0x5d, 0x0e, 432)] {
            let [lo, hi] = value.to_le_bytes();
            let i = bytes
                .windows(4)
                .position(|x| x == [logical, 0x84, lo, hi])
                .unwrap();
            bytes[i] = old;
        }
    }
    let name = if rtl { "RtlRight" } else { "LtrRight" };
    open_bytes(bytes)
        .unwrap()
        .set("/body/p[1]", props! {Key::wire("style")=>name})
        .unwrap()
}

#[test]
fn paragraph_style_changes_preserve_direct_physical_layout_in_both_orders() {
    let p = "/body/p[1]";
    for rtl in [false, true] {
        let file = directional_styles(rtl, true);
        let (style, align, start, end, same, opposite) = if rtl {
            ("LtrRight", "left", "21.6pt", "72pt", "true", "false")
        } else {
            ("RtlRight", "right", "72pt", "21.6pt", "false", "true")
        };
        let layout =
            |doc: &File| ["align", "indent", "rightIndent"].map(|key| prop(doc, p, key).unwrap());
        let before = layout(&file);
        assert_eq!(before, [align, start, end]);
        for mut keys in [
            vec![("style", style), ("rtl", same)],
            vec![("style", style), ("align", align), ("rtl", same)],
            vec![
                ("style", style),
                ("rtl", opposite),
                ("align", align),
                ("indent", start),
            ],
            vec![("style", style), ("align", align)],
            vec![("style", style), ("keepNext", "true")],
        ] {
            for _ in 0..2 {
                let props: Props<'_> = keys.iter().map(|&(k, v)| (Key::wire(k), v)).collect();
                let saved = reopen(
                    &file
                        .set(p, props.clone())
                        .unwrap_or_else(|e| panic!("{keys:?} {e}")),
                );
                assert_eq!(layout(&saved), before, "{keys:?}");
                assert_eq!(prop(&saved, p, "styleName").as_deref(), Some(style));
                let direction = keys
                    .iter()
                    .find(|(k, _)| *k == "rtl")
                    .map_or(opposite, |&(_, v)| v);
                assert_eq!(prop(&saved, p, "rtl").as_deref(), Some(direction));
                assert_eq!(
                    saved.to_bytes().unwrap(),
                    saved.set(p, props).unwrap().to_bytes().unwrap()
                );
                keys.reverse();
            }
        }
    }
}

#[test]
fn paragraph_style_supplies_the_other_indent_on_the_first_edit() {
    let file = directional_styles(false, false);
    let path = "/body/p[1]";
    let request = props! {Key::wire("style")=>"RtlPhysical", Key::wire("rtl")=>true, Key::wire("indent")=>"72pt"};
    let saved = reopen(&file.set(path, request.clone()).unwrap());
    assert_eq!(prop(&saved, path, "indent").as_deref(), Some("72pt"));
    assert_eq!(prop(&saved, path, "rightIndent").as_deref(), Some("6pt"));
    assert_eq!(
        saved.to_bytes().unwrap(),
        saved.set(path, request).unwrap().to_bytes().unwrap()
    );
}

#[test]
fn paragraph_style_direction_makes_inherited_alignment_explicit() {
    for rtl in [false, true] {
        let file = directional_styles(rtl, false);
        let saved = file
            .set("/body/p[1]", props! {Key::wire("rtl")=>!rtl})
            .unwrap();
        assert_eq!(
            prop(&reopen(&saved), "/body/p[1]", "align").as_deref(),
            Some("right")
        );
        // The stylesheet already contains this sprmPJc. The PAPX also needs it.
        let count = |file: &File| {
            file.to_bytes()
                .unwrap()
                .windows(3)
                .filter(|b| *b == [0x61, 0x24, 2])
                .count()
        };
        assert!(count(&saved) > count(&file));
    }
}

#[test]
fn run_style_color_can_be_overridden_with_auto() {
    let path = "/body/p[3]/r[1]";
    let file = open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-text-structure.doc")
            .to_vec(),
    )
    .unwrap();
    let linked = file
        .set(path, props! {Key::wire("rStyle")=>"Hyperlink"})
        .unwrap();
    assert!(prop(&linked, path, "color").is_some());
    for (source, props) in [
        (&linked, Props::new().with(Key::wire("color"), "auto")),
        (
            &file,
            Props::new()
                .with(Key::wire("rStyle"), "Hyperlink")
                .with(Key::wire("color"), "auto"),
        ),
        (
            &file,
            Props::new()
                .with(Key::wire("color"), "auto")
                .with(Key::wire("rStyle"), "Hyperlink"),
        ),
    ] {
        let saved = reopen(&source.set(path, props.clone()).unwrap());
        assert_eq!(prop(&saved, path, "rStyle").as_deref(), Some("Hyperlink"));
        assert_eq!(prop(&saved, path, "color"), None);
        assert_eq!(
            saved.to_bytes().unwrap(),
            saved.set(path, props).unwrap().to_bytes().unwrap()
        );
    }
}
