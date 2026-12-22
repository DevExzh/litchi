use super::{
    CharacterFormatting, Code, Cursor, File, ParagraphFormatting, body_texts, layout_doc,
    open_bytes, prop, reopen,
};
use litchi_doc::{Builder, StyleKind, writer::StyleDefinition};
use litchi_ops::{BatchMode, Key, Props, batch, create, props};

fn built(mut builder: Builder) -> File {
    let mut bytes = Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut bytes).unwrap();
    open_bytes(bytes.into_inner()).unwrap()
}

fn styled_doc() -> File {
    let mut builder = Builder::new();
    let index = builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Alternate")
                .with_base_style(0)
                .with_property_sets(vec![
                    vec![0x05, 0x24, 1, 0x61, 0x24, 2],
                    vec![0x35, 0x08, 1, 0x36, 0x08, 1],
                ]),
        )
        .unwrap();
    builder.add_paragraph("Plain").unwrap();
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
    built(builder)
}

#[test]
fn effective_direct_style_and_layout_are_a_byte_exact_noop() {
    let file = styled_doc();
    let before = file.to_bytes().unwrap();
    let edited = file
        .set(
            "/body/p[2]",
            props! {Key::wire("style")=>"Alternate",
            Key::wire("align")=>"right", Key::wire("keepLines")=>true},
        )
        .unwrap();
    assert!(edited.to_bytes().unwrap() == before);
}

#[test]
fn deferred_character_formatting_publishes_valid_stream_bounds() {
    for props in [
        Props::new().with(Key::wire("bold"), true),
        Props::new()
            .with(Key::wire("align"), "left")
            .with(Key::wire("bold"), true),
        Props::new()
            .with(Key::wire("keepNext"), false)
            .with(Key::wire("italic"), true),
    ] {
        let file = layout_doc(1, ParagraphFormatting::default());
        let edited = file.set("/body/p[1]", props).unwrap();
        let bytes = edited.to_bytes().unwrap();
        let doc = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
        assert_eq!(
            doc.fib().word_document_size().unwrap() as usize,
            doc.word_document().len()
        );
        let again = open_bytes(bytes)
            .unwrap()
            .set("/body/p[2]", props! {Key::wire("keepNext")=>true})
            .unwrap();
        assert_eq!(
            prop(&reopen(&again), "/body/p[2]", "keepNext").as_deref(),
            Some("true")
        );
    }
}

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    let result = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let back = reopen(result.file());
    assert_eq!(body_texts(&back), body_texts(file));
    assert_eq!(back.dump().unwrap().items(), dump.items());
    back
}

#[test]
fn compact_dump_flushes_paragraph_text_before_the_first_run() {
    for center in 1..=3 {
        for (bold, italic) in [(true, false), (false, true), (true, true)] {
            let mut builder = Builder::new();
            for i in 1..=3 {
                builder
                    .add_paragraph_with_format(
                        &format!("Paragraph{i}"),
                        CharacterFormatting {
                            bold: (i == 1 && bold).then_some(true),
                            italic: (i == 1 && italic).then_some(true),
                            ..Default::default()
                        },
                        ParagraphFormatting {
                            alignment: (i == center).then_some(1),
                            ..Default::default()
                        },
                    )
                    .unwrap();
            }
            let back = replay(&built(builder));
            for i in 1..=3 {
                let path = format!("/body/p[{i}]");
                assert_eq!(
                    prop(&back, &path, "align").as_deref(),
                    Some(if i == center { "center" } else { "left" })
                );
                let run = format!("{path}/r[1]");
                assert_eq!(
                    prop(&back, &run, "bold").as_deref() == Some("true"),
                    i == 1 && bold
                );
                assert_eq!(
                    prop(&back, &run, "italic").as_deref() == Some("true"),
                    i == 1 && italic
                );
            }
        }
    }
}
#[test]
fn repeated_layout_replays_within_default_snapshot_limits() {
    for (count, sparse) in [(150, false), (200, false), (200, true)] {
        let mut builder = Builder::new();
        for i in 0..count {
            let active = !sparse || i % 3 == 1;
            builder
                .add_paragraph_with_format(
                    &format!("Paragraph{i}"),
                    CharacterFormatting::default(),
                    ParagraphFormatting {
                        alignment: active.then_some(1),
                        left_indent: (active && sparse).then_some(120),
                        keep: (active && sparse).then_some(true),
                        ..Default::default()
                    },
                )
                .unwrap();
        }
        let file = built(builder);
        let back = replay(&file);
        assert!(file.dump().unwrap().items().len() <= count + 3);
        for i in 0..count {
            let path = format!("/body/p[{}]", i + 1);
            let active = !sparse || i % 3 == 1;
            assert_eq!(
                prop(&back, &path, "align").as_deref(),
                Some(if active { "center" } else { "left" })
            );
            assert_eq!(
                prop(&back, &path, "indent").as_deref(),
                (active && sparse).then_some("6pt")
            );
            assert_eq!(
                prop(&back, &path, "keepLines").as_deref() == Some("true"),
                active && sparse
            );
        }
    }
}

#[test]
fn direct_character_overrides_are_checked_against_the_proposed_style() {
    let file = styled_doc();
    for key in ["bold", "italic"] {
        let props = Props::new()
            .with(Key::wire("style"), "Alternate")
            .with(Key::wire("align"), "center")
            .with(Key::wire(key), false);
        let edited = reopen(&file.set("/body/p[1]", props.clone()).unwrap());
        assert_eq!(
            prop(&edited, "/body/p[1]", "align").as_deref(),
            Some("center")
        );
        assert_eq!(
            prop(&edited, "/body/p[1]", "styleName").as_deref(),
            Some("Alternate")
        );
        assert_eq!(
            prop(&edited, "/body/p[1]/r[1]", key).as_deref(),
            Some("false")
        );
        let other = if key == "bold" { "italic" } else { "bold" };
        assert_eq!(
            prop(&edited, "/body/p[1]/r[1]", other).as_deref(),
            Some("true")
        );
        assert_eq!(
            edited.set("/body/p[1]", props).unwrap().to_bytes().unwrap(),
            edited.to_bytes().unwrap()
        );
    }
}

#[test]
fn bare_json_distances_require_exact_decimal_input() {
    let file = layout_doc(1, ParagraphFormatting::default());
    for (key, number) in [
        ("spaceAfter", "31680.000000000001"),
        ("spaceBefore", "1e-500"),
        ("spaceAfter", "-1e-500"),
        ("indent", "20116800.0000000001"),
        ("rightIndent", "-1e-500"),
        ("firstLineIndent", "635.00000000000001"),
        ("spaceBefore", "20.0000000000000001"),
    ] {
        let raw = format!(r#"{{"{key}":{number}}}"#);
        let props: Props<'_> = serde_json::from_str(&raw).unwrap();
        assert_eq!(
            file.set("/body/p[2]", props).unwrap_err().code(),
            Code::InvalidValue,
            "{key} {number}"
        );
        let input = format!(r#"[{{"command":"set","path":"/body/p[2]","props":{raw}}}]"#);
        let items = batch::from_bytes(input.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let owned = items
            .into_iter()
            .map(|i| i.into_owned())
            .collect::<Vec<_>>();
        assert_eq!(
            file.batch(&owned, BatchMode::Atomic).unwrap_err().code(),
            Code::InvalidValue,
            "{key} {number}"
        );
    }
    for (number, expected) in [("5e1", "2.5pt"), ("-0.0", "0pt"), ("31680", "1584pt")] {
        let raw = format!(r#"{{"spaceAfter":{number}}}"#);
        let props: Props<'_> = serde_json::from_str(&raw).unwrap();
        let edited = reopen(&file.set("/body/p[2]", props).unwrap());
        assert_eq!(
            prop(&edited, "/body/p[2]", "spaceAfter").as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn distance_input_supports_lending_owned_and_typed_transports() {
    use litchi_ops::PropValue;
    use serde::Deserialize;
    use std::borrow::Cow;

    let json = r#"{"rightIndent":635,"spaceBefore":"12pt"}"#;
    let borrowed: Props<'_> = serde_json::from_str(json).unwrap();
    assert!(matches!(
        borrowed.get(Key::wire("spaceBefore")),
        Some(PropValue::Text(Cow::Borrowed("12pt")))
    ));
    let materialized: serde_json::Value = serde_json::from_str(json).unwrap();
    assert_eq!(Props::deserialize(&materialized).unwrap(), borrowed);
    let mut reader = serde_json::Deserializer::from_reader(Cursor::new(json.as_bytes()));
    assert_eq!(Props::deserialize(&mut reader).unwrap(), borrowed);
    let values = [("spaceBefore", "12pt")];
    let typed =
        serde::de::value::MapDeserializer::<_, serde::de::value::Error>::new(values.into_iter());
    assert_eq!(
        Props::deserialize(typed)
            .unwrap()
            .get(Key::wire("spaceBefore")),
        Some(&PropValue::from("12pt"))
    );

    let escaped = r#"{"space\u0041fter":31680.000000000001}"#;
    let value: Props<'_> = serde_json::from_str(escaped).unwrap();
    let file = layout_doc(1, ParagraphFormatting::default());
    assert_eq!(
        file.set("/body/p[1]", value).unwrap_err().code(),
        Code::InvalidValue
    );
}

#[test]
fn single_underline_replaces_every_inherited_non_single_pattern() {
    let mut patterns = std::collections::BTreeSet::new();
    for code in 2..=11 {
        let mut builder = Builder::new();
        let index = builder
            .add_style(
                StyleDefinition::new(StyleKind::Paragraph, "Alternate")
                    .with_base_style(0)
                    .with_property_sets(vec![vec![15, 0], vec![0x3e, 0x2a, code]]),
            )
            .unwrap();
        builder.add_paragraph("Plain").unwrap();
        builder
            .add_paragraph_with_format(
                "Inherited",
                CharacterFormatting::default(),
                ParagraphFormatting {
                    style_index: Some(index),
                    ..Default::default()
                },
            )
            .unwrap();
        let file = built(builder);
        let inherited = "/body/p[2]/r[1]";
        let token = prop(&file, inherited, "underline").unwrap();
        assert_ne!(token, "single");
        patterns.insert(token.clone());
        for layout in [false, true] {
            let mut request = Props::new()
                .with(Key::wire("style"), "Alternate")
                .with(Key::wire("underline"), "single");
            if layout {
                request.push(Key::wire("align"), "center");
            }
            let edited = reopen(&file.set("/body/p[1]", request.clone()).unwrap());
            assert_eq!(
                prop(&edited, "/body/p[1]/r[1]", "underline").as_deref(),
                Some("single"),
                "{token}"
            );
            assert_eq!(
                prop(&edited, inherited, "underline").as_deref(),
                Some(token.as_str())
            );
            assert!(
                edited
                    .set("/body/p[1]", request)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == edited.to_bytes().unwrap()
            );
        }
        let changed = reopen(
            &file
                .set(inherited, props! { Key::wire("underline")=>"single" })
                .unwrap(),
        );
        assert_eq!(
            prop(&changed, inherited, "underline").as_deref(),
            Some("single")
        );
    }
    assert_eq!(patterns.len(), 8);
}

#[test]
fn paragraph_only_growth_keeps_the_next_reopened_edit_valid() {
    let bytes = include_bytes!("../../../../test-data/ole/doc/FloatingPictures.doc");
    let source = open_bytes(bytes.to_vec()).unwrap();
    for also_bold in [false, true] {
        let mut props = Props::new().with(Key::wire("style"), "Normal");
        if also_bold {
            props.push(Key::wire("bold"), false);
        }
        let edited = source.set("/body/p[2]", props).unwrap();
        let output = edited.to_bytes().unwrap();
        let doc = litchi_doc::Package::from_bytes(&output).unwrap().document();
        assert_eq!(
            doc.fib().word_document_size().unwrap() as usize,
            doc.word_document().len()
        );
        let again = open_bytes(output)
            .unwrap()
            .set("/body/p[1]", props! {Key::wire("keepNext")=>true})
            .unwrap();
        assert_eq!(
            prop(&reopen(&again), "/body/p[1]", "keepNext").as_deref(),
            Some("true")
        );
        assert_eq!(body_texts(&again), body_texts(&source));
    }
}

#[test]
fn distinct_indents_and_alternating_character_overrides_replay_together() {
    for unique in [false, true] {
        let mut builder = Builder::new();
        for i in 0..200 {
            builder
                .add_paragraph_with_format(
                    &format!("Paragraph {i} 組"),
                    CharacterFormatting {
                        bold: (i % 2 == 0).then_some(true),
                        italic: (i % 2 == 1).then_some(true),
                        ..Default::default()
                    },
                    ParagraphFormatting {
                        alignment: Some(1),
                        left_indent: Some(if unique { (i + 1) * 20 } else { 120 }),
                        ..Default::default()
                    },
                )
                .unwrap();
        }
        let file = built(builder);
        let dump = file.dump().unwrap();
        let commit = create(litchi_core::FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let back = reopen(commit.file());
        assert_eq!(body_texts(&back), body_texts(&file));
        assert_eq!(back.dump().unwrap().items(), dump.items());
        assert!(dump.items().len() <= if unique { 405 } else { 206 });
        for i in 0..200 {
            let path = format!("/body/p[{}]", i + 1);
            let run = format!("{path}/r[1]");
            assert_eq!(
                prop(&back, &path, "indent"),
                Some(format!("{}pt", if unique { i + 1 } else { 6 }))
            );
            assert_eq!(
                prop(&back, &run, "bold").as_deref() == Some("true"),
                i % 2 == 0
            );
            assert_eq!(
                prop(&back, &run, "italic").as_deref() == Some("true"),
                i % 2 == 1
            );
        }
    }
}

#[test]
fn grouped_appends_and_layout_keep_atomic_limits_paths_and_inverse() {
    use litchi_ops::{BatchItem, EditOptions, ItemResult, transaction::SemanticLimits};
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let source = file.to_bytes().unwrap();
    let mut commands = Vec::new();
    for i in 2..=12 {
        let mut add = BatchItem::new("add");
        add.parent = Some("/body".into());
        add.kind = Some("paragraph".into());
        add.props = Some(Props::new().with(Key::wire("text"), format!("row {i}")));
        commands.push(add);
    }
    for i in 2..=12 {
        let mut layout = BatchItem::new("set");
        layout.path = Some(format!("/body/p[{i}]").into());
        layout.props = Some(
            Props::new()
                .with(Key::wire("indent"), format!("{i}pt"))
                .with(Key::wire("keepNext"), true),
        );
        commands.push(layout);
    }
    let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
    assert_eq!(commit.diagnostics().commits(), 2);
    for i in 2..=12 {
        let ItemResult::Applied(added) = &commit.value()[i - 2] else {
            panic!("missing append result")
        };
        assert_eq!(
            added.path.as_ref().unwrap().to_string(),
            format!("/body/p[{i}]")
        );
        assert_eq!(
            prop(commit.file(), &format!("/body/p[{i}]"), "indent"),
            Some(format!("{i}pt"))
        );
    }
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
    for limits in [
        SemanticLimits::builder().max_operations(10).unwrap(),
        SemanticLimits::builder().max_snapshot_bytes(1024).unwrap(),
        SemanticLimits::builder().max_staged_bytes(3).unwrap(),
    ] {
        let options = EditOptions::new().semantic_limits(limits.build().unwrap());
        assert_eq!(
            file.batch_with_options(&commands, BatchMode::Atomic, options)
                .unwrap_err()
                .code(),
            Code::LimitExceeded
        );
        assert_eq!(file.to_bytes().unwrap(), source);
    }
    let mut failure = BatchItem::new("set");
    failure.path = Some("/body/p[6]".into());
    failure.props = Some(Props::new().with(Key::wire("indent"), "1585pt"));
    commands.push(failure);
    let err = file.batch(&commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    assert_eq!(err.item(), Some(commands.len() - 1));
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn tabbed_paragraphs_with_alternating_format_replay_within_the_default_budget() {
    for layout in [true, false] {
        let mut builder = Builder::new();
        for i in 0..if layout { 600 } else { 200 } {
            builder
                .add_paragraph_with_format(
                    &format!("P{i}\tcol2\tvalue"),
                    CharacterFormatting {
                        bold: (i % 2 == 0).then_some(true),
                        italic: (i % 2 == 1).then_some(true),
                        ..Default::default()
                    },
                    ParagraphFormatting {
                        alignment: layout.then_some(1 + i as u8 % 2),
                        ..Default::default()
                    },
                )
                .unwrap();
        }
        let file = built(builder);
        if !layout {
            let dump = file.dump().unwrap();
            assert_eq!(dump.items().len(), 401);
        }
        let _ = replay(&file);
    }
}

#[test]
fn appended_run_changes_are_reported_individually_and_never_reach_the_next_mark() {
    use litchi_ops::{BatchItem, ItemResult};
    let base = create(litchi_core::FileFormat::Doc).unwrap();
    let mut commands = Vec::new();
    for i in 2..=5 {
        let mut add = BatchItem::new("add");
        add.parent = Some("/body".into());
        add.kind = Some("paragraph".into());
        add.props = Some(Props::new().with(Key::wire("text"), format!("row {i}")));
        commands.push(add);
        let mut format = BatchItem::new("set");
        format.path = Some(format!("/body/p[{i}]/r[1]").into());
        format.props = Some(Props::new().with(Key::wire("bold"), i % 2 == 0));
        commands.push(format);
    }
    let commit = base.batch(&commands, BatchMode::Atomic).unwrap();
    let back = reopen(commit.file());
    for (offset, pair) in commit.value().chunks_exact(2).enumerate() {
        let ItemResult::Applied(set) = &pair[1] else {
            panic!("expected run result")
        };
        assert_eq!(set.changed, offset % 2 == 0);
        let path = format!("/body/p[{}]/r[1]", offset + 2);
        assert_eq!(
            prop(&back, &path, "bold").as_deref() == Some("true"),
            offset % 2 == 0
        );
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        base.to_bytes().unwrap()
    );
    commands[5].props = Some(Props::new().with(Key::wire("underline"), "wave"));
    let err = base.batch(&commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert_eq!(err.item(), Some(5));
}

#[test]
fn dump_groups_the_run_created_by_replay_and_reports_mixed_source_formatting() {
    let mut builder = Builder::new();
    let bold = CharacterFormatting {
        bold: Some(true),
        ..Default::default()
    };
    let layout = ParagraphFormatting {
        alignment: Some(1),
        ..Default::default()
    };
    builder
        .add_paragraph_runs(
            vec![
                ("first".to_owned(), bold.clone()),
                (" second".to_owned(), CharacterFormatting::default()),
            ],
            layout.clone(),
        )
        .unwrap();
    builder
        .add_paragraph_with_format("third", bold, layout)
        .unwrap();
    let source = built(builder);
    let dump = source.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|warning| warning.code() == Code::UnsupportedProperty)
    );
    let back = replay(&source);
    for i in [1, 2] {
        assert_eq!(
            prop(&back, &format!("/body/p[{i}]/r[1]"), "bold").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn distinct_run_overrides_share_the_append_edit_even_when_each_pair_repeats() {
    for (n, combinations) in [(196, 196), (200, 200), (400, 200), (400, 64)] {
        let mut builder = Builder::new();
        for i in 0..n {
            let group = i % combinations;
            builder
                .add_paragraph_with_format(
                    &format!("p{i}漢{n}"),
                    CharacterFormatting {
                        font_size: Some(20 + (group % 20) as u16),
                        color: Some(((group + 10) as u8, 0x45, 0x56)),
                        bold: (group % 2 == 0).then_some(true),
                        underline: (group % 2 == 0).then_some(true),
                        italic: (group % 2 != 0).then_some(true),
                        ..Default::default()
                    },
                    ParagraphFormatting {
                        left_indent: Some(i + 1),
                        alignment: Some(if i % 3 == 0 { 1 } else { 2 }),
                        space_after: Some(20 + (i % 3) as u16 * 3),
                        ..Default::default()
                    },
                )
                .unwrap();
        }
        let source = built(builder);
        let dump = source.dump().unwrap();
        let blank = create(litchi_core::FileFormat::Doc).unwrap();
        let commit = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        if combinations > 64 {
            assert_eq!(dump.items().len(), 3 * n as usize);
            assert_eq!(commit.diagnostics().commits(), 4);
            assert!(commit.diagnostics().snapshot_bytes() < 12 * 1024 * 1024);
        }
        let back = reopen(commit.file());
        assert_eq!(back.dump().unwrap().items(), dump.items());
        assert_eq!(body_texts(&back), body_texts(&source));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            blank.to_bytes().unwrap()
        );
    }
}

#[test]
fn blank_doc_replay_registers_missing_fonts_for_grouped_and_appended_runs() {
    for (n, layout) in [(4, true), (5, false), (75, true)] {
        let mut builder = Builder::new();
        let mut names = Vec::new();
        for i in 0..n {
            let name = if n == 4 || i % 2 == 0 {
                "Arial"
            } else {
                "Courier New"
            };
            names.push(name);
            builder
                .add_paragraph_with_format(
                    &format!("row {i}"),
                    CharacterFormatting {
                        font_name: Some(name.to_owned()),
                        bold: Some(i % 2 == 0),
                        italic: Some(i % 2 == 1),
                        color: (n > 5).then_some((i as u8, 0x45, 0x56)),
                        ..Default::default()
                    },
                    ParagraphFormatting {
                        alignment: layout.then_some(1),
                        ..Default::default()
                    },
                )
                .unwrap();
        }
        let source = built(builder);
        let dump = source.dump().unwrap();
        let blank = reopen(&create(litchi_core::FileFormat::Doc).unwrap());
        let bytes = blank.to_bytes().unwrap();
        let mut existing = Builder::new();
        existing.add_paragraph("existing").unwrap();
        let used = built(existing);
        let previous = used.to_bytes().unwrap();
        assert_eq!(
            used.batch(dump.items(), BatchMode::Atomic)
                .unwrap_err()
                .code(),
            Code::NotFound
        );
        assert_eq!(used.to_bytes().unwrap(), previous);
        let commit = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let back = reopen(commit.file());
        assert_eq!(dump.items(), back.dump().unwrap().items());
        assert_eq!(body_texts(&source), body_texts(&back));
        let package = litchi_doc::Package::from_bytes(&back.to_bytes().unwrap()).unwrap();
        let native = package.document();
        for paragraph in native.paragraphs().unwrap() {
            for run in paragraph.runs().unwrap() {
                let index = run.font_index().unwrap();
                assert_eq!(run.properties().font_index_other, Some(index));
            }
        }
        for (i, name) in names.iter().enumerate() {
            let path = format!("/body/p[{}]/r[1]", i + 1);
            assert_eq!(prop(&back, &path, "font").as_deref(), Some(*name));
            assert_eq!(
                prop(&back, &path, "bold").as_deref() == Some("true"),
                i % 2 == 0
            );
        }
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), bytes);
        assert_eq!(
            commit.patch().apply(&restored).unwrap().to_bytes().unwrap(),
            back.to_bytes().unwrap()
        );
        assert_eq!(
            blank
                .batch(&dump.items()[1..], BatchMode::Atomic)
                .unwrap_err()
                .code(),
            Code::NotFound
        );
    }
}

#[test]
fn explicit_false_survives_the_last_selector_chunk() {
    for n in [64, 65, 66, 129, 193] {
        for bold in [true, false] {
            let mut writer = Builder::new();
            for i in 0..n {
                writer
                    .add_paragraph_with_format(
                        &format!("P{i}"),
                        CharacterFormatting {
                            bold: bold.then_some(false),
                            italic: (!bold).then_some(false),
                            ..Default::default()
                        },
                        ParagraphFormatting {
                            alignment: Some(1),
                            ..Default::default()
                        },
                    )
                    .unwrap();
            }
            let back = replay(&built(writer));
            assert_eq!(
                prop(
                    &back,
                    &format!("/body/p[{n}]/r[1]"),
                    if bold { "bold" } else { "italic" }
                )
                .as_deref(),
                Some("false")
            );
        }
    }
}

#[test]
fn repeated_layout_and_character_groups_share_one_snapshot_budget() {
    let mut writer = Builder::new();
    for i in 1..=900 {
        let group = i % 64;
        writer
            .add_paragraph_with_format(
                &format!("Body {i} fields"),
                CharacterFormatting {
                    bold: Some(true),
                    color: Some(((10 + group) as u8, 0x44, 0x88)),
                    font_name: Some("Arial".to_owned()),
                    ..Default::default()
                },
                ParagraphFormatting {
                    left_indent: Some(20 * (1 + group)),
                    alignment: Some(1),
                    ..Default::default()
                },
            )
            .unwrap();
    }
    let source = built(writer);
    let dump = source.dump().unwrap();
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let c = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(c.diagnostics().commits(), 4);
    assert!(c.diagnostics().snapshot_bytes() < 16 * 1024 * 1024);
    assert_eq!(reopen(c.file()).dump().unwrap().items(), dump.items());
    assert_eq!(
        c.patch()
            .inverse()
            .apply(c.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
}

#[test]
fn invalid_font_reports_the_assignment_index_in_an_append_batch() {
    use litchi_ops::BatchItem;
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let before = blank.to_bytes().unwrap();
    for n in [1, 2, 4, 9, 16] {
        for bad in ["x".repeat(108), "bad\0suffix".to_owned(), "📝".repeat(54)] {
            let mut meta = BatchItem::new("meta");
            meta.dump_version = Some(2);
            let mut commands = vec![meta];
            for i in 1..=n {
                let mut add = BatchItem::new("add");
                add.kind = Some("paragraph".into());
                add.parent = Some("/body".into());
                add.props = Some(Props::new().with(Key::wire("text"), "sample"));
                commands.push(add);
                let mut set = BatchItem::new("set");
                set.path = Some(format!("/body/p[{}]/r[1]", i + 1).into());
                set.props = Some(Props::new().with(
                    Key::wire("font"),
                    if i == n { bad.as_str() } else { "Arial" },
                ));
                commands.push(set);
            }
            let err = blank.batch(&commands, BatchMode::Atomic).unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
            assert_eq!(err.item(), Some(2 * n));
            assert_eq!(blank.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn dump_replays_complete_font_records_including_symbol_charsets() {
    use litchi_doc::{
        parts::fonts::{FontFamily, FontPitch},
        writer::font_table::FontDefinition,
    };
    let mut writer = Builder::new();
    for (name, alternate, charset) in [
        ("Symbol", None, 2),
        ("Wingdings", Some("Symbol"), 2),
        ("MS Mincho", Some("ＭＳ 明朝"), 128),
        ("Times New Roman", Some("Times"), 161),
    ] {
        assert!(writer.define_font(FontDefinition {
            name,
            alternate,
            charset,
            family: FontFamily::Swiss,
            pitch: FontPitch::Variable,
            panose: [2, 11, 6, 4, 2, 2, 2, 2, 2, 4]
        }));
        writer
            .add_paragraph_with_format(
                "ABCXYZabcxyz",
                CharacterFormatting {
                    font_name: Some(name.to_owned()),
                    ..Default::default()
                },
                ParagraphFormatting {
                    alignment: Some(1),
                    ..Default::default()
                },
            )
            .unwrap();
    }
    let source = built(writer);
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty());
    let wire = serde_json::to_vec(&dump).unwrap();
    let items = batch::from_bytes(&wire, &batch::SourceLimits::default()).unwrap();
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let before = blank.to_bytes().unwrap();
    assert!(items[0].doc_fonts.is_some());
    for invalid in ["!", "AA==", "AAAAAA=="] {
        let mut bad = items.clone();
        bad[0].doc_fonts = Some(invalid.into());
        let error = blank.batch(&bad, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.item(), Some(0));
        assert_eq!(blank.to_bytes().unwrap(), before);
    }
    let mut misplaced = items.clone();
    misplaced.swap(0, 1);
    let error = blank.batch(&misplaced, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), Code::InvalidArgument);
    assert_eq!(blank.to_bytes().unwrap(), before);
    assert_eq!(
        source.batch(&items, BatchMode::Atomic).unwrap_err().code(),
        Code::UnsupportedCapability
    );
    let commit = blank.batch(&items, BatchMode::Atomic).unwrap();
    let back = reopen(commit.file());
    assert_eq!(back.dump().unwrap().items(), dump.items());
    let records = |file: &File| {
        let p = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let doc = p.document();
        let table = doc.font_table().unwrap().unwrap();
        doc.paragraphs()
            .unwrap()
            .iter()
            .map(|p| {
                table
                    .get(p.runs().unwrap()[0].font_index().unwrap())
                    .unwrap()
                    .clone()
            })
            .collect::<Vec<_>>()
    };
    assert_eq!(records(&source), records(&back));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
}

#[test]
fn unused_font_records_with_the_same_primary_name_do_not_block_replay() {
    // The first Times New Roman record is used for this text. Other
    // entries with the same name carry a different character set.
    let bytes = include_bytes!("../../../../test-data/ole/doc/documentProperties.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let back = replay(&file);
    assert_eq!(
        prop(&back, "/body/p[1]/r[1]", "font").as_deref(),
        Some("Times New Roman")
    );
}

#[test]
fn invalid_font_attributes_are_refused_at_the_declaration_without_publication() {
    use base64::{Engine, engine::general_purpose::STANDARD};
    use litchi_doc::{parts::fonts::FontTable, writer::font_table::generate_minimal_font_table};
    use litchi_ops::BatchItem;
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let before = blank.to_bytes().unwrap();
    for (ffid, weight, charset) in [
        (0x16, -1_i16, 0),
        (0x16, 1001, 0),
        (0x16, 400, 3),
        (0x17, 400, 0),
        (0x66, 400, 0),
        (0x76, 400, 0),
        (0x96, 400, 0),
    ] {
        let mut bytes = generate_minimal_font_table();
        bytes[5] = ffid;
        bytes[6..8].copy_from_slice(&weight.to_le_bytes());
        bytes[8] = charset;
        // The reader deliberately retains these records for inspection.
        assert!(FontTable::parse(&bytes).is_ok());
        let mut meta = BatchItem::new("meta");
        meta.dump_version = Some(2);
        meta.doc_fonts = Some(STANDARD.encode(&bytes).into());
        let err = blank.batch(&[meta], BatchMode::Atomic).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.item(), Some(0));
        assert_eq!(blank.to_bytes().unwrap(), before);
    }
}

/// Give the generated stylesheet and font table a nonstandard default.
/// The writer ordinarily reserves the first slot for Times New Roman.
fn default_font_document(name: &str, index: u16, mixed: bool) -> File {
    use litchi_cfb::{OleFile, OleWriter};
    use litchi_doc::writer::font_table::FontTableBuilder;
    let mut builder = Builder::new();
    for i in 0..4 {
        builder
            .add_paragraph_with_format(
                &format!("ABCXYZ{i}"),
                CharacterFormatting {
                    font_name: match (mixed, i) {
                        (true, 1) => Some("Times New Roman".to_owned()),
                        (true, 3) => Some("Arial".to_owned()),
                        _ => None,
                    },
                    ..Default::default()
                },
                ParagraphFormatting::default(),
            )
            .unwrap();
    }
    let bytes = built(builder).to_bytes().unwrap();
    let mut ole = OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default()).unwrap();
    let mut word = ole.open_stream(&["WordDocument"]).unwrap();
    let table_name = if word[11] & 2 == 0 {
        "0Table"
    } else {
        "1Table"
    };
    let mut table = ole.open_stream(&[table_name]).unwrap();
    let mut records = FontTableBuilder::new();
    records.get_or_add("Arial");
    records.get_or_add(name);
    let data = records.generate();
    let first = 5 + usize::from(data[4]);
    let second = first + 1 + usize::from(data[first]);
    let mut symbol = if name == "Arial" {
        data[first..second].to_vec()
    } else {
        data[second..].to_vec()
    };
    symbol[4] = 2;
    let mut fonts = data[..4].to_vec();
    fonts[0] = 3;
    if index == 0 {
        fonts.extend(symbol);
        fonts.extend_from_slice(&data[first..second]);
        fonts.extend_from_slice(&data[4..first]);
    } else {
        fonts.extend_from_slice(&data[4..second]);
        fonts.extend(symbol);
    }
    let stsh = usize::try_from(u32::from_le_bytes(word[162..166].try_into().unwrap())).unwrap();
    for slot in [14, 16, 18] {
        table[stsh + slot..stsh + slot + 2].copy_from_slice(&index.to_le_bytes());
    }
    word[274..278].copy_from_slice(&(table.len() as u32).to_le_bytes());
    word[278..282].copy_from_slice(&(fonts.len() as u32).to_le_bytes());
    table.extend(fonts);
    let mut writer = OleWriter::new();
    for path in ole.list_streams() {
        let path = path.iter().map(String::as_str).collect::<Vec<_>>();
        let original = ole.open_stream(&path).unwrap();
        let contents = if path == ["WordDocument"] {
            &word
        } else if path == [table_name] {
            &table
        } else {
            &original
        };
        writer.create_stream(&path, contents).unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    open_bytes(output.into_inner()).unwrap()
}

#[test]
fn strict_replay_keeps_the_effective_symbol_font_of_inherited_and_mixed_runs() {
    for name in ["Symbol", "Wingdings"] {
        for (index, mixed) in [(0, false), (0, true), (2, true)] {
            let source = default_font_document(name, index, mixed);
            let dump = source.dump().unwrap();
            assert!(dump.warnings().is_empty());
            assert!(dump.items()[0].doc_fonts.is_some());
            let wire = serde_json::to_vec(&dump).unwrap();
            let items = batch::from_bytes(&wire, &batch::SourceLimits::default()).unwrap();
            let blank = create(litchi_core::FileFormat::Doc).unwrap();
            let commit = blank.batch(&items, BatchMode::Atomic).unwrap();
            let back = reopen(commit.file());
            let effective = |file: &File| {
                let package = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
                let doc = package.document();
                let default = u16::try_from(doc.stylesheet().unwrap().header().ascii_font).unwrap();
                let fonts = doc.font_table().unwrap().unwrap();
                doc.paragraphs()
                    .unwrap()
                    .iter()
                    .map(|p| {
                        let index = p.runs().unwrap()[0].font_index().unwrap_or(default);
                        fonts.get(index).unwrap().clone()
                    })
                    .collect::<Vec<_>>()
            };
            let original = effective(&source);
            assert_eq!(original[0].name(), name);
            assert_eq!(original[0].charset(), 2);
            assert_eq!(original, effective(&back));
            let again = back.dump().unwrap();
            assert!(again.warnings().is_empty());
            assert_eq!(dump.items(), again.items());
            assert_eq!(
                blank.to_bytes().unwrap(),
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
            );
        }
    }
}

#[test]
fn invalid_inherited_font_index_is_not_silently_assigned_to_the_blank_font() {
    let source = default_font_document("Symbol", 42, false);
    assert_eq!(
        source.dump().unwrap_err().code(),
        Code::UnsupportedCapability
    );
}

#[test]
fn dump_carries_inherited_formatting_including_strike() {
    let mut writer = Builder::new();
    let parent = writer
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Parent style")
                .with_base_style(0)
                .with_property_sets(vec![
                    vec![0x05, 0x24, 1, 0x61, 0x24, 2, 0x14, 0xa4, 120, 0],
                    vec![
                        0x35, 8, 1, 0x36, 8, 1, 0x43, 0x4a, 28, 0, 0x3e, 0x2a, 1, 0x37, 8, 1, 0x70,
                        0x68, 0x12, 0x34, 0x56, 0,
                    ],
                ]),
        )
        .unwrap();
    let child = writer
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Child style").with_base_style(parent),
        )
        .unwrap();
    writer
        .add_paragraph_with_format(
            "inherited",
            CharacterFormatting::default(),
            ParagraphFormatting {
                style_index: Some(child),
                ..Default::default()
            },
        )
        .unwrap();
    let source = built(writer);
    let dump = source.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|error| error.property_wire() == Some("strike"))
    );
    let result = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let back = reopen(result.file());
    for (path, keys) in [
        ("/body/p[1]", &["align", "spaceAfter", "keepLines"][..]),
        (
            "/body/p[1]/r[1]",
            &["bold", "italic", "size", "underline", "color", "strike"][..],
        ),
    ] {
        for key in keys {
            let value = prop(&source, path, key).unwrap();
            assert_eq!(prop(&back, path, key), Some(value), "{key}");
        }
    }
}

#[test]
fn inherited_and_explicit_fonts_with_conflicting_charsets_are_ambiguous() {
    let source = default_font_document("Arial", 2, true);
    assert_eq!(
        source.dump().unwrap_err().code(),
        Code::UnsupportedCapability
    );
}

fn strict_doc_roundtrip(source: &File) -> File {
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let wire = serde_json::to_vec(&dump).unwrap();
    let items = batch::from_bytes(&wire, &batch::SourceLimits::default()).unwrap();
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let commit = blank.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
    let back = reopen(commit.file());
    assert_eq!(back.dump().unwrap().items(), dump.items());
    back
}

#[test]
fn explicit_latin_font_keeps_the_inherited_east_asian_face() {
    use base64::{Engine, engine::general_purpose::STANDARD};
    use litchi_doc::writer::font_table::FontTableBuilder;
    use litchi_ops::BatchItem;
    let mut fonts = FontTableBuilder::new();
    fonts.get_or_add("MS Mincho");
    let data = fonts.generate();
    let mut table = vec![1, 0, 0, 0];
    table.extend_from_slice(&data[5 + usize::from(data[4])..]);
    table[8] = 128;
    let mut meta = BatchItem::new("meta");
    meta.dump_version = Some(2);
    meta.doc_fonts = Some(STANDARD.encode(table).into());
    let mut text = BatchItem::new("set");
    text.path = Some("/body/p[1]".into());
    text.props = Some(Props::new().with(Key::wire("text"), "漢字 한글 テスト"));
    let mut font = BatchItem::new("set");
    font.path = Some("/body/p[1]/r[1]".into());
    font.props = Some(Props::new().with(Key::wire("font"), "Times New Roman"));
    let mut file = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .batch(&[meta, text, font], BatchMode::Atomic)
        .unwrap()
        .into_file();
    for _ in 0..2 {
        file = strict_doc_roundtrip(&file);
        let doc = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap())
            .unwrap()
            .document();
        let p = doc.paragraphs().unwrap();
        let run = &p[0].runs().unwrap()[0];
        assert_eq!(
            doc.font_name(run.font_index().unwrap()).unwrap(),
            Some("Times New Roman")
        );
        assert_eq!(run.properties().font_index_fe, None);
        assert_eq!(doc.font_name(0).unwrap(), Some("MS Mincho"));
    }
}

#[test]
fn ordinary_ascii_assignment_does_not_acquire_a_complex_script_font_on_replay() {
    let mut writer = Builder::new();
    writer.add_paragraph("עברית").unwrap();
    writer
        .add_paragraph_with_format(
            "control",
            CharacterFormatting {
                font_name: Some("Courier New".into()),
                ..Default::default()
            },
            ParagraphFormatting::default(),
        )
        .unwrap();
    let source = built(writer);
    let mut file = source
        .set("/body/p[1]/r[1]", props! {Key::wire("font")=>"Courier New"})
        .unwrap();
    for _ in 0..2 {
        file = strict_doc_roundtrip(&file);
        let doc = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap())
            .unwrap()
            .document();
        let p = doc.paragraphs().unwrap();
        let run = &p[0].runs().unwrap()[0];
        assert_eq!(
            doc.font_name(run.font_index().unwrap()).unwrap(),
            Some("Courier New")
        );
        assert_eq!(run.properties().font_index_other, None);
        assert_eq!(run.properties().font_index_bidi, None);
    }
}

#[test]
fn sparse_doc_fonts_preserve_the_direct_modifier_set_through_two_replays() {
    use litchi_doc::writer::font_table::direct_font_slots;
    use litchi_ops::BatchItem;
    let mut meta = BatchItem::new("meta");
    meta.dump_version = Some(2);
    let mut items = vec![meta];
    let faces = ["Courier New", "MS Mincho", "Arial", "David"];
    for i in 0..32 {
        let mut add = BatchItem::new("add");
        add.parent = Some("/body".into());
        add.kind = Some("paragraph".into());
        add.props = Some(Props::new().with(Key::wire("text"), "Latin 漢字 עברית"));
        items.push(add);
        let mut layout = BatchItem::new("set");
        layout.path = Some(format!("/body/p[{}]", i + 2).into());
        layout.props = Some(Props::new().with(Key::wire("align"), "center"));
        items.push(layout);
        if i % 16 != 0 {
            let mut names = vec![String::new()];
            for (bit, name) in faces.iter().enumerate() {
                names.push(if i & (1 << bit) != 0 {
                    name.to_string()
                } else {
                    String::new()
                });
            }
            let mut font = BatchItem::new("set");
            font.path = Some(format!("/body/p[{}]/r[1]", i + 2).into());
            font.props = Some(Props::new().with(Key::wire("font"), names));
            items.push(font);
        }
    }
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let mut file = blank.batch(&items, BatchMode::Atomic).unwrap().into_file();
    for _ in 0..2 {
        file = strict_doc_roundtrip(&file);
        let doc = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap())
            .unwrap()
            .document();
        for (i, p) in doc.paragraphs().unwrap().iter().skip(1).enumerate() {
            let slots = direct_font_slots(&doc, &p.runs().unwrap()[0]).unwrap();
            assert_eq!(slots[0], None);
            for (bit, name) in faces.iter().enumerate() {
                let actual = slots[bit + 1].and_then(|index| doc.font_name(index).unwrap());
                assert_eq!(actual, (i & (1 << bit) != 0).then_some(*name));
            }
        }
    }
}

#[test]
fn doc_font_replay_rejects_a_missing_record_even_for_a_scalar_assignment() {
    let mut writer = Builder::new();
    writer
        .add_paragraph_with_format(
            "first",
            CharacterFormatting {
                font_name: Some("Arial".into()),
                ..Default::default()
            },
            ParagraphFormatting::default(),
        )
        .unwrap();
    let mut bytes = built(writer).to_bytes().unwrap();
    // A single font name stands for the legacy, ASCII and other modifiers.
    // Keep all three equal so this still qualifies for the scalar shortcut.
    let modifiers = [0x3d, 0x4a, 1, 0, 0x4f, 0x4a, 1, 0, 0x51, 0x4a, 1, 0];
    let start = bytes
        .windows(modifiers.len())
        .position(|window| window == modifiers)
        .unwrap();
    for offset in [2, 6, 10] {
        bytes[start + offset] = 91;
    }
    let file = open_bytes(bytes).unwrap();
    assert_eq!(body_texts(&file)[0], "first");
    assert_eq!(file.dump().unwrap_err().code(), Code::UnsupportedCapability);
}

#[test]
fn doc_font_replay_verifies_direct_slots_alongside_paragraph_style_and_overrides() {
    use litchi_doc::writer::font_table::direct_font_slots;
    use litchi_ops::BatchItem;
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let mut meta = BatchItem::new("meta");
    meta.dump_version = Some(2);
    let mut text = BatchItem::new("set");
    text.path = Some("/body/p[1]".into());
    text.props = Some(Props::new().with(Key::wire("text"), "first 漢字 עברית"));
    for style in ["style", "styleId"] {
        for faces in [
            ["", "Arial", "", "", ""],
            ["Arial", "Arial", "", "Arial", ""],
            ["", "", "MS Mincho", "", "David"],
            ["", "Arial", "MS Mincho", "Courier New", "David"],
        ] {
            let mut set = BatchItem::new("set");
            set.path = text.path.clone();
            set.props = Some(
                Props::new()
                    .with(Key::wire(style), "Normal")
                    .with(Key::wire("font"), faces.to_vec())
                    .with(Key::wire("bold"), true)
                    .with(Key::wire("italic"), false),
            );
            let commit = blank
                .batch([&meta, &text, &set], BatchMode::Atomic)
                .unwrap();
            let file = reopen(commit.file());
            for saved in [&file, &strict_doc_roundtrip(&file)] {
                let doc = litchi_doc::Package::from_bytes(&saved.to_bytes().unwrap())
                    .unwrap()
                    .document();
                let paragraphs = doc.paragraphs().unwrap();
                let paragraph = &paragraphs[0];
                assert_eq!(paragraph.properties().style_index.unwrap_or(0), 0);
                let run = &paragraph.runs().unwrap()[0];
                assert_eq!(run.bold(), Some(true));
                assert_eq!(run.italic(), Some(false));
                let actual = direct_font_slots(&doc, run).unwrap();
                for (slot, face) in actual.into_iter().zip(faces) {
                    let name = slot.and_then(|index| doc.font_name(index).unwrap());
                    assert_eq!(name, (!face.is_empty()).then_some(face));
                }
            }
        }
    }
}

#[test]
fn malformed_doc_font_lists_are_atomic_and_confined_to_blank_replay() {
    use litchi_ops::BatchItem;
    let blank = create(litchi_core::FileFormat::Doc).unwrap();
    let before = blank.to_bytes().unwrap();
    let mut meta = BatchItem::new("meta");
    meta.dump_version = Some(2);
    let mut add = BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("paragraph".into());
    add.props = Some(Props::new().with(Key::wire("text"), "abc"));
    let mut set = BatchItem::new("set");
    set.path = Some("/body/p[2]/r[1]".into());
    for invalid in [
        vec!["Arial"; 4],
        vec!["Arial"; 6],
        vec![""; 5],
        vec!["", "Arial", "", "bad\0name", ""],
    ] {
        set.props = Some(Props::new().with(Key::wire("font"), invalid));
        let error = blank
            .batch([&meta, &add, &set], BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(error.item(), Some(2));
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(blank.to_bytes().unwrap(), before);
    }
    set.props = Some(Props::new().with(Key::wire("font"), vec!["", "Arial", "", "", ""]));
    assert_eq!(
        blank
            .batch([&add, &set], BatchMode::Atomic)
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
    assert_eq!(blank.to_bytes().unwrap(), before);
}

#[test]
fn replay_keeps_explicit_off_run_effects_and_groups_overrides() {
    for count in [2, 340, 500] {
        let mut writer = Builder::new();
        for i in 0..count {
            writer
                .add_paragraph_with_format(
                    &format!("P{i}"),
                    CharacterFormatting {
                        bold: Some(true),
                        strike: Some(true),
                        ..Default::default()
                    },
                    ParagraphFormatting {
                        alignment: Some(1),
                        ..Default::default()
                    },
                )
                .unwrap();
        }
        let file = built(writer);
        let dump = file.dump().unwrap();
        assert!(dump.warnings().is_empty());
        if count == 340 {
            assert!(dump.items().len() <= 348);
        }
        let blank = create(litchi_core::FileFormat::Doc).unwrap();
        let commit = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let back = reopen(commit.file());
        assert_eq!(
            prop(&back, &format!("/body/p[{count}]/r[1]"), "strike").as_deref(),
            Some("true")
        );
        assert_eq!(back.dump().unwrap().items(), dump.items());
    }

    let mut writer = Builder::new();
    writer.add_paragraph("body").unwrap();
    let file = built(writer);
    let path = "/body/p[1]/r[1]";
    for key in [
        "caps",
        "smallcaps",
        "strike",
        "dstrike",
        "vanish",
        "outline",
        "shadow",
        "emboss",
        "imprint",
        "highlight",
    ] {
        let (on, off) = if key == "highlight" {
            ("yellow", "none")
        } else {
            ("true", "false")
        };
        let enabled = file.set(path, props! {Key::wire(key) => on}).unwrap();
        let cleared = enabled.set(path, props! {Key::wire(key) => off}).unwrap();
        let back = strict_doc_roundtrip(&cleared);
        assert_eq!(prop(&back, path, key).as_deref(), Some(off), "{key}");
        assert_eq!(
            back.dump().unwrap().items(),
            cleared.dump().unwrap().items()
        );
    }
}

#[test]
fn successive_replay_items_preserve_both_members_of_exclusive_pairs() {
    use litchi_ops::BatchItem;
    let run = "/body/p[1]/r[1]";
    let set = |path: &'static str, props| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        item
    };
    for (first, second) in [("strike", "dstrike"), ("caps", "smallcaps")] {
        for (on, off) in [(first, second), (second, first)] {
            for enable_first in [true, false] {
                let mut meta = BatchItem::new("meta");
                meta.dump_version = Some(2);
                let mut items = [
                    meta,
                    set("/body/p[1]", Props::new().with(Key::wire("text"), "sample")),
                    set(run, Props::new().with(Key::wire(on), true)),
                    set(run, Props::new().with(Key::wire(off), false)),
                ];
                if !enable_first {
                    items.swap(2, 3);
                }
                let blank = create(litchi_core::FileFormat::Doc).unwrap();
                let result = blank.batch(&items, BatchMode::Atomic).unwrap();
                let back = reopen(result.file());
                assert_eq!(prop(&back, run, on).as_deref(), Some("true"));
                assert_eq!(prop(&back, run, off).as_deref(), Some("false"));
                strict_doc_roundtrip(&back);
            }
        }
    }
}

#[test]
fn style_flags_distinguish_explicit_off_from_inheritance() {
    let mut builder = Builder::new();
    // [MS-DOC] 2.6.2, sprmPFWidowControl (0x2431), sprmPFAutoSpaceDN (0x2438).
    let parent = builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Parent")
                .with_base_style(0)
                .with_property_sets(vec![vec![0x31, 0x24, 0, 0x38, 0x24, 1], vec![]]),
        )
        .unwrap();
    builder
        .add_style(
            StyleDefinition::new(StyleKind::Paragraph, "Child")
                .with_base_style(parent)
                .with_property_sets(vec![vec![16, 0, 0x38, 0x24, 0], vec![]]),
        )
        .unwrap();
    builder.add_paragraph("Before").unwrap();
    let file = built(builder);
    assert_eq!(
        prop(&file, "/styles/Parent", "widowControl").as_deref(),
        Some("false")
    );
    assert_eq!(prop(&file, "/styles/Child", "widowControl"), None);
    assert_eq!(
        prop(&file, "/styles/Child", "autoSpaceDN").as_deref(),
        Some("false")
    );
    let added = file
        .add(
            "/body",
            litchi_ops::NewNode::wire("p")
                .prop(Key::wire("text"), "Child text")
                .prop(Key::wire("style"), "Child"),
        )
        .unwrap();
    let p = added.path.to_string();
    let file = reopen(&added.file);
    assert_eq!(prop(&file, &p, "widowControl").as_deref(), Some("false"));
    let same = file
        .set(p.as_str(), props! {Key::wire("widowControl")=>false})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn replay_preserves_distances_alongside_their_controls() {
    let file = layout_doc(1, ParagraphFormatting::default());
    let p = "/body/p[2]";
    let file = file
        .set(
            p,
            props! {
                Key::wire("spaceBefore")=>"6pt", Key::wire("spaceBeforeAuto")=>true,
                Key::wire("spaceAfter")=>"9pt", Key::wire("contextualSpacing")=>true,
                Key::wire("mirrorIndents")=>true, Key::wire("hangingIndent")=>"4pt"
            },
        )
        .unwrap();
    let replayed = replay(&file);
    assert_eq!(prop(&replayed, p, "hangingIndent").as_deref(), Some("4pt"));
    assert_eq!(prop(&replayed, p, "spaceBefore").as_deref(), Some("6pt"));
    assert_eq!(prop(&replayed, p, "spaceAfter").as_deref(), Some("9pt"));
    assert!(
        replayed
            .set(p, props! {Key::wire("spaceBefore")=>"5pt"})
            .is_err()
    );
}

#[test]
fn formatted_add_names_empty_text_and_inherited_layout_conflicts() {
    use litchi_ops::{NewNode, Placement};
    let file =
        open_bytes(include_bytes!("../../../../test-data/ole/doc/Lists.doc").to_vec()).unwrap();
    for text in [None, Some("")] {
        let mut node = NewNode::wire("p").prop(Key::wire("bold"), true);
        if let Some(text) = text {
            node = node.prop(Key::wire("text"), text);
        }
        let error = file.add("/body", node).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("text"));
        assert!(error.message().contains("non-empty text"));
    }
    for (index, key, value, conflict) in [
        (6, "spaceBefore", "12pt", "contextualSpacing"),
        (0, "outlineLvl", "3", "heading style"),
    ] {
        let node = NewNode::wire("p")
            .prop(Key::wire("text"), "Added")
            .prop(Key::wire(key), value)
            .at(Placement::Position(litchi_core::Position::new(index)));
        let error = file.add("/body", node).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains(conflict), "{error}");
    }
    let empty = file
        .add(
            "/body",
            NewNode::wire("p").prop(Key::wire("keepLines"), true),
        )
        .unwrap();
    assert_eq!(
        prop(&empty.file, &empty.path.to_string(), "keepLines").as_deref(),
        Some("true")
    );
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
    let file = super::rich_doc();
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
