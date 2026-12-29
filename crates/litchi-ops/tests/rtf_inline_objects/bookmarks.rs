//! Paired RTF bookmark edits and replay.
use super::*;
use litchi_ops::{batch, create};

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn paired_markers_follow_the_parser_even_with_nested_duplicate_names() {
    let start = r"{\*\bkmkstart\bkmkpub T\u97?rget}";
    let end = r"{\*\bkmkend Target}";
    let input = format!(r"{{\rtf1\ansi\pard {start}L{start}M{end}R{end}\par}}");
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    let path = "/bookmark[1]";
    let same = file.set(path, wire_props! {"name"=>"Target"}).unwrap();
    assert_eq!(same.to_bytes().unwrap(), input.as_bytes());
    let edited = file.set(path, wire_props! {"name"=>"Outer"}).unwrap();
    let expected = format!(
        r"{{\rtf1\ansi\pard {{\*\bkmkstart\bkmkpub Outer}}L{start}M{end}R{{\*\bkmkend Outer}}\par}}"
    );
    assert_eq!(edited.to_bytes().unwrap(), expected.as_bytes());
    assert_eq!(text(&edited, "/bookmark[@name=Outer]"), "LMR");
    assert_eq!(text(&edited, "/bookmark[2]"), "M");
    assert_eq!(text(&file.remove(path).unwrap(), "/bookmark[1]"), "M");
}

#[test]
fn bookmark_text_is_inserted_once_and_round_trips() {
    let file = open_bytes(SOURCE).unwrap();
    let label = "Café {東京} \\ 👋";
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for props in [
            [("text", label), ("name", "Spot")],
            [("name", "Spot"), ("text", label)],
        ] {
            let result = file.batch([item("bookmark", &props)], mode).unwrap();
            let next = result.file();
            assert_eq!(text(next, P), format!("A{label}"));
            assert_eq!(text(next, "/bookmark[1]"), label);
            assert_eq!(property(next, "/bookmark[1]", "id"), "Spot");
            assert_eq!(next.query("bookmark[id=Spot]").unwrap().count(), 1);
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(next)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                SOURCE
            );
            let dump = next.dump().unwrap();
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(text(replay.file(), P), format!("A{label}"));
            assert_eq!(text(replay.file(), "/bookmark[1]"), label);
        }
    }
}

#[test]
fn a_duplicate_does_not_restart_the_body_or_inline_batch() {
    let mut commands = vec![r#"{"command":"meta","dumpVersion":2}"#.to_owned()];
    for i in 1..=120 {
        commands.push(
            r#"{"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}}"#
                .to_owned(),
        );
        commands.push(format!(r#"{{"command":"add","parent":"/body/p[{i}]","type":"run","props":{{"text":"P{i}","bold":true}}}}"#));
        if i % 5 == 0 {
            commands.push(r#"{"command":"add","parent":"/body/p[1]","type":"bookmark","props":{"NaMe":"Same"}}"#.to_owned());
        }
    }
    let input = format!("[{}]", commands.join(","));
    let items = batch::from_bytes(input.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let blank = create(FileFormat::Rtf).unwrap();
    let result = blank.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(
        result.diagnostics().commits() <= 2,
        "{} commits",
        result.diagnostics().commits()
    );
    assert_eq!(result.file().query("bookmark").unwrap().count(), 1);
    assert_eq!(text(result.file(), "/body/p[120]"), "P120");
    for (i, value) in result.value().iter().enumerate() {
        if i > 11 && i % 11 == 0 {
            let ItemResult::Failed(err) = value else {
                panic!("accepted duplicate at {i}")
            };
            assert_eq!(err.item(), Some(i));
            assert_eq!(err.code(), Code::DuplicateName);
            assert_eq!(err.property_wire(), Some("NaMe"));
        } else {
            assert!(matches!(value, ItemResult::Applied(_)), "{i}");
        }
    }
    assert_eq!(
        blank.batch(&items, BatchMode::Atomic).unwrap_err().item(),
        Some(22)
    );
}

#[test]
fn moving_a_range_transfers_both_markers_and_preserves_other_bytes() {
    use litchi_ops::Placement;
    let src = open_bytes(SOURCE).unwrap();
    for label in ["", "Café"] {
        let added = src
            .apply(item("bookmark", &[("name", "Spot"), ("text", label)]))
            .unwrap();
        let moved = added
            .file()
            .edit(|edit| edit.move_to("/bookmark[1]", Placement::inside("/body/p[2]")?))
            .unwrap();
        let direct = src
            .add(
                "/body/p[2]",
                NewNode::wire("bookmark")
                    .prop(Key::wire("name"), "Spot")
                    .prop(Key::wire("text"), label),
            )
            .unwrap();
        assert_eq!(
            moved.file().to_bytes().unwrap(),
            direct.file.to_bytes().unwrap()
        );
        assert_eq!(
            moved
                .patch()
                .inverse()
                .apply(moved.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            added.file().to_bytes().unwrap()
        );
    }
}

#[test]
fn a_skipped_label_never_reorders_text() {
    for (body, expected) in [
        (r"A{\*\bkmkstart M}X{\*\bkmkend M}B", "AXB"),
        (
            r"A{\*\bkmkstart M}X{\*\bkmkend M}{\*\bkmkstart N}{\b Y}{\*\bkmkend N}",
            "AXY",
        ),
        (
            r"A{\*\bkmkstart M}X{\*\bkmkend M}{\*\bkmkstart M}Y{\*\bkmkend M}",
            "AXY",
        ),
    ] {
        let file = open_bytes(format!(r"{{\rtf1\ansi\pard {body}\par}}").into_bytes()).unwrap();
        assert!(file.get("/bookmark[@unknown=M]").is_err());
        let dump = file.dump().unwrap();
        assert!(!dump.warnings().is_empty());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(text(replay.file(), P), expected);
        }
    }
}

#[test]
fn dump_preserves_the_resolved_font_of_each_label() {
    for font in ["Calibri", "Times New Roman", "Courier New"] {
        let source = format!(
            r"{{\rtf1\ansi\deff0{{\fonttbl{{\f0 {font};}}{{\f1 Arial;}}}}\pard Head {{\*\bkmkstart A}}label{{\*\bkmkend A}}\par {{\*\bkmkstart B}}Next{{\*\bkmkend B}} tail\par}}"
        );
        let original = open_bytes(source.into_bytes()).unwrap();
        let dump = original.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            let bytes = replay.file().to_bytes().unwrap();
            let parsed = litchi_rtf::Package::from_bytes(&bytes).unwrap();
            for run in parsed.body().runs() {
                assert_eq!(
                    run.format().font().map(|f| f.name()),
                    Some(font),
                    "{}",
                    run.text()
                );
            }
            assert_eq!(text(replay.file(), P), "Head label");
            assert_eq!(text(replay.file(), "/body/p[2]"), "Next tail");
            assert!(!dump.warnings().is_empty());
        }
    }
}

#[test]
fn label_replay_requires_matching_inherited_values() {
    for header in [
        r"\deflang1031",
        r"{\*\defchp\fs32}",
        r"{\stylesheet{\s0\b Normal;}}",
    ] {
        let source = format!(
            r"{{\rtf1\ansi{header}\pard Head {{\*\bkmkstart A}}label{{\*\bkmkend A}}\par}}"
        );
        let dump = open_bytes(source.into_bytes()).unwrap().dump().unwrap();
        assert!(
            !dump
                .items()
                .iter()
                .any(|i| i.kind.as_deref() == Some("bookmark")),
            "{header}"
        );
        assert!(!dump.warnings().is_empty());
    }
}

#[test]
fn all_stories_reserve_their_bookmark_names() {
    for story in [
        r"{\header aMARKb\par}",
        r"{\footer aMARKb\par}",
        r#"{\field{\*\fldinst HYPERLINK "http://u/"}{\fldrslt aMARKb}}"#,
        r"{\super\chftn}{\footnote\pard\plain {\super\chftn}MARK\par}",
        r"{\shp{\*\shpinst\shpleft0\shptop0\shpright900\shpbottom900{\sp{\sn shapeType}{\sv 202}}{\shptxt \pard box MARK\par}}}",
        r"\trowd\cellx900\pard\intbl MARK\cell\row\pard ",
    ] {
        let story = story.replace("MARK", r"{\*\bkmkstart \u77?}Held{\*\bkmkend M}");
        let input = format!(r"{{\rtf1\ansi{story}\pard X{{\*\bkmkstart B}}Q{{\*\bkmkend B}}\par}}");
        let file = open_bytes(input.into_bytes()).unwrap();
        let mut rename = BatchItem::new("set");
        rename.path = Some("/bookmark[@name=B]".into());
        rename.props = Some(wire_props! {"NaMe"=>"M"}.into_iter().collect());
        let good = item("bookmark", &[("name", "New")]);
        for bad in [item("bookmark", &[("NaMe", "M"), ("text", "T")]), rename] {
            let error = file.apply(&bad).unwrap_err();
            assert_eq!(error.code(), Code::DuplicateName, "{story}: {error}");
            assert_eq!(error.property_wire(), Some("NaMe"));
            assert_eq!(error.message(), "a bookmark with this name exists");
            let batch = [&good, &bad];
            let e = file.batch(batch, BatchMode::Atomic).unwrap_err();
            assert_eq!(e.item(), Some(1));
            assert_eq!(e.message(), error.message());
            let result = file.batch(batch, BatchMode::BestEffort).unwrap();
            let ItemResult::Failed(e) = &result.value()[1] else {
                panic!("{story}")
            };
            assert_eq!(e.message(), error.message());
            assert_eq!(
                result.file().to_bytes().unwrap(),
                file.apply(&good).unwrap().file().to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn hidden_names_follow_their_scoped_unicode_fallback() {
    let file=open_bytes(br"{\rtf1\ansi\uc0{\header{\*\bkmkstart \u77 ark}a{\*\bkmkend Mark}\par}{\footer\uc1{\*\bkmkstart H\'e9}B{\*\bkmkend H\'e9}\par}\pard X\par}").unwrap();
    for name in ["Mark", "Hé"] {
        assert_eq!(
            file.apply(item("bookmark", &[("name", name)]))
                .unwrap_err()
                .code(),
            Code::DuplicateName
        );
    }
}

#[test]
fn rename_reports_only_references_that_keep_the_old_name() {
    let fields = [
        "REF Ref",
        "PAGEREF Ref",
        "NOTEREF Ref",
        r#"HYPERLINK \\l "Ref""#,
        r#"HYPERLINK "https://example.org/" \\l "Ref""#,
        "REF Different",
    ];
    let mut source = r"{\rtf1\ansi\pard {\*\bkmkstart Ref}Entry{\*\bkmkend Ref}".to_owned();
    for code in fields {
        source.push_str(&format!(
            r"{{\field{{\*\fldinst {code}}}{{\fldrslt result}}}}"
        ));
    }
    source.push_str(r"\par}");
    let file = open_bytes(source.as_bytes().to_vec()).unwrap();
    let rename = |name: &'static str| {
        let mut op = BatchItem::new("set");
        op.path = Some("/bookmark[1]".into());
        op.props = Some(wire_props! {"NaMe"=>name}.into_iter().collect());
        op
    };
    let once = file.apply(rename("New")).unwrap();
    assert_eq!(once.value().warnings.len(), 1);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file
            .batch(
                [rename("Ref"), rename("New"), rename("New"), rename("Ref")],
                mode,
            )
            .unwrap();
        for (i, r) in result.value().iter().enumerate() {
            let ItemResult::Applied(done) = r else {
                panic!("failed rename")
            };
            assert_eq!(done.warnings.len(), usize::from(i == 1));
            if i == 1 {
                let w = &done.warnings[0];
                assert!(
                    w.message().contains("4") && w.message().contains("Ref"),
                    "{w}"
                );
                assert_eq!(w.item(), Some(1));
                assert_eq!(w.property_wire(), Some("NaMe"));
            }
        }
        assert_eq!(result.file().to_bytes().unwrap(), source.as_bytes());
    }
}

#[test]
fn toc_targets_survive_dump_and_both_replay_modes() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/rtf/tdf134614_toc_indent.rtf").as_slice())
            .unwrap();
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for name in ["_Toc1", "_Toc2"] {
            let path = format!("/bookmark[@name={name}]");
            assert_eq!(property(replay.file(), &path, "name"), name);
        }
    }
}

#[test]
fn hidden_and_long_names_work_for_add_rename_and_replay() {
    let file = open_bytes(br"{\rtf1\ansi\pard Head\par}").unwrap();
    for name in [
        "_Ref2".to_owned(),
        "__RefNumPara__1".into(),
        "a".repeat(255),
        format!("_{}", "é".repeat(127)),
    ] {
        let added = file
            .add(
                P,
                NewNode::wire("bookmark")
                    .prop(Key::wire("NaMe"), name.as_str())
                    .prop(Key::wire("text"), "label"),
            )
            .unwrap()
            .file;
        let path = "/bookmark[1]";
        let same = added
            .set(path, wire_props! {"name"=>name.as_str()})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), added.to_bytes().unwrap());
        let changed = added.set(path, wire_props! {"name"=>"_Toc7"}).unwrap();
        let renamed = changed
            .set(path, wire_props! {"name"=>name.as_str()})
            .unwrap();
        assert_eq!(property(&renamed, path, "name"), name);
        let dump = renamed.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(property(replay.file(), path, "name"), name);
            assert_eq!(text(replay.file(), path), "label");
        }
    }
}

#[test]
fn invalid_bookmark_names_are_rejected_and_omitted_from_dumps() {
    let bytes = br"{\rtf1\ansi\pard A{\*\bkmkstart _Old}{\*\bkmkend _Old}\par}";
    let file = open_bytes(bytes).unwrap();
    for name in [
        "a".repeat(256),
        "é".repeat(128),
        "a{b".into(),
        "a\\b".into(),
        "a\tb".into(),
    ] {
        let added = file
            .add(
                P,
                NewNode::wire("bookmark").prop(Key::wire("NaMe"), name.as_str()),
            )
            .unwrap_err();
        let renamed = file
            .set("/bookmark[1]", wire_props! {"NaMe"=>name.as_str()})
            .unwrap_err();
        for e in [added, renamed] {
            assert_eq!(e.code(), Code::InvalidValue);
            assert_eq!(e.property_wire(), Some("NaMe"));
        }
    }
    let source = String::from_utf8(bytes.to_vec())
        .unwrap()
        .replace("_Old", &"a".repeat(256));
    let dump = open_bytes(source.into_bytes()).unwrap().dump().unwrap();
    assert!(!dump.warnings().is_empty());
    assert!(
        dump.items()
            .iter()
            .all(|i| i.kind.as_deref() != Some("bookmark"))
    );
}

#[test]
fn numeric_and_tabbed_bookmark_text_replays() {
    let input=br#"[
        {"command":"add","parent":"/body/p[1]","type":"bookmark","props":{"text":5,"name":"Count"}},
        {"command":"add","parent":"/body/p[1]","type":"bookmark","props":{"name":"Tabbed","text":"a\tb"}}
    ]"#;
    let items = batch::from_bytes(input, &batch::SourceLimits::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let original = open_bytes(SOURCE).unwrap();
        let changed = original.batch(&items, mode).unwrap();
        let dump = changed.file().dump().unwrap();
        let replay = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for file in [changed.file(), replay.file()] {
            assert_eq!(text(file, P), "A5a\tb");
            assert_eq!(text(file, "/bookmark[1]"), "5");
            assert_eq!(text(file, "/bookmark[2]"), "a\tb");
        }
    }
}

#[test]
fn moving_plain_text_keeps_its_original_encoded_bytes() {
    for label in [
        br"Caf\'e9".as_slice(),
        b"Caf\xe9",
        br"Caf\u233x",
        br"a\tab b",
    ] {
        let span = [br"{\*\bkmkstart A}".as_slice(), label, br"{\*\bkmkend A}"].concat();
        let head = br"{\rtf1\ansi\ansicpg1252\pard Caf\'e9 ".as_slice();
        let source = [head, &span, br"\par Next\par}"].concat();
        let file = open_bytes(source).unwrap();
        let moved = file
            .move_to(
                "/bookmark[1]",
                litchi_ops::Placement::inside("/body/p[2]").unwrap(),
            )
            .unwrap();
        assert_eq!(
            moved.to_bytes().unwrap(),
            [head, br"\par Next", &span, br"\par}"].concat()
        );
    }
}

#[test]
fn an_over_budget_label_chain_does_not_displace_a_point() {
    let mut source = String::from(r"{\rtf1\ansi\pard x");
    for i in 0..5000 {
        source.push_str(&format!(r"{{\*\bkmkstart M{i}}}word{{\*\bkmkend M{i}}}"));
    }
    source.push_str(
        r"{\*\bkmkstart Edge}{\*\bkmkend Edge}\par\pard y{\*\bkmkstart Last}{\*\bkmkend Last}\par}",
    );
    let dump = open_bytes(source.into_bytes()).unwrap().dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(text(replay.file(), "/bookmark[@name=Edge]"), "");
        assert_eq!(text(replay.file(), "/bookmark[@name=Last]"), "");
        assert_eq!(text(replay.file(), P), format!("x{}", "word".repeat(5000)));
    }
}

#[test]
fn edge_labels_keep_their_positions_and_neighbouring_links() {
    let source = br#"{\rtf1\ansi\pard {\*\bkmkstart Left}first{\*\bkmkend Left} middle {\*\bkmkstart Right}last{\*\bkmkend Right}{\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt {\b More}}}\par}"#;
    let dump = open_bytes(source).unwrap().dump().unwrap();
    for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
        let result = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        let file = result.file();
        assert_eq!(file.query("bookmark").unwrap().count(), 2);
        assert_eq!(text(file, "/bookmark[@name=Left]"), "first");
        assert_eq!(text(file, "/bookmark[@name=Right]"), "last");
        assert_eq!(text(file, P), "first middle last");
        assert_eq!(property(file, LINK, "bold"), "true");
    }
}

#[test]
fn unreadable_names_outside_the_body_only_block_bookmark_insertions() {
    for marker in [
        format!(
            r"{{\header\pard {{\*\bkmkstart {}}} h\par}}",
            "z".repeat(70_000)
        ),
        r"{\*\vendor\ansicpg99999{\*\bkmkstart M}}".to_owned(),
    ] {
        let source = format!(r"{{\rtf1\ansi{marker}\pard Body\par}}");
        let file = open_bytes(source.as_bytes().to_vec()).unwrap();
        let inserts = [
            item(
                "hyperlink",
                &[("url", "https://example.org"), ("text", "link")],
            ),
            item("field", &[("fieldType", "PAGE")]),
            item("picture", &[("src", PNG)]),
            item("footnote", &[("text", "note")]),
        ];
        for insert in &inserts {
            let changed = file.apply(insert).unwrap();
            assert!(changed.value().changed);
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch(&inserts, mode).unwrap();
            assert!(
                result
                    .value()
                    .iter()
                    .all(|item| matches!(item, ItemResult::Applied(_)))
            );
        }
        let mark = item("bookmark", &[("name", "New")]);
        let refused = file.apply(&mark).unwrap_err();
        let batch = [&inserts[0], &mark, &inserts[1]];
        let error = file.batch(batch, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(1));
        assert_eq!(error.code(), refused.code());
        assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
    }
}

#[test]
fn rename_counts_mixed_case_and_nested_references() {
    let input = br#"{\rtf1\ansi\pard {\*\bkmkstart Ref}Entry{\*\bkmkend Ref}
{\field{\*\fldinst REF ref}{\fldrslt Entry}}
{\field{\*\fldinst HYPERLINK \\l "REF"}{\fldrslt Go}}
{\field{\*\fldinst IF {\field{\*\fldinst REF Ref}{\fldrslt Entry}} = 1 "a" "b"}{\fldrslt b}}
{\field{\*\fldinst IF {\field{\*\fldinst PAGEREF R{\b ef}}{\fldrslt 1}} = 1 "a" "b"}{\fldrslt a}}
{\field{\*\fldinst IF "REF Ref" = "yes" "a" "b"}{\fldrslt b}}\par}"#;
    let file = open_bytes(input).unwrap();
    let mut op = BatchItem::new("set");
    op.path = Some("/bookmark[1]".into());
    op.props = Some(wire_props! {"name"=>"Renamed"}.into_iter().collect());
    let result = file.apply(&op).unwrap();
    assert_eq!(result.value().warnings.len(), 1);
    assert_eq!(
        result.value().warnings[0].message(),
        "4 fields still use the old bookmark name Ref."
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let changed = file.batch([&op, &op], mode).unwrap();
        let [ItemResult::Applied(first), ItemResult::Applied(equal)] = changed.value() else {
            panic!("rename failed")
        };
        assert_eq!(
            first.warnings[0].message(),
            result.value().warnings[0].message()
        );
        assert!(equal.warnings.is_empty());
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            input
        );
    }
}

#[test]
fn a_field_with_an_exact_surviving_target_is_not_stale() {
    let file = open_bytes(br"{\rtf1\ansi\pard {\*\bkmkstart M}A{\*\bkmkend M}{\*\bkmkstart m}B{\*\bkmkend m}{\field{\*\fldinst REF m}{\fldrslt B}}\par}").unwrap();
    let mut rename = BatchItem::new("set");
    rename.path = Some("/bookmark[@name=M]".into());
    rename.props = Some(wire_props! {"name"=>"Other"}.into_iter().collect());
    let result = file.apply(&rename).unwrap();
    assert!(result.value().warnings.is_empty());
    assert_eq!(text(result.file(), "/bookmark[@name=m]"), "B");
}
