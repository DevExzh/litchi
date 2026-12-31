//! Alternate inputs share the same writers, values and canonical dump.
use super::{BatchMode, Code, applied, items, layout_value, open};
use litchi_ops::{Key, NewNode, props};

#[test]
fn spellings_share_bytes_on_add_set_and_replay() {
    let canonical = r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Test","font.ea":"SimSun","lang.latin":"en-US","indent":"12pt","keepLines":true}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"red","color":"FF0000","size":"12pt","strike":true}},
        {"command":"set","path":"/body/p[1]/r[2]","props":{"size":"16pt","italic.cs":true}},
        {"command":"set","path":"/body/p[1]/r[2]","props":{"size":"12pt"}},
        {"command":"set","path":"/body/p[1]","props":{"align":"center","rightIndent":"6pt"}},
        {"command":"add","parent":"/body","type":"table","props":{"rows":2,"cols":2,"style":"TableGrid","border.horizontal":"single;8;224488"}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]","props":{"text":"Cell","align":"center","font":"Arial","size":"14pt"}},
        {"command":"add","parent":"/numbering","type":"abstractNum","props":{"id":42,"level0.format":"decimal","level0.text":"%1.","level0.justification":"left"}},
        {"command":"set","path":"/numbering/abstractNum[@id=42]/level[1]","props":{"lvlText":"Step %2)","format":"lowerLetter"}},
        {"command":"set","path":"/section[1]","props":{"columns":2,"columnSpace":"12pt"}}
    ]"#;
    let mut aliases = canonical.to_string();
    for (name, alias) in [
        ("font.ea", "font.eastAsia"),
        ("lang.latin", "lang"),
        ("indent", "leftIndent"),
        ("keepLines", "keepTogether"),
        ("color", "font.color"),
        ("size", "fontSize"),
        ("strike", "font.strikethrough"),
        ("italic.cs", "italiccs"),
        ("align", "alignment"),
        ("rightIndent", "indentRight"),
        ("style", "tableStyleId"),
        ("border.horizontal", "border.insideH"),
        ("font", "fontFamily"),
        ("level0.format", "level0.fmt"),
        ("level0.text", "level0.lvlText"),
        ("level0.justification", "level0.jc"),
        ("lvlText", "text"),
        ("format", "numFmt"),
        ("columns", "columns.count"),
        ("columnSpace", "columns.space"),
    ] {
        aliases = aliases.replace(&format!(r#""{name}":"#), &format!(r#""{alias}":"#));
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let file = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
        let expected = file.batch(items(canonical), mode).unwrap();
        let edit = file.batch(items(&aliases), mode).unwrap();
        for result in edit.value() {
            assert!(applied(result).changed);
        }
        let bytes = edit.file().to_bytes().unwrap();
        assert_eq!(bytes, expected.file().to_bytes().unwrap());
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let saved = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let run = "/body/p[1]/r[2]";
        assert_eq!(layout_value(&saved, run, "size").as_deref(), Some("12pt"));
        assert_eq!(
            saved
                .set(run, props! { Key::wire("font.size")=>"12pt"})
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        for filter in [
            "r[font.size=12pt]",
            "p[keepTogether=true]",
            "tc[fontSize=14pt]",
            "section[columns.count=2]",
        ] {
            assert_eq!(saved.query(filter).unwrap().count(), 1, "{filter}");
        }
        // Native level indices under [@id] start at zero.
        for (index, label) in [(0, "%1."), (1, "Step %2)")] {
            let path = format!("/numbering/abstractNum[@id=42]/level[{index}]");
            assert_eq!(
                layout_value(&saved, &path, "lvlText").as_deref(),
                Some(label)
            );
        }
        assert_eq!(
            saved
                .query(r#"level[numFmt=lowerLetter][text="Step %2)"]"#)
                .unwrap()
                .count(),
            1
        );
        let dump = saved.dump().unwrap();
        let blank = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
        let replay = blank.batch(dump.items(), mode).unwrap();
        for item in replay.value() {
            applied(item);
        }
        assert_eq!(replay.file().query("r[font.size=12pt]").unwrap().count(), 1);
    }
}

#[test]
fn alternate_names_cannot_overwrite_each_other() {
    let doc = open(false);
    for (kind, parent, path, a, b) in [
        (
            "run",
            "/body/p[1]",
            "/body/p[1]/r[1]",
            ("font.size", "13pt"),
            ("size", "16pt"),
        ),
        (
            "run",
            "/body/p[1]",
            "/body/p[1]/r[1]",
            ("fontSize", "13pt"),
            ("size", "13pt"),
        ),
        (
            "run",
            "/body/p[1]",
            "/body/p[1]/r[1]",
            ("font.name", "Arial"),
            ("font.eastAsia", "SimSun"),
        ),
        (
            "paragraph",
            "/body",
            "/body/p[1]",
            ("leftIndent", "2pt"),
            ("indent", "3pt"),
        ),
        (
            "paragraph",
            "/body",
            "/body/p[1]",
            ("border", "double"),
            ("pbdr.top", "single"),
        ),
    ] {
        for [(first, x), (second, y)] in [[a, b], [b, a]] {
            let props = props! {Key::wire(first)=>x, Key::wire(second)=>y};
            assert_eq!(
                doc.set(path, props.clone()).unwrap_err().code(),
                Code::InvalidValue
            );
            assert_eq!(
                doc.add(parent, NewNode::wire(kind).with_props(props).unwrap())
                    .unwrap_err()
                    .code(),
                Code::InvalidValue
            );
        }
    }
}

#[test]
fn text_box_paragraphs_share_aliases_and_leave_neighbors_alone() {
    let commands = items(
        r#"[
        {"command":"add","parent":"/body","type":"textbox","props":{"text":"First","width":"15cm","height":"4cm"}},
        {"command":"add","parent":"/body/textbox[1]","type":"paragraph","props":{"text":"Second","halign":"right"}},
        {"command":"set","path":"/body/textbox[1]/p[1]","props":{"alignment":"center","keepTogether":true}}
    ]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let blank = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
        let edit = blank.batch(&commands, mode).unwrap();
        for result in edit.value() {
            applied(result);
        }
        let saved = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        let first = "/body/textbox[1]/p[1]";
        let second = "/body/textbox[1]/p[2]";
        assert_eq!(
            layout_value(&saved, first, "align").as_deref(),
            Some("center")
        );
        assert_eq!(
            layout_value(&saved, second, "align").as_deref(),
            Some("right")
        );
        assert_eq!(layout_value(&saved, second, "keepLines"), None);
        assert!(saved.remove(second).unwrap().get(second).is_err());
    }
}

#[test]
fn add_only_alias_warns_and_invalid_canonical_values_still_fail() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = open(false);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let commands = items(
            r#"[
            {"command":"set","path":"/body/p[2]","props":{"keepNext":true}},
            {"command":"set","path":"/body/p[1]","props":{"LetterSpacing":"1pt","halign":"center"}}
        ]"#,
        );
        let one = file.apply_with(&commands[1], &options).unwrap();
        let batch = file.batch_with(&commands, &options).unwrap();
        for (doc, warnings) in [
            (one.file(), &one.value().warnings),
            (batch.file(), &applied(&batch.value()[1]).warnings),
        ] {
            assert_eq!(warnings.len(), 1);
            assert_eq!(warnings[0].property_wire(), Some("LetterSpacing"));
            assert_eq!(
                layout_value(doc, "/body/p[1]", "align").as_deref(),
                Some("center")
            );
        }
        let invalid = items(
            r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"size":"garbage","italic":true}}]"#,
        );
        let error = file.apply_with(&invalid[0], &options).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("size"));
    }
}

#[test]
fn gridspan_requires_free_columns_and_warns_without_dropping_other_edits() {
    use super::{CELL_PATH, SourceMode, bytes_with_xml, layout_file, main_document_xml};
    use litchi_ops::batch::{Options, Unsupported};

    let full = layout_file(SourceMode::Auto, "");
    let xml =
        main_document_xml(&full).replace("</w:tblGrid>", r#"<w:gridCol w:w="1000"/></w:tblGrid>"#);
    let free = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let expected = free
        .set(
            CELL_PATH,
            props! {Key::wire("colspan")=>2,Key::wire("bold")=>true},
        )
        .unwrap();
    let commands = items(
        r#"[{"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"gridSpan":2,"bold":true}}]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let edit = free.batch_with(&commands, &options).unwrap();
        assert_eq!(
            edit.file().to_bytes().unwrap(),
            expected.to_bytes().unwrap()
        );
        assert_eq!(
            layout_value(edit.file(), CELL_PATH, "colspan").as_deref(),
            Some("2")
        );
        let blocked = full.batch_with(&commands, &options).unwrap();
        let result = applied(&blocked.value()[0]);
        assert_eq!(result.warnings.len(), 1);
        assert_eq!(result.warnings[0].property_wire(), Some("gridSpan"));
        assert_eq!(
            layout_value(blocked.file(), CELL_PATH, "bold").as_deref(),
            Some("true")
        );
        assert_eq!(layout_value(blocked.file(), CELL_PATH, "colspan"), None);
    }
}

#[test]
fn section_aliases_keep_the_last_assignment_in_wire_order() {
    let file = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    for (main, alias, a, b) in [
        ("pageWidth", "width", "7in", "8in"),
        ("pageHeight", "height", "10in", "11in"),
        ("type", "break", "continuous", "nextPage"),
        ("columns", "columns.count", "2", "3"),
        ("columnSpace", "columns.space", "10pt", "12pt"),
    ] {
        for (first, last) in [(main, alias), (alias, main)] {
            for value in [a, b] {
                let both = litchi_ops::Props::from_wire([(first, a), (last, value)]);
                let only = litchi_ops::Props::from_wire([(main, value)]);
                let edit = |props| file.set("/section[1]", props).unwrap().to_bytes().unwrap();
                assert!(edit(both.clone()) == edit(only.clone()), "{first}, {last}");
                let add = |props| {
                    file.add("/body", NewNode::wire("section").with_props(props).unwrap())
                        .unwrap()
                        .file
                        .to_bytes()
                        .unwrap()
                };
                assert!(add(both) == add(only), "{first}, {last}");
            }
        }
    }
}

#[test]
fn level_direction_can_be_repeated_without_disabling_other_duplicate_checks() {
    let doc = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .add(
            "/numbering",
            NewNode::wire("abstractNum").prop(Key::wire("id"), 42),
        )
        .unwrap()
        .file;
    let add = |pairs: &[(&str, &str)]| {
        let mut level = NewNode::wire("level").prop(Key::wire("ilvl"), 1);
        for &(key, value) in pairs {
            level = level.prop(Key::wire(key), value);
        }
        doc.add("/numbering/abstractNum[@id=42]", level)
    };
    let expected = add(&[("direction", "rtl")])
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    for (a, b) in [("direction", "dir"), ("direction", "bidi"), ("dir", "bidi")] {
        for (first, last) in [(a, b), (b, a)] {
            let edited = add(&[(first, "rtl"), (last, "true")]).unwrap();
            assert!(edited.file.to_bytes().unwrap() == expected);
            assert_eq!(
                add(&[(first, "rtl"), (last, "ltr")]).unwrap_err().code(),
                Code::InvalidValue
            );
        }
    }
    for (a, b) in [("format", "fmt"), ("numFmt", "format"), ("fmt", "numFmt")] {
        let err = add(&[(a, "decimal"), (b, "decimal")]).unwrap_err();
        assert_eq!(err.property_wire(), Some(if a == "format" { b } else { a }));
        assert!(err.message().contains("one spelling"));
    }
}

#[test]
fn spacing_for_letters_belongs_to_runs_only() {
    use litchi_ops::batch::{Options, Unsupported};
    let doc = open(false);
    for key in ["emphasis", "emphasisMark"] {
        let err = doc
            .add(
                "/body",
                NewNode::wire("paragraph").prop(Key::wire(key), "dot"),
            )
            .unwrap_err();
        assert_eq!(err.property_wire(), Some(key));
    }
    let cmds = items(
        r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Added","Spacing":"12pt","keepNext":true}},
        {"command":"set","path":"/body/p[1]","props":{"spacing":"12pt","keepNext":true}},
        {"command":"set","path":"/body/p[1]/r[1]","props":{"spacing":"2pt"}}
    ]"#,
    );
    for cmd in &cmds[..2] {
        assert_eq!(
            doc.apply(cmd).unwrap_err().code(),
            Code::UnsupportedProperty
        );
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let result = doc.batch_with(&cmds, &opts).unwrap();
        for (n, name) in ["Spacing", "spacing"].into_iter().enumerate() {
            assert_eq!(
                applied(&result.value()[n]).warnings[0].property_wire(),
                Some(name)
            );
        }
        let saved = result.file();
        assert_eq!(saved.query("p[keepNext=true]").unwrap().count(), 2);
        assert_eq!(layout_value(saved, "/body/p[3]/r[1]", "charSpacing"), None);
        assert_eq!(
            layout_value(saved, "/body/p[1]/r[1]", "charSpacing").as_deref(),
            Some("2pt")
        );
    }
}

#[test]
fn named_page_break_and_bidi_switches_apply_on_add_and_set() {
    let source = open(false);
    let input = r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Added","break":"newPage","bidi":true}},
        {"command":"set","path":"/body/p[1]","props":{"bidi":"true","Break":"newPage"}},
        {"command":"set","path":"/body/p[2]","props":{"bidi":false}}
    ]"#;
    let canonical = input
        .replace("\"newPage\"", "true")
        .replace("\"break\"", "\"pageBreakBefore\"")
        .replace("\"Break\"", "\"pageBreakBefore\"")
        .replace("\"bidi\":true", "\"direction\":\"rtl\"")
        .replace("\"bidi\":\"true\"", "\"direction\":\"rtl\"")
        .replace("\"bidi\":false", "\"direction\":\"ltr\"");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = source.batch(items(input), mode).unwrap();
        let expected = source.batch(items(&canonical), mode).unwrap();
        assert!(result.file().to_bytes().unwrap() == expected.file().to_bytes().unwrap());
        assert_eq!(
            result
                .file()
                .query("p[break=true][bidi=rtl]")
                .unwrap()
                .count(),
            2
        );
    }
}

#[test]
fn warning_mode_skips_invalid_new_spellings_but_strict_mode_rejects_them() {
    use litchi_ops::batch::{Options, Unsupported};
    let doc = open(false);
    for (command, key) in [
        (
            r#""command":"add","parent":"/body","type":"paragraph""#,
            "hanging",
        ),
        (
            r#""command":"add","parent":"/body","type":"paragraph""#,
            "border",
        ),
        (r#""command":"set","path":"/body/p[1]""#, "LeftIndent"),
        (r#""command":"set","path":"/body/p[1]/r[1]""#, "font.size"),
    ] {
        let value = if key == "hanging" { "-3pt" } else { "garbage!" };
        let json = format!(r#"[{{{command},"props":{{"{key}":"{value}","bold":true}}}}]"#);
        let cmd = items(&json);
        let err = doc.apply(&cmd[0]).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some(key));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let edit = doc.batch_with(&cmd, &opts).unwrap();
            let result = applied(&edit.value()[0]);
            assert!(result.changed);
            assert_eq!(result.warnings.len(), 1);
            assert_eq!(result.warnings[0].property_wire(), Some(key));
            assert_eq!(result.warnings[0].code(), Code::UnsupportedProperty);
            assert!(edit.file().query("r[bold=true]").unwrap().count() > 0);
        }
    }
}

#[test]
fn invalid_alias_values_keep_other_edits_in_a_joined_set() {
    use litchi_ops::batch::{Options, Unsupported};
    let commands = items(
        r#"[
        {"command":"set","path":"/body/p[1]/r[1]","props":{"italic":true}},
        {"command":"set","path":"/body/p[1]/r[1]","props":{"font.size":"bad","bold":true,"font.color":"no-such-color"}},
        {"command":"set","path":"/body/p[1]/r[1]","props":{"font.bold":false,"font.name":"x\u0001y"}}
    ]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let source = open(false);
        let result = source.batch_with(&commands, &opts).unwrap();
        let warned = &applied(&result.value()[1]).warnings;
        assert_eq!(warned.len(), 2);
        for key in ["font.size", "font.color"] {
            assert!(warned.iter().any(|w| w.property_wire() == Some(key)));
        }
        assert_eq!(
            applied(&result.value()[2]).warnings[0].property_wire(),
            Some("font.name")
        );
        assert_eq!(
            layout_value(result.file(), "/body/p[1]/r[1]", "italic").as_deref(),
            Some("true")
        );
        assert_ne!(
            layout_value(result.file(), "/body/p[1]/r[1]", "bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
    }
}

#[test]
fn warning_mode_keeps_the_established_spelling_in_either_order() {
    let doc = duplicate_source();
    for (path, key, alias, value) in [
        ("/body/p[1]", "align", "Alignment", "center"),
        ("/body/p[1]/r[1]", "size", "font.size", "13pt"),
        (
            "/numbering/abstractNum[@id=42]/level[1]",
            "justification",
            "jc",
            "left",
        ),
        ("/body/tbl[1]", "direction", "dir", "rtl"),
        ("/body/tbl[1]/tr[1]/tc[1]", "align", "alignment", "center"),
    ] {
        for v in [value, "invalid"] {
            for ((k1, x), (k2, y)) in [((alias, v), (key, value)), ((key, value), (alias, v))] {
                let json = format!(
                    r#"[{{"command":"set","path":"{path}","props":{{"{k1}":"{x}","{k2}":"{y}"}}}}]"#
                );
                let expected = doc.set(path, props! {Key::wire(key)=>value}).unwrap();
                check_skip(&doc, &json, &expected, &[alias]);
            }
        }
    }
}

fn duplicate_source() -> litchi_ops::File {
    litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .batch(
            items(
                r#"[
            {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Example"}},
            {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1}},
            {"command":"add","parent":"/numbering","type":"abstractNum","props":{"id":42}}
        ]"#,
            ),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file()
}

fn check_skip(doc: &litchi_ops::File, json: &str, expected: &litchi_ops::File, names: &[&str]) {
    use litchi_ops::batch::{Options, Unsupported};
    let commands = items(json);
    let err = doc.apply(&commands[0]).unwrap_err();
    let strict = if names == ["gridSpan"] {
        Code::UnsupportedProperty
    } else {
        Code::InvalidValue
    };
    assert_eq!(err.code(), strict, "{json}");
    assert!(names.contains(&err.property_wire().unwrap()), "{json}");
    let expected = expected.to_bytes().unwrap();
    let check = |file: &litchi_ops::File, warnings: &[litchi_ops::Error]| {
        assert!(file.to_bytes().unwrap() == expected, "{json}");
        assert_eq!(warnings.len(), names.len(), "{json}");
        for (warning, name) in warnings.iter().zip(names) {
            assert_eq!(warning.code(), Code::UnsupportedProperty);
            assert_eq!(warning.property_wire(), Some(*name), "{json}");
            assert_eq!(warning.item(), Some(0));
        }
    };
    let opts = Options::new().unsupported(Unsupported::Warn);
    let one = doc.apply_with(&commands[0], &opts).unwrap();
    check(one.file(), &one.value().warnings);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = doc
            .batch_with(
                &commands,
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        check(edit.file(), &applied(&edit.value()[0]).warnings);
        let restored = edit.patch().inverse().apply(edit.file()).unwrap();
        assert!(doc.to_bytes().unwrap() == restored.to_bytes().unwrap());
    }
}

#[test]
fn warning_mode_skips_every_conflicting_new_spelling() {
    let doc = duplicate_source();
    let expected = doc
        .set("/body/p[1]/r[1]", props! {Key::wire("bold")=>true})
        .unwrap();
    for (a, b) in [("fontSize", "font.size"), ("font.size", "fontSize")] {
        let json = format!(
            r#"[{{"command":"set","path":"/body/p[1]/r[1]","props":{{"{a}":"12pt","bold":true,"{b}":"14pt"}}}}]"#
        );
        check_skip(&doc, &json, &expected, &[a, b]);
    }
    check_skip(
        &doc,
        r#"[{"command":"set","path":"/body/p[1]","props":{"halign":"right","alignment":"center"}}]"#,
        &doc,
        &["halign", "alignment"],
    );
    let added = doc
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Body"),
        )
        .unwrap()
        .file;
    check_skip(
        &doc,
        r#"[{"command":"add","parent":"/body","type":"paragraph","props":{"alignment":"left","text":"Body","halign":"right"}}]"#,
        &added,
        &["alignment", "halign"],
    );
}

#[test]
fn established_shading_names_keep_their_own_conflict_policy() {
    use litchi_ops::batch::{Options, Unsupported};
    let doc = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "A"),
        )
        .unwrap()
        .file;
    for path in ["/styles/Normal", "/body/p[1]/r[1]"] {
        for (first, second) in [("shd", "shading"), ("shading", "shd")] {
            for other in ["00FF00", "FF0000"] {
                let json = format!(
                    r#"[{{"command":"set","path":"{path}","props":{{"{first}":"00FF00","{second}":"{other}","bold":true}}}}]"#
                );
                let commands = items(&json);
                let err = doc.apply(&commands[0]).unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedProperty);
                assert_eq!(err.property_wire(), Some(second));
                let expected = doc
                    .set(
                        path,
                        props! {Key::wire(first)=>"00FF00", Key::wire("bold")=>true},
                    )
                    .unwrap()
                    .to_bytes()
                    .unwrap();
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
                    let edit = doc.batch_with(&commands, &opts).unwrap();
                    let warnings = &applied(&edit.value()[0]).warnings;
                    assert_eq!(warnings.len(), 1);
                    assert_eq!(warnings[0].property_wire(), Some(second));
                    assert!(edit.file().to_bytes().unwrap() == expected);
                }
            }
        }
    }
}

#[test]
fn repeated_tabstops_still_take_the_last_assignment() {
    let doc = open(false);
    let path = "/body/p[1]";
    let both = doc
        .set(
            path,
            props! {Key::wire("tabstops")=>"720", Key::wire("TabStops")=>"1440"},
        )
        .unwrap();
    let last = doc.set(path, props! {Key::wire("tabs")=>"1440"}).unwrap();
    assert_eq!(both.to_bytes().unwrap(), last.to_bytes().unwrap());
}

#[test]
fn warning_mode_keeps_existing_edits_when_a_shorthand_overlaps() {
    let doc = duplicate_source();
    for (path, main, value, alias, other) in [
        ("/body/p[1]", "pbdr.top", "single", "border", "double"),
        ("/body/p[1]", "font.ea", "SimSun", "fontName", "Arial"),
        (
            "/body/p[1]/r[1]",
            "font",
            "Arial",
            "font.eastAsia",
            "SimSun",
        ),
        ("/body/p[1]/r[1]", "rtl", "true", "dir", "ltr"),
        ("/body/tbl[1]/tr[1]/tc[1]", "width", "1200", "gridSpan", "2"),
    ] {
        let expected = doc.set(path, props! {Key::wire(main)=>value}).unwrap();
        for ((a, x), (b, y)) in [
            ((alias, other), (main, value)),
            ((main, value), (alias, other)),
        ] {
            let json = format!(
                r#"[{{"command":"set","path":"{path}","props":{{"{a}":"{x}","{b}":"{y}"}}}}]"#
            );
            check_skip(&doc, &json, &expected, &[alias]);
        }
    }
}

#[test]
fn added_cells_check_alias_pairs_before_coercing_values() {
    let doc = duplicate_source();
    let row = "/body/tbl[1]/tr[1]";
    let expected = doc
        .add(row, NewNode::wire("cell").prop(Key::wire("text"), "Kept"))
        .unwrap()
        .file;
    for ((a, x), (b, y)) in [
        (("dir", "0"), ("bidi", "true")),
        (("bidi", "true"), ("dir", "0")),
    ] {
        let json = format!(
            r#"[{{"command":"add","parent":"{row}","type":"cell","props":{{"text":"Kept","{a}":"{x}","{b}":"{y}"}}}}]"#
        );
        check_skip(&doc, &json, &expected, &[a, b]);
    }
}

#[test]
fn warning_retries_keep_revision_metadata_separate_from_aliases() {
    use litchi_ops::batch::{Options, Unsupported};
    let doc = open(false);
    for (revision, keep, skipped) in [
        (
            "ins",
            r#","revision.author":"Ada""#,
            &["alignment", "halign"][..],
        ),
        ("del", "", &["revision.author", "revision.type"][..]),
    ] {
        let base = r#""command":"add","parent":"/body","type":"paragraph","props":{"text":"Added","align":"center""#;
        let request = format!(
            r#"[{{{base},"alignment":"right","revision.author":"Ada","halign":"left","revision.type":"{revision}"}}}}]"#
        );
        let plain = format!(r#"[{{{base}{keep}}}}}]"#);
        let expected = if revision == "ins" {
            doc.apply(&items(&plain)[0]).unwrap().into_file()
        } else {
            doc.clone()
        };
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let edit = doc.batch_with(items(&request), &opts).unwrap();
            let warnings = &applied(&edit.value()[0]).warnings;
            assert_eq!(warnings.len(), skipped.len());
            for key in skipped {
                assert!(warnings.iter().any(|e| e.property_wire() == Some(*key)));
            }
            assert!(edit.file().to_bytes().unwrap() == expected.to_bytes().unwrap());
        }
    }
}
