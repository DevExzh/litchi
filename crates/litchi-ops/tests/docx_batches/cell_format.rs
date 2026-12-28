use super::{
    CELL_PATH, XML, bytes_with_xml, cell_with_content, items, layout_value, main_document_xml,
    refused_cell_content,
};
use litchi_ops::{BatchMode, props};

#[test]
fn cell_formatting_after_a_page_field_is_reversible() {
    let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let table = format!(
        "<w:tbl><w:tr><w:tc>{field}</w:tc><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
    );
    let bytes = bytes_with_xml(&XML.replace("<w:sectPr/>", &format!("{field}{table}")));
    let commands = items(
        r##"[{"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"bold":true,"fill":"#112233","nowrap":true,"border.top":"single;8;FF0000","textDirection":"tbRl"}}]"##,
    );
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
    let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(main_document_xml(&saved).matches(field).count(), 2);
    for (key, value) in [
        ("bold", "true"),
        ("fill", "#112233"),
        ("nowrap", "true"),
        ("border.top", "single;8;FF0000;0"),
        ("textDirection", "tbRl"),
    ] {
        assert_eq!(
            layout_value(&saved, CELL_PATH, key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&saved)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn cell_equations_are_opaque_to_shortcuts_but_allow_layout_edits() {
    use litchi_ops::Key;
    let equation = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#;
    let body = format!("<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r>{equation}</w:p>");
    refused_cell_content(&body, "equation");
    let edited = cell_with_content(&body)
        .set(
            CELL_PATH,
            props! {
                Key::wire("valign") => "center", Key::wire("textDirection") => "tbRl",
                Key::wire("padding.top") => 80
            },
        )
        .unwrap();
    assert!(main_document_xml(&edited).contains(&body));
    let aligned = edited
        .set(
            CELL_PATH,
            props! {
                Key::wire("align") => "center", Key::wire("direction") => "rtl"
            },
        )
        .unwrap();
    let reopened = litchi_ops::open_bytes(aligned.to_bytes().unwrap()).unwrap();
    assert!(main_document_xml(&reopened).contains(equation));
    assert_eq!(
        layout_value(&reopened, CELL_PATH, "align").as_deref(),
        Some("center")
    );
    assert_eq!(
        layout_value(&reopened, CELL_PATH, "direction").as_deref(),
        Some("rtl")
    );
    assert_eq!(layout_value(&reopened, CELL_PATH, "bold"), None);
    assert!(
        reopened
            .set(CELL_PATH, props! {Key::wire("bold") => true})
            .is_err()
    );
    let foreign = body.replace(
        "http://schemas.openxmlformats.org/officeDocument/2006/math",
        "urn:other",
    );
    assert!(
        cell_with_content(&foreign)
            .set(CELL_PATH, props! {Key::wire("align") => "center"})
            .is_err()
    );
}

#[test]
fn body_paragraph_replacement_keeps_the_proofed_text_element() {
    use litchi_ops::Key;
    let proofed = r#"<w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">bbb</w:t></w:r><w:proofErr w:type="spellEnd"/>"#;
    let xml = XML.replace("<w:r><w:t>second</w:t></w:r>", proofed);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let edited = file
        .set("/body/p[2]", props! {Key::wire("text") => "NEW"})
        .unwrap();
    assert_eq!(main_document_xml(&edited), xml.replace(">bbb<", ">NEW<"));
}

#[test]
fn repeating_cell_text_preserves_the_proofed_run_and_paragraph() {
    let body = r#"<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/></w:rPr><w:cr/></w:r><w:proofErr w:type="spellEnd"/></w:p>"#;
    for value in ["NEW", ""] {
        let file = cell_with_content(body);
        let json =
            format!(r#"[{{"command":"set","path":"{CELL_PATH}","props":{{"text":"{value}"}}}}]"#);
        let set = items(&json);
        let first = file.batch(&set, BatchMode::Atomic).unwrap();
        assert!(super::applied(&first.value()[0]).changed);
        let bytes = first.file().to_bytes().unwrap();
        let saved = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let second = saved.batch(&set, BatchMode::Atomic).unwrap();
        assert!(!super::applied(&second.value()[0]).changed, "{value:?}");
        assert_eq!(second.file().to_bytes().unwrap(), bytes);
        assert_eq!(
            layout_value(second.file(), CELL_PATH, "bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            layout_value(second.file(), CELL_PATH, "align").as_deref(),
            Some("right")
        );
        assert_eq!(
            first
                .patch()
                .inverse()
                .apply(&saved)
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn cell_text_equality_includes_all_paragraphs() {
    use litchi_ops::Key;
    let first = r#"<w:p><w:r><w:t xml:space="preserve">first</w:t></w:r></w:p>"#;
    let file = cell_with_content(first);
    let same = file
        .set(CELL_PATH, props! {Key::wire("text") => "first"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());

    let second = "<w:p><w:r><w:t>remaining</w:t></w:r></w:p>";
    let file = cell_with_content(&format!("{first}{second}"));
    let shorter = file
        .set(CELL_PATH, props! {Key::wire("text") => "first"})
        .unwrap();
    assert!(!main_document_xml(&shorter).contains(second));
}

#[test]
fn cell_text_replaces_a_carriage_return_between_proofing_marks_in_place() {
    use litchi_ops::Key;
    let body = r#"<w:p><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/></w:rPr><w:cr/></w:r><w:proofErr w:type="spellEnd"/></w:p>"#;
    let file = cell_with_content(body);
    let edited = file
        .set(CELL_PATH, props! {Key::wire("text") => "later"})
        .unwrap();
    assert_eq!(
        main_document_xml(&edited),
        main_document_xml(&file).replace("<w:cr/>", "<w:t>later</w:t>")
    );
}

#[test]
fn proofing_marks_do_not_split_replacement_text_across_multiple_runs() {
    use litchi_ops::Key;
    let body = r#"<w:p><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>"#;
    let file = cell_with_content(body);
    let edited = file
        .set(CELL_PATH, props! {Key::wire("text") => "later"})
        .unwrap();
    assert_eq!(
        main_document_xml(&edited),
        main_document_xml(&file).replace(body, "<w:p><w:r><w:t>later</w:t></w:r></w:p>")
    );
}

#[test]
fn shading_round_trips_through_add_set_query_dump_and_undo() {
    use litchi_ops::{Key, PropValue};
    let commands = items(
        r##"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]","props":{"text":"name","shd":"#4472C4FF","bold":true}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]","type":"cell","props":{"text":"amount","shading":"pct25;red;FF112233"}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"shd":"pct25;FF0000;112233"}},
        {"command":"add","parent":"/body/p[2]","type":"run","props":{"text":"x","shd":"pct10;rgb(1,2,3);auto"}}
    ]"##,
    );
    let first = "/body/tbl[1]/tr[1]/tc[1]";
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let source = super::open(false);
        let commit = source.batch(&commands, mode).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let saved = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&saved)
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
        for query in [
            "tc[fill=#4472C4]",
            "tc[shd=#4472C4]",
            "tc[shading=red]",
            "tc[shading.val=pct25][shading.color=#112233]",
            r#"r[shd="pct10;010203;auto"]"#,
        ] {
            assert_eq!(saved.query(query).unwrap().count(), 1, "{query}");
        }
        let dump = saved.dump().unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for file in [&saved, replay.file()] {
            assert_eq!(
                layout_value(file, first, "fill").as_deref(),
                Some("#4472C4")
            );
            assert_eq!(layout_value(file, first, "shd"), None);
            for (key, value) in [
                ("fill", "#FF0000"),
                ("shading.val", "pct25"),
                ("shading.color", "#112233"),
            ] {
                assert_eq!(layout_value(file, CELL_PATH, key).as_deref(), Some(value));
            }
            assert_eq!(
                layout_value(file, "/body/p[2]/r[2]", "shading").as_deref(),
                Some("pct10;010203;auto")
            );
        }
        for (path, key) in [
            (first, "fill"),
            (CELL_PATH, "fill"),
            ("/body/p[2]/r[2]", "shading"),
        ] {
            let original = layout_value(&saved, path, key).unwrap();
            let same = saved
                .set(path, props! {Key::wire("shd")=>original.as_str()})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
            let json = format!(
                r#"[{{"command":"set","path":"{path}","props":{{"shd":"blue"}}}},{{"command":"set","path":"{path}","props":{{"shd":"{original}"}}}}]"#
            );
            let restored = saved.batch(items(&json), mode).unwrap();
            assert_eq!(layout_value(restored.file(), path, key).unwrap(), original);
            let cleared = saved
                .set(path, props! {Key::wire("shd")=>PropValue::Null})
                .unwrap();
            assert_eq!(layout_value(&cleared, path, key), None);
        }
    }
}

#[test]
fn cell_shading_preserves_foreign_markup_and_theme_colors() {
    use litchi_ops::Key;
    let tag = r#"<w:shd w:val="pct25" w:color="112233" w:fill="DDEEFF" w:themeFill="accent1" w:themeFillTint="33" xmlns:q="urn:extra" q:keep="here"/>"#;
    let file = cell_with_content(&format!("<w:tcPr>{tag}</w:tcPr><w:p/>"));
    for key in ["shd", "fill"] {
        let value = layout_value(&file, CELL_PATH, "fill").unwrap();
        let same = file
            .set(CELL_PATH, props! {Key::wire(key)=>value.as_str()})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
    let changed = file
        .set(CELL_PATH, props! {Key::wire("shd")=>"pct25;red;112233"})
        .unwrap();
    let xml = main_document_xml(&changed);
    assert!(xml.contains(r#"q:keep="here""#) && !xml.contains("themeFill"));
    assert_eq!(
        layout_value(&changed, CELL_PATH, "fill").as_deref(),
        Some("#FF0000")
    );
}

#[test]
fn shading_conflicts_and_invalid_values_do_not_partially_apply() {
    use litchi_ops::{Code, Key};
    let file = cell_with_content("<w:p/>");
    for path in [CELL_PATH, "/body/p[1]/r[1]"] {
        for pair in [["shd", "fill"], ["shading", "SHD"], ["shd", "SHD"]] {
            for [a, b] in [pair, [pair[1], pair[0]]] {
                let error = file
                    .set(path, props! {Key::wire(a)=>"red",Key::wire(b)=>"blue"})
                    .unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedProperty);
                assert_eq!(error.property_wire(), Some(b));
            }
        }
        for bad in ["garbage", "pct25;blue;?", "pct10;red;blue;black"] {
            let error = file
                .set(path, props! {Key::wire("bold")=>true,Key::wire("ShD")=>bad})
                .unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some("ShD"));
        }
    }
}

#[test]
fn unsupported_shading_preserves_extensions_and_applies_other_properties() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{Code, Key};
    let tag = r#"<w:shd w:val="clear" w:themeFill="accent1" xmlns:q="urn:extra" q:keep="here"/>"#;
    let file = cell_with_content(&format!("<w:tcPr>{tag}</w:tcPr><w:p/>"));
    let same = file
        .set(CELL_PATH, props! {Key::wire("fill")=>"accent1"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    for value in [
        "transparent",
        "#11223380",
        "gradient;red;blue;90",
        "gradient;FF0000;0000FF;-45",
        "gradient;red;blue;72000",
    ] {
        let mut commands = items(
            r#"[{"command":"set","path":"/body/p[1]","props":{"bold":true}},{"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]"}]"#,
        );
        commands[1].props = Some(
            litchi_ops::Props::new()
                .with(Key::wire("sHaDiNg"), value)
                .with(Key::wire("nowrap"), true),
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let one = file.apply_with(&commands[1], &opts).unwrap();
            let batch = file.batch_with(&commands, &opts).unwrap();
            let warnings = &super::applied(&batch.value()[1]).warnings;
            assert_eq!(warnings[0].item(), Some(1));
            for (file, warn) in [
                (one.file(), &one.value().warnings),
                (batch.file(), warnings),
            ] {
                assert_eq!(warn.len(), 1);
                assert_eq!(warn[0].code(), Code::UnsupportedProperty);
                assert_eq!(warn[0].property_wire(), Some("sHaDiNg"));
                assert_eq!(
                    layout_value(file, CELL_PATH, "nowrap").as_deref(),
                    Some("true")
                );
                assert!(main_document_xml(file).contains(tag));
            }
        }
    }
}

#[test]
fn clearing_cell_shading_is_independent_of_spelling() {
    use litchi_ops::{Key, PropValue};
    let file = cell_with_content(
        r#"<w:tcPr><w:shd w:val="pct25" w:color="112233" w:fill="FFFFFF"/></w:tcPr><w:p/>"#,
    );
    for key in ["fill", "shd", "shading"] {
        let clear = file
            .set(CELL_PATH, props! {Key::wire(key)=>PropValue::Null})
            .unwrap();
        assert_eq!(layout_value(&clear, CELL_PATH, "fill"), None);
        assert_eq!(
            layout_value(&clear, CELL_PATH, "shading.val").as_deref(),
            Some("pct25")
        );
        assert_eq!(
            layout_value(&clear, CELL_PATH, "shading.color").as_deref(),
            Some("#112233")
        );
        let removed = file
            .set(CELL_PATH, props! {Key::wire(key)=>"transparent"})
            .unwrap();
        assert!(!main_document_xml(&removed).contains("<w:shd"));
    }
}

#[test]
fn officecli_shading_values_work_beside_text_properties() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{Code, Key, Props};
    let file = cell_with_content(
        r#"<w:tcPr><w:shd w:val="pct10" w:fill="010203" w:color="040506"/></w:tcPr><w:p><w:r><w:t>x</w:t></w:r></w:p>"#,
    );
    let opts = Options::new().unsupported(Unsupported::Warn);
    for path in [CELL_PATH, "/body/p[1]/r[1]", "/body/p[1]"] {
        let mut cmd = litchi_ops::BatchItem::new("set");
        cmd.path = Some(path.into());
        for (value, expected) in [
            ("FF0000;clear", "#FF0000"),
            ("FF0000;pct25;0000FF", "#FF0000"),
            (
                "DDEEFF;themeFill=accent1;themeFillTint=33",
                "#DDEEFF;themeColor=accent1;themeTint=33",
            ),
            (
                "DDEEFF;themeFill=accent1;themeFillShade=BF",
                "#DDEEFF;themeColor=accent1;themeShade=BF",
            ),
        ] {
            cmd.props = Some(
                Props::new()
                    .with(Key::wire("bold"), true)
                    .with(Key::wire("ShD"), value),
            );
            let result = file.apply_with(&cmd, &opts).unwrap();
            assert!(result.value().warnings.is_empty());
            assert_eq!(
                layout_value(result.file(), path, "fill").as_deref(),
                Some(expected)
            );
            let run = if path == "/body/p[1]" {
                "/body/p[1]/r[1]"
            } else {
                path
            };
            assert_eq!(
                layout_value(result.file(), run, "bold").as_deref(),
                Some("true"),
                "{path} {value}"
            );
            if path == CELL_PATH {
                assert_eq!(layout_value(result.file(), path, "shading.val"), None);
            }
            let same = result
                .file()
                .set(path, props! {Key::wire("ShD")=>value})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), result.file().to_bytes().unwrap());
        }
        for bad in ["bogus;FF0000", "gradient;red;blue;x", "FF0000;bogus"] {
            let err = file
                .set(path, props! {Key::wire("ShD")=>bad,Key::wire("bold")=>true})
                .unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
            assert_eq!(err.property_wire(), Some("ShD"));
        }
    }
}

#[test]
fn clearing_plain_word_cell_shading_removes_automatic_foreground() {
    use litchi_ops::{Key, PropValue};
    let file = cell_with_content(
        r#"<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/></w:tcPr><w:p/>"#,
    );
    for key in ["fill", "shd", "shading"] {
        let cleared = file
            .set(CELL_PATH, props! {Key::wire(key)=>PropValue::Null})
            .unwrap();
        assert!(!main_document_xml(&cleared).contains("<w:shd"));
        let same = cleared
            .set(CELL_PATH, props! {Key::wire(key)=>PropValue::Null})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), cleared.to_bytes().unwrap());
    }
}

#[test]
fn vertical_alignment_and_replacement_text_share_a_cell_edit() {
    for order in [
        r#""text":"Report","valign":"center""#,
        r#""valign":"center","text":"Report""#,
    ] {
        let json = format!(
            r#"[{{"command":"set","path":"{CELL_PATH}","props":{{{order},"bold":true,"shd":"4472C4"}}}}]"#
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let file = cell_with_content("<w:p/>");
            let commit = file.batch(items(&json), mode).unwrap();
            assert!(super::applied(&commit.value()[0]).changed);
            let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
            assert!(main_document_xml(&saved).contains("<w:t>Report</w:t>"));
            for (name, want) in [("valign", "center"), ("bold", "true"), ("fill", "#4472C4")] {
                assert_eq!(layout_value(&saved, CELL_PATH, name).as_deref(), Some(want));
            }
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(&saved)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}
