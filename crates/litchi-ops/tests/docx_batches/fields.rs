use super::{XML, bytes_with_xml, items, layout_value, main_document_xml};
use litchi_ops::{BatchMode, Key, NewNode, props};

#[test]
fn field_options_apply_to_all_runs_and_seq_renaming_keeps_switches() {
    let file = litchi_ops::open_bytes(super::bytes())
        .unwrap()
        .add(
            "/body/p[1]",
            NewNode::wire("field")
                .prop(Key::wire("fieldType"), "seq")
                .prop(Key::wire("identifier"), "Table")
                .prop(Key::wire("fldLock"), true)
                .prop(Key::wire("vertAlign"), "superscript")
                .prop(Key::wire("text"), "3"),
        )
        .unwrap()
        .file;
    let xml = main_document_xml(&file);
    assert_eq!(xml.matches("w:vertAlign").count(), 5);
    let path = "/field[1]";
    assert_eq!(layout_value(&file, path, "id").as_deref(), Some("Table"));
    assert_eq!(
        layout_value(&file, path, "fldLock").as_deref(),
        Some("true")
    );
    let batch = items(
        r#"[{"command":"set","path":"/field[1]","props":{"id":"Diagram"}},{"command":"set","path":"/field[1]","props":{"id":"Table"}}]"#,
    );
    let saved = file.batch(&batch, BatchMode::Atomic).unwrap();
    assert_eq!(
        layout_value(saved.file(), path, "id").as_deref(),
        Some("Table")
    );

    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-layout-extensions.docx")
            .to_vec(),
    )
    .unwrap();
    let old = file.to_bytes().unwrap();
    assert_eq!(layout_value(&file, path, "id").as_deref(), Some("Figure"));
    let same = file
        .set(
            path,
            props! {Key::wire("id")=>"Figure",Key::wire("fieldType")=>"SEQ"},
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), old);
    let changed = file
        .set(path, props! {Key::wire("id")=>"Illustration"})
        .unwrap();
    assert_eq!(
        layout_value(&changed, path, "instruction").as_deref(),
        Some(r"SEQ Illustration \* ARABIC")
    );
    assert!(!main_document_xml(&changed.remove(path).unwrap()).contains("SEQ Illustration"));
}

#[test]
fn a_shared_run_and_nested_field_remain_balanced_across_paragraphs() {
    let field = r#"<w:p><w:r><w:t>left</w:t><w:fldChar w:fldCharType="begin"/><w:instrText>PA</w:instrText></w:r><w:r><w:instrText>GE</w:instrText><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>13</w:t></w:r></w:p><w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>2</w:t><w:fldChar w:fldCharType="end"/></w:r><w:r><w:fldChar w:fldCharType="end"/><w:t>right</w:t></w:r></w:p>"#;
    for ns in [
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    ] {
        let xml = XML
            .replace("<w:sectPr/>", field)
            .replace(
                "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
                ns,
            )
            .replace("w:", "x:")
            .replace("xmlns:w=", "xmlns:x=");
        let bytes = bytes_with_xml(&xml);
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let edit = file
            .set("/field[2]", props! {Key::wire("code")=>"NUMPAGES"})
            .unwrap();
        assert_eq!(
            layout_value(&edit, "/field[1]", "instruction").as_deref(),
            Some("PAGE")
        );
        assert_eq!(
            layout_value(&edit, "/field[2]", "instruction").as_deref(),
            Some("NUMPAGES")
        );
        let kept = edit.remove("/field[2]").unwrap();
        assert_eq!(kept.query("field").unwrap().count(), 1);
        assert_eq!(main_document_xml(&kept).matches("<x:fldChar ").count(), 3);
        let batch = items(r#"[{"command":"remove","path":"/field[1]"}]"#);
        let removed = file.batch(&batch, BatchMode::Atomic).unwrap();
        let xml = main_document_xml(removed.file());
        assert!(xml.contains(">left<") && xml.contains(">right<"));
        for part in ["fldChar", "instrText", ">13<", ">2<"] {
            assert!(!xml.contains(part), "{xml}");
        }
        assert_eq!(
            removed
                .patch()
                .inverse()
                .apply(removed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn field_codes_and_typed_edits_are_atomic() {
    let file = litchi_ops::open_bytes(super::bytes())
        .unwrap()
        .add("/body", NewNode::wire("page"))
        .unwrap()
        .file;
    let path = "/field[1]";
    for props in [
        props! {Key::wire("fieldType")=>"date",Key::wire("format")=>"yyyy"},
        props! {Key::wire("format")=>"yyyy",Key::wire("fieldType")=>"date"},
    ] {
        let set = file.set(path, props).unwrap();
        assert_eq!(
            layout_value(&set, path, "instruction").as_deref(),
            Some(r#"DATE \@ "yyyy""#)
        );
        let same = set.set(path, props! {Key::wire("format")=>"yyyy"}).unwrap();
        assert_eq!(set.to_bytes().unwrap(), same.to_bytes().unwrap());
    }
    for props in [
        props! {Key::wire("id")=>"n",Key::wire("name")=>"m"},
        props! {Key::wire("name")=>"m",Key::wire("id")=>"n"},
        props! {Key::wire("type")=>"date",Key::wire("instruction")=>"PAGE"},
        props! {Key::wire("code")=>"PAGE",Key::wire("instruction")=>"PAGE"},
    ] {
        assert!(file.set(path, props).is_err());
    }
}

#[test]
fn raw_instructions_are_stored_inertly_and_reapply_without_dirtying_the_field() {
    let file = litchi_ops::open_bytes(super::bytes()).unwrap();
    let path = "/field[1]";
    for code in [
        r#"INCLUDEPICTURE "x.png""#,
        r#"INCLUDETEXT "file""#,
        "DDEAUTO app",
        "INCLUDE file",
    ] {
        let added = file
            .add(
                "/body",
                NewNode::wire("field")
                    .prop(Key::wire("instr"), code)
                    .prop(Key::wire("text"), "cached"),
            )
            .unwrap()
            .file;
        let before = added.to_bytes().unwrap();
        let kind = code.split_whitespace().next().unwrap().to_ascii_lowercase();
        for props in [
            props! {Key::wire("type")=>kind},
            props! {Key::wire("CoDe")=>code},
        ] {
            assert_eq!(added.set(path, props).unwrap().to_bytes().unwrap(), before);
        }
        let edited = added
            .set(
                path,
                props! {Key::wire("instruction")=>code,Key::wire("text")=>"new"},
            )
            .unwrap();
        assert!(main_document_xml(&edited).contains(">new<"));
        assert_eq!(
            layout_value(&edited, path, "instruction").as_deref(),
            Some(code)
        );
        let changed = edited
            .set(path, props! {Key::wire("code")=>"DDE another"})
            .unwrap();
        assert_eq!(
            layout_value(&changed, path, "instruction").as_deref(),
            Some("DDE another")
        );
    }
}

#[test]
fn empty_simple_field_takes_code_and_cache_together() {
    let xml = XML.replace(
        "<w:sectPr/>",
        r#"<w:p><w:fldSimple xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" q:instr = "PAGE" w:dirty = "false" w:fldLock="true"/></w:p>"#,
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    for props in [
        props! {Key::wire("instruction")=>"NUMPAGES",Key::wire("text")=>"17"},
        props! {Key::wire("text")=>"17",Key::wire("instruction")=>"NUMPAGES"},
    ] {
        let edited = file.set("/field[1]", props).unwrap();
        assert_eq!(
            layout_value(&edited, "/field[1]", "instruction").as_deref(),
            Some("NUMPAGES")
        );
        assert_eq!(
            layout_value(&edited, "/field[1]", "fldLock").as_deref(),
            Some("true")
        );
        assert_eq!(
            edited
                .get("/field[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("17")
        );
    }
}

#[test]
fn unsupported_field_operands_leave_the_cache_edit_in_warning_mode() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, ItemResult, Props};

    let file = litchi_ops::open_bytes(super::bytes())
        .unwrap()
        .add("/body", NewNode::wire("page"))
        .unwrap()
        .file;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for invalid in [("IdEnTiFiEr", "Figure"), ("TyPe", "ref"), ("Name", "Ref")] {
            let mut item = BatchItem::new("set");
            item.path = Some("/field[1]".into());
            item.props = Some(Props::from_wire([invalid, ("text", "cached")]));
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let batch = file.batch_with([item], &options).unwrap();
            let ItemResult::Applied(done) = &batch.value()[0] else {
                panic!("cache edit refused");
            };
            assert_eq!(done.warnings.len(), 1);
            assert_eq!(done.warnings[0].property_wire(), Some(invalid.0));
            assert!(main_document_xml(batch.file()).contains(">cached<"));
        }
    }
}
