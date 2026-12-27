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

fn page_with(code: &str) -> super::File {
    litchi_ops::open_bytes(super::bytes())
        .unwrap()
        .add(
            "/body",
            NewNode::wire("field")
                .prop(Key::wire("instruction"), code)
                .prop(Key::wire("text"), "cached"),
        )
        .unwrap()
        .file
}

#[test]
fn optional_if_results_and_attached_switches_keep_their_positions() {
    for (before, key, value, expected) in [
        (r#"IF 1 = 1 "a""#, "trueText", "T", r#"IF 1 = 1 "T""#),
        (r#"IF 1 = 1 "a""#, "falseText", "F", r#"IF 1 = 1 "a" "F""#),
        ("IF 1 = 1", "falseText", "F", r#"IF 1 = 1 "" "F""#),
        ("IF 1 = 1", "expression", "2=2", "IF 2=2"),
        (
            r#"IF "a b"="c d" "yes""#,
            "expression",
            "1=2",
            r#"IF 1=2 "yes""#,
        ),
        (
            r#"IF { MERGEFIELD name } = "c d" "yes""#,
            "trueText",
            "Y",
            r#"IF { MERGEFIELD name } = "c d" "Y""#,
        ),
        (
            r#"DATE \@"dd MMM yyyy" \* MERGEFORMAT"#,
            "format",
            "HH:mm",
            r#"DATE \@"HH:mm" \* MERGEFORMAT"#,
        ),
        (
            r#"DATE \@ “dd MMM”"#,
            "format",
            "HH:mm",
            r#"DATE \@ "HH:mm""#,
        ),
        (r"=1+2 \#0.00", "format", "0.0", r#"=1+2 \#"0.0""#),
        (r#"DATE \@"yyyy""#, "format", "", "DATE"),
        (r"REF bk\h", "hyperlink", "false", "REF bk"),
        (
            r#"HYPERLINK "a" \l "target""#,
            "name",
            r"C:\dir\",
            r#"HYPERLINK "C:\\dir\\" \l "target""#,
        ),
        (
            r"PAGE \* MERGEFORMAT",
            "fieldType",
            "numpages",
            r"NUMPAGES \* MERGEFORMAT",
        ),
    ] {
        let file = page_with(before);
        let set = || props! {Key::wire(key)=>value};
        let changed = file.set("/field[1]", set()).unwrap();
        assert_eq!(
            layout_value(&changed, "/field[1]", "instruction").as_deref(),
            Some(expected),
            "{before}"
        );
        let same = changed.set("/field[1]", set()).unwrap();
        assert_eq!(
            same.to_bytes().unwrap(),
            changed.to_bytes().unwrap(),
            "{expected}"
        );
    }
}

#[test]
fn inserting_a_cache_into_a_shared_run_keeps_the_separator_inside_the_field() {
    for split in ["", "</w:r><w:r>"] {
        let xml=XML.replace("<w:sectPr/>",&format!(r#"<w:p><w:r><w:t>L</w:t><w:fldChar w:fldCharType="begin"/>{split}<w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="end"/><w:t>R</w:t></w:r></w:p>"#));
        let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        let set = file
            .set("/field[1]", props! {Key::wire("text")=>"9"})
            .unwrap();
        assert_eq!(
            set.get("/field[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("9")
        );
        let xml = main_document_xml(&set);
        assert!(
            xml.contains(r#"</w:instrText><w:fldChar w:fldCharType="separate"/>"#),
            "{xml}"
        );
    }
}

#[test]
fn removing_results_keeps_range_anchors_and_drops_non_text_items() {
    let head = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
    for (begin, end) in [
        (head, r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#),
        (r#"<w:fldSimple w:instr="PAGE">"#, "</w:fldSimple>"),
    ] {
        let marks = r#"<w:bookmarkStart w:id="1" w:name="keep"/><w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>"#;
        let result = r#"<w:r><w:pict/><w:footnoteReference w:id="2"/></w:r><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#;
        let xml=XML.replace("<w:sectPr/>",&format!(r#"<w:p><w:commentRangeStart w:id="2"/>{begin}{marks}{result}{end}<w:bookmarkEnd w:id="1"/></w:p>"#));
        let bytes = bytes_with_xml(&xml);
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let cmds = items(r#"[{"command":"remove","path":"/field[1]"}]"#);
        let batch = file.batch(&cmds, BatchMode::Atomic).unwrap();
        let after = main_document_xml(batch.file());
        assert!(after.contains(marks));
        for part in ["oMath", "fldChar", "fldSimple", "pict", "footnoteReference"] {
            assert!(!after.contains(part), "{after}");
        }
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

fn resource_field(shared: bool, other_note: bool) -> Vec<u8> {
    use std::io::{Cursor, Write as _};
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let opts =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let rels = "http://schemas.openxmlformats.org/package/2006/relationships";
    let payload = r#"<w:r><w:pict><v:shape><v:imagedata r:id="img"/></v:shape></w:pict><w:footnoteReference w:id="4"/></w:r>"#;
    let retained = if shared { payload } else { "" };
    let second = if other_note {
        r#"<w:footnote w:id="5"><w:p><w:r><w:t>kept</w:t></w:r></w:p></w:footnote>"#
    } else {
        ""
    };
    for (path,part) in [
        ("[Content_Types].xml",r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>"#.to_owned()),
        ("_rels/.rels",format!(r#"<Relationships xmlns="{rels}"><Relationship Id="doc" Type="{r}/officeDocument" Target="word/document.xml"/></Relationships>"#)),
        ("word/_rels/document.xml.rels",format!(r#"<Relationships xmlns="{rels}"><Relationship Id="img" Type="{r}/image" Target="media/pic.png"/><Relationship Id="notes" Type="{r}/footnotes" Target="footnotes.xml"/></Relationships>"#)),
        ("word/footnotes.xml",format!(r#"<w:footnotes xmlns:w="{ns}"><w:footnote w:id="4"><w:p><w:r><w:t>target</w:t></w:r></w:p></w:footnote>{second}</w:footnotes>"#)),
        ("word/document.xml",format!(r#"<w:document xmlns:w="{ns}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="{r}"><w:body><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> INCLUDEPICTURE "x" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{payload}<w:r><w:fldChar w:fldCharType="end"/></w:r>{retained}</w:p><w:sectPr/></w:body></w:document>"#)),
        ("word/media/pic.png","picture".to_owned()),
    ] {
        zip.start_file(path,opts).unwrap();
        zip.write_all(part.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn removing_a_field_releases_only_its_unshared_resources() {
    use std::io::{Cursor, Read as _};
    for (shared, other) in [(false, false), (true, false), (false, true)] {
        let original = resource_field(shared, other);
        let file = litchi_ops::open_bytes(original.clone()).unwrap();
        let batch = file
            .batch(
                &items(r#"[{"command":"remove","path":"/field[1]"}]"#),
                BatchMode::Atomic,
            )
            .unwrap();
        let bytes = batch.file().to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
        assert_eq!(zip.by_name("word/media/pic.png").is_ok(), shared);
        assert_eq!(zip.by_name("word/footnotes.xml").is_ok(), shared || other);
        if other {
            let mut notes = String::new();
            zip.by_name("word/footnotes.xml")
                .unwrap()
                .read_to_string(&mut notes)
                .unwrap();
            assert!(notes.contains("kept") && !notes.contains("target"));
        }
        let saved = litchi_ops::open_bytes(bytes).unwrap();
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(&saved)
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
    }
}

#[test]
fn raw_code_wins_on_add_and_warning_mode_keeps_supported_assignments() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, ItemResult, Props};
    let source = litchi_ops::open_bytes(super::bytes()).unwrap();
    for kind in ["field", "page", "seq", "mergefield"] {
        let add = NewNode::wire(kind)
            .prop(Key::wire("name"), "")
            .prop(Key::wire("fieldType"), "page")
            .prop(Key::wire("instruction"), "NUMPAGES");
        let file = source.add("/body", add).unwrap().file;
        assert_eq!(
            layout_value(&file, "/field[1]", "instruction").as_deref(),
            Some("NUMPAGES")
        );
    }
    for (kind, name) in [("mergefield", "A"), ("ref", "A B")] {
        let file = source
            .add(
                "/body",
                NewNode::wire("field")
                    .prop(Key::wire("fieldType"), kind)
                    .prop(Key::wire("name"), format!("\"{name}\"")),
            )
            .unwrap()
            .file;
        assert_eq!(
            layout_value(&file, "/field[1]", "name").as_deref(),
            Some(name)
        );
        assert_eq!(
            file.get("/field[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(format!("«{name}»").as_str())
        );
    }
    let page = page_with("PAGE");
    let opts = Options::new().unsupported(Unsupported::Warn);
    for pair in [
        [("TyPe", "page"), ("code", "NUMPAGES")],
        [("code", "NUMPAGES"), ("TyPe", "page")],
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some("/field[1]".into());
        item.props = Some(Props::from_wire(pair));
        let edit = page.batch_with([item], &opts).unwrap();
        let ItemResult::Applied(done) = &edit.value()[0] else {
            panic!("instruction was dropped")
        };
        assert_eq!(done.warnings[0].property_wire(), Some("TyPe"));
        assert_eq!(
            layout_value(edit.file(), "/field[1]", "instruction").as_deref(),
            Some("NUMPAGES")
        );
    }
}

#[test]
fn changing_an_if_result_keeps_the_nested_comparison_operand() {
    for operand in [
        r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="end"/></w:r>"#,
        r#"<w:fldSimple w:instr=" MERGEFIELD Code "><w:r><w:instrText>Alex</w:instrText></w:r></w:fldSimple>"#,
    ] {
        let xml=XML.replace("<w:sectPr/>",&format!(r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> IF </w:instrText></w:r>{operand}<w:r><w:instrText> = 1 "yes" </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>yes</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#));
        let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        let set = file
            .set("/field[1]", props! {Key::wire("falseText")=>"no"})
            .unwrap();
        let xml = main_document_xml(&set);
        assert!(
            xml.contains(operand) && xml.contains("&quot;yes&quot; &quot;no&quot;"),
            "{xml}"
        );
        assert_eq!(set.query("field").unwrap().count(), 2);
        assert!(
            set.set("/field[1]", props! {Key::wire("expression")=>"2=2"})
                .is_err()
        );
    }
}

#[test]
fn anchors_keep_the_prefix_declared_on_a_removed_field() {
    let xml=XML.replace("<w:sectPr/>",r#"<w:p><w:fldSimple w:instr="PAGE" xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><q:bookmarkStart q:id="1" q:name="B"/><w:r><w:t>2</w:t></w:r></w:fldSimple><w:bookmarkEnd w:id="1"/></w:p>"#);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let after = file.remove("/field[1]").unwrap();
    assert_eq!(
        layout_value(&after, "/bookmark[1]", "name").as_deref(),
        Some("B")
    );
}

#[test]
fn an_unclosed_quote_cannot_swallow_a_new_switch_or_if_text() {
    for (code, key, value) in [
        ("REF “a", "HyperLink", "true"),
        (r#"DATE \* "bad"#, "FormaT", "yyyy"),
        (r#"IF a=b "x"#, "falseText", "f"),
        (r#"IF a="b"#, "trueText", "t"),
    ] {
        let file = page_with(code);
        let err = file
            .set("/field[1]", props! {Key::wire(key)=>value})
            .unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
    }
}

#[test]
fn consecutive_field_edits_match_separate_writes_and_reindex_a_repeated_target() {
    let field = r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#;
    let xml = XML.replace(
        "<w:sectPr/>",
        &format!("<w:p>{field}{field}</w:p><w:p>{field}</w:p><w:sectPr/>"),
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let input = items(
        r#"[
        {"command":"set","path":"/field[1]","props":{"code":"NUMPAGES","text":"4"}},
        {"command":"set","path":"/field[3]","props":{"text":"1"}},
        {"command":"set","path":"/field[2]","props":{"text":"3","code":"NUMPAGES"}},
        {"command":"set","path":"/field[1]","props":{"text":"1","code":"PAGE"}}
    ]"#,
    );
    for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
        let grouped = file.batch(&input[..3], mode).unwrap();
        assert_eq!(grouped.diagnostics().commits(), 1);
        let done = file.batch(&input, mode).unwrap();
        let mut expected = file.clone();
        for (item, result) in input.iter().zip(done.value()) {
            let single = expected.apply(item).unwrap();
            assert_eq!(single.value().changed, super::applied(result).changed);
            expected = single.into_file();
        }
        assert_eq!(main_document_xml(&expected), main_document_xml(done.file()));
        assert_eq!(
            done.patch()
                .inverse()
                .apply(done.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
    let mut bad = input;
    bad[2].path = Some("/field[5]".into());
    assert_eq!(
        file.batch(&bad, BatchMode::Atomic).unwrap_err().item(),
        Some(2)
    );
    let done = file.batch(&bad, BatchMode::BestEffort).unwrap();
    assert!(super::applied(&done.value()[3]).changed);
}

#[test]
fn remove_only_runs_emptied_by_a_field_cut() {
    let field = r#"<w:fldChar w:fldCharType="begin"/> <w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="end"/>"#;
    for suffix in ["", field, "<w:t>keep</w:t>", "<!--keep-->"] {
        let props = " <w:rPr><w:b/></w:rPr> ";
        let run = format!("<w:r>{props}{field}{suffix} </w:r>");
        let xml = XML.replace("<w:sectPr/>", &format!("<w:p>{run}</w:p>"));
        let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        let expected = if suffix.is_empty() {
            String::new()
        } else {
            format!("<w:r>{props} {suffix} </w:r>")
        };
        assert_eq!(
            main_document_xml(&file.remove("/field[1]").unwrap()),
            xml.replace(&run, &expected)
        );
    }
}

#[test]
fn a_second_pass_can_release_the_first_group_before_collecting_more_fields() {
    let xml = XML.replace(
        "<w:sectPr/>",
        &format!(
            "<w:p>{}</w:p>",
            r#"<w:fldSimple w:instr="PAGE"/>"#.repeat(5)
        ),
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let commands = items(
        r#"[
        {"command":"set","path":"/field[1]","props":{"instruction":"NUMPAGES"}},
        {"command":"set","path":"/field[2]","props":{"instruction":"NUMPAGES"}},
        {"command":"set","path":"/field[1]","props":{"instruction":"PAGE"}},
        {"command":"set","path":"/field[2]","props":{"instruction":"PAGE"}},
        {"command":"set","path":"/field[3]","props":{"instruction":"SECTIONPAGES"}},
        {"command":"set","path":"/field[4]","props":{"instruction":"SECTIONPAGES"}},
        {"command":"set","path":"/field[5]","props":{"instruction":"SECTIONPAGES"}}
    ]"#,
    );
    let done = file.batch(&commands, BatchMode::Atomic).unwrap();
    assert_eq!(done.diagnostics().commits(), 2);
    assert_eq!(
        layout_value(done.file(), "/field[1]", "instruction").as_deref(),
        Some("PAGE")
    );
    assert_eq!(
        layout_value(done.file(), "/field[5]", "instruction").as_deref(),
        Some("SECTIONPAGES")
    );
}
