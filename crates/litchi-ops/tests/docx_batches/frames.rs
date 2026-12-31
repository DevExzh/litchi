use super::{XML, applied, bytes_with_xml, items, layout_value, main_document_xml, open};
use litchi_ops::{BatchMode, Code, Key, PropValue, props};

#[test]
fn paragraph_frames_round_trip_and_undo() {
    let commands = items(
        r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Framed","framePr.w":4320,"framePr.h":720,"framePr.wrap":"around","framePr.hAnchor":"margin","framePr.vAnchor":"text","framePr.hSpace":180,"framePr.vSpace":180,"framePr.x":-30,"framePr.y":90}},
        {"command":"set","path":"/body/p[1]","props":{"framePr.dropCap":"drop","framePr.lines":3}}
    ]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let source = open(false);
        let commit = source.batch(&commands, mode).unwrap();
        let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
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
        let dump = saved.dump().unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for file in [&saved, replay.file()] {
            assert_eq!(
                file.query("p[framePr.w=4320][framePr.wrap=around]")
                    .unwrap()
                    .count(),
                1
            );
            assert_eq!(
                file.query("p[framePr.dropCap=drop][framePr.lines=3]")
                    .unwrap()
                    .count(),
                1
            );
            assert_eq!(file.query("p[framePr.w=4320]").unwrap().count(), 1);
            assert_eq!(file.query("p[keepNext=true]").unwrap().count(), 0);
            assert_eq!(layout_value(file, "/body/p[2]", "framePr.w"), None);
        }
        let mut cleared = saved.clone();
        for (p, field, a, b) in [
            (3, "w", "4320", "1440"),
            (3, "h", "720", "240"),
            (3, "x", "-30", "30"),
            (3, "y", "90", "-90"),
            (3, "hSpace", "180", "20"),
            (3, "vSpace", "180", "60"),
            (3, "hAnchor", "margin", "text"),
            (3, "vAnchor", "text", "page"),
            (3, "wrap", "around", "none"),
            (1, "dropCap", "drop", "margin"),
            (1, "lines", "3", "2"),
            (1, "wrap", "around", "auto"),
        ] {
            let path = format!("/body/p[{p}]");
            let key = format!("framePr.{field}");
            for file in [&saved, replay.file()] {
                assert_eq!(layout_value(file, &path, &key).as_deref(), Some(a), "{key}");
            }
            let step =
                |v| format!(r#"{{"command":"set","path":"{path}","props":{{"{key}":"{v}"}}}}"#);
            let staged = saved
                .batch(
                    items(&format!(
                        "[{},{},{},{}]",
                        step(a),
                        step(b),
                        step(a),
                        step(a)
                    )),
                    mode,
                )
                .unwrap();
            assert_eq!(
                staged
                    .value()
                    .iter()
                    .map(|r| applied(r).changed)
                    .collect::<Vec<_>>(),
                [false, true, true, false],
                "{key}"
            );
            let same = saved
                .set(path.as_str(), props! {Key::wire(&key)=>a})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), saved.to_bytes().unwrap(), "{key}");
            cleared = cleared
                .set(path.as_str(), props! {Key::wire(&key)=>PropValue::Null})
                .unwrap();
        }
        assert!(!main_document_xml(&cleared).contains("framePr"));
    }
}

#[test]
fn frame_edits_preserve_opaque_xml_and_other_paragraphs() {
    let xml=XML.replacen("<w:p>",r#"<w:p><w:pPr><w:framePr w:w="72pt" w:x="50" w:xAlign="right" w:hRule="exact" xmlns:z="urn:extra" z:custom='intact'/></w:pPr>"#,1);
    let original = bytes_with_xml(&xml);
    let doc = litchi_ops::open_bytes(original.clone()).unwrap();
    let path = "/body/p[1]";
    let same = doc
        .set(path, props! {Key::wire("framePr.w")=>1440})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), original);
    let changed = doc.set(path, props! {Key::wire("framePr.x")=>50}).unwrap();
    assert_eq!(
        main_document_xml(&changed),
        xml.replace(r#" w:xAlign="right""#, "")
    );
    for (k, v) in [
        ("framePr.w", "-1"),
        ("framePr.h", "invalid"),
        ("framePr.wrap", "bogus"),
        ("framePr.lines", "-1"),
    ] {
        assert_eq!(
            doc.set(path, props! {Key::wire(k)=>v}).unwrap_err().code(),
            Code::InvalidValue
        );
    }
    assert!(
        doc.set(
            path,
            props! {Key::wire("framePr.w")=>100,Key::wire("FramePr.W")=>200}
        )
        .is_err()
    );
}

#[test]
fn new_drop_caps_wrap_and_explicit_wrapping_wins_in_either_order() {
    let path = "/body/p[1]";
    let file = open(false);
    for keys in [
        props! {Key::wire("framePr.dropCap")=>"drop",Key::wire("framePr.wrap")=>"through"},
        props! {Key::wire("framePr.wrap")=>"through",Key::wire("framePr.dropCap")=>"drop"},
    ] {
        let edited = file.set(path, keys).unwrap();
        assert_eq!(
            layout_value(&edited, path, "framePr.wrap").as_deref(),
            Some("through")
        );
    }
    let edit = file
        .set(path, props! {Key::wire("framePr.dropCap")=>"drop"})
        .unwrap();
    assert_eq!(
        layout_value(&edit, path, "framePr.wrap").as_deref(),
        Some("around")
    );
}

#[test]
fn incomplete_frames_warn_once_and_keep_readable_settings() {
    let source = XML.replace(
        "<w:p>",
        r#"<w:p><w:pPr><w:framePr w:xAlign="left" w:w="invalid" w:h="720"/></w:pPr>"#,
    );
    let doc = litchi_ops::open_bytes(bytes_with_xml(&source)).unwrap();
    let dump = doc.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.property_wire() == Some("framePr"))
            .count(),
        1
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(
        layout_value(replay.file(), "/body/p[1]", "framePr.h").as_deref(),
        Some("720")
    );
    let err = doc
        .set(
            "/body/p[1]",
            props! {Key::wire("FramePr.H")=>PropValue::Null},
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("FramePr.H"));
}

#[test]
fn removing_the_drop_cap_and_wrapping_works_in_either_order() {
    let p = "/body/p[1]";
    let cap = Key::wire("framePr.dropCap");
    let wrap = Key::wire("framePr.wrap");
    let doc = open(true).set(p, props! {cap.clone()=>"drop"}).unwrap();
    assert_eq!(
        doc.set(p, props! {wrap.clone()=>PropValue::Null})
            .unwrap_err()
            .code(),
        Code::UnsupportedProperty
    );
    for keys in [
        props! {cap.clone()=>PropValue::Null,wrap.clone()=>PropValue::Null},
        props! {wrap=>PropValue::Null,cap=>PropValue::Null},
    ] {
        assert!(!main_document_xml(&doc.set(p, keys).unwrap()).contains("framePr"));
    }
}

#[test]
fn frame_refusals_keep_the_other_assignments_in_warning_mode() {
    use litchi_ops::batch::{Options, Unsupported};
    for (tag, key) in [
        (
            r#"<w:framePr w:w="50" xmlns:z="urn:extra" z:custom="intact"/>"#,
            "FramePr.W",
        ),
        (r#"<w:framePr w:w="50"/><w:framePr w:w="80"/>"#, "FramePr.W"),
        (
            r#"<w:framePr w:dropCap="margin" w:wrap="around"/>"#,
            "FramePr.Wrap",
        ),
    ] {
        let xml = XML.replacen("<w:p>", &format!("<w:p><w:pPr>{tag}</w:pPr>"), 1);
        let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        if key == "FramePr.W" {
            assert!(
                file.dump()
                    .unwrap()
                    .warnings()
                    .iter()
                    .any(|e| e.property_wire() == Some("framePr"))
            );
        }
        let json = format!(
            r#"[
            {{"command":"set","path":"/body/p[2]","props":{{"align":"center"}}}},
            {{"command":"set","path":"/body/p[1]","props":{{"keepNext":true,"{key}":null}}}}
        ]"#
        );
        let commands = items(&json);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let one = file.apply_with(&commands[1], &options).unwrap();
            let batch = file.batch_with(&commands, &options).unwrap();
            for (doc, warning) in [
                (one.file(), &one.value().warnings),
                (batch.file(), &applied(&batch.value()[1]).warnings),
            ] {
                assert_eq!(warning.len(), 1);
                assert_eq!(warning[0].property_wire(), Some(key));
                assert!(
                    main_document_xml(doc).contains(tag),
                    "{tag} in {}",
                    main_document_xml(doc)
                );
                assert_eq!(
                    layout_value(doc, "/body/p[1]", "keepNext").as_deref(),
                    Some("true")
                );
            }
        }
    }
}

#[test]
fn frames_never_displace_paragraphs_near_the_history_limit() {
    let text = "A".repeat(50);
    let p = format!(
        r#"<w:p><w:pPr><w:keepNext/><w:framePr w:w="4320" w:h="720" w:x="120" w:y="60" w:hAnchor="margin" w:vAnchor="text" w:hSpace="180" w:vSpace="180" w:wrap="around"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", &p.repeat(1500))))
        .unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.property_wire() == Some("framePr"))
            .count(),
        1
    );
    let json = serde_json::to_string(&dump).unwrap();
    assert_eq!(json.matches("keepNext").count(), 1500);
    assert_eq!(json.matches(&text).count(), 1500);
    assert!(!json.contains("framePr."));
    let blank = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        let xml = main_document_xml(replay.file());
        assert_eq!(xml.matches(&text).count(), 1500);
        assert_eq!(xml.matches("<w:keepNext").count(), 1500);
        assert!(!xml.contains("<w:framePr"));
    }
}

#[test]
fn omitted_cell_frames_never_leave_empty_set_commands() {
    let row = r#"<w:tr><w:tc><w:p><w:pPr><w:framePr w:w="4320"/></w:pPr><w:r><w:t>Test</w:t></w:r></w:p></w:tc></w:tr>"#;
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>{}</w:tbl>"#,
        row.repeat(1500)
    );
    let input = XML.replace("<w:sectPr/>", &table);
    let without = input.replace(r#"<w:framePr w:w="4320"/>"#, "");
    let dump = |xml: &str| {
        litchi_ops::open_bytes(bytes_with_xml(xml))
            .unwrap()
            .dump()
            .unwrap()
    };
    let framed = dump(&input);
    assert!(
        framed
            .warnings()
            .iter()
            .any(|e| e.property_wire() == Some("framePr"))
    );
    assert_eq!(framed.items(), dump(&without).items());
}

#[test]
fn frame_lengths_convert_before_bounds_and_keep_twip_readback() {
    let add = items(
        r#"[{"command":"add","parent":"/body","type":"paragraph","props":{
        "text":"Frame","framePr.w":"3in","framePr.h":"72pt","framePr.x":"-1cm",
        "framePr.y":"2cm","framePr.hSpace":"9pt","framePr.vSpace":"25.4mm"
    }}]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let doc = open(false).batch(&add, mode).unwrap().into_file();
        let path = "/body/p[3]";
        for (key, value) in [
            ("w", 4320),
            ("h", 1440),
            ("x", -567),
            ("y", 1134),
            ("hSpace", 180),
            ("vSpace", 1440),
        ] {
            assert_eq!(
                layout_value(&doc, path, &format!("framePr.{key}")),
                Some(value.to_string())
            );
        }
        let same = doc
            .set(path, props! {Key::wire("FramePr.W")=>"216pt"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), doc.to_bytes().unwrap());
        let updated = doc
            .set(
                path,
                props! {Key::wire("framePr.w")=>"22in", Key::wire("keepNext")=>true},
            )
            .unwrap();
        assert_eq!(
            layout_value(&updated, path, "framePr.w").as_deref(),
            Some("31680")
        );
        assert_eq!(
            layout_value(&updated, path, "keepNext").as_deref(),
            Some("true")
        );
        for invalid in ["22.01in", "-2pt", "garbage"] {
            let err = doc
                .set(path, props! {Key::wire("framePr.w")=>invalid})
                .unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
        }
    }
}

#[test]
fn relative_frame_lengths_warn_and_apply_other_keys() {
    use litchi_ops::batch::{Options, Unsupported};
    for target in [
        r#""command":"set","path":"/body/p[1]""#,
        r#""command":"add","parent":"/body","type":"paragraph""#,
    ] {
        let json = format!(r#"[{{{target},"props":{{"FramePr.HSpace":"2em","keepNext":true}}}}]"#);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let commit = open(false).batch_with(items(&json), &opts).unwrap();
            let warnings = &applied(&commit.value()[0]).warnings;
            assert_eq!(warnings[0].code(), Code::UnsupportedProperty);
            assert_eq!(warnings[0].property_wire(), Some("FramePr.HSpace"));
            assert_eq!(commit.file().query("p[keepNext=true]").unwrap().count(), 1);
        }
    }
}

#[test]
fn dump_warns_once_when_replaying_a_drop_cap_will_supply_wrapping() {
    let xml = XML.replace(
        "<w:p>",
        r#"<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="3"/></w:pPr>"#,
    );
    let source = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let dump = source.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.property_wire() == Some("framePr.wrap") && w.message().contains("around"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let blank = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(
            replay
                .file()
                .query("p[framePr.wrap=around]")
                .unwrap()
                .count(),
            2
        );
        assert!(
            !replay
                .file()
                .dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.property_wire() == Some("framePr.wrap"))
        );
    }
}
