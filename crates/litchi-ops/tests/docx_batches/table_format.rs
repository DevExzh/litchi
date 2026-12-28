use super::{TABLE_PATH, XML, bytes_with_xml, items, layout_value, main_document_xml, open};
use litchi_ops::{BatchMode, Code, Key, props};

#[test]
fn formatted_table_add_replay_and_undo() {
    for eager in [false, true] {
        let file = open(eager);
        let commands = items(
            r#"[
            {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":2,
              "direction":"rtl","rowBandSize":2,"colBandSize":3,"padding":70,
              "tblLook.firstColumn":true,"bandCol":false,"firstRow":true,
              "align":"center","indent":30,"layout":"fixed","cellSpacing":60,
              "caption":"A & B","description":"Details","width":"71.2%"}},
            {"command":"add","parent":"/body/tbl[1]","type":"row","props":{
              "height.exact":"420dxa","header":true,"cantSplit":true}},
            {"command":"set","path":"/body/tbl[1]/tr[2]/tc[1]","props":{"width":"40%"}}
        ]"#,
        );
        let batch = file.batch(&commands, BatchMode::Atomic).unwrap();
        let saved = litchi_ops::open_bytes(batch.file().to_bytes().unwrap()).unwrap();
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(&saved)
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let dump = serde_json::to_string(&saved.dump().unwrap()).unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(items(&dump), BatchMode::Atomic)
            .unwrap()
            .into_file();
        for read in [&saved, &replay] {
            for (key, expected) in [
                ("direction", "rtl"),
                ("rowBandSize", "2"),
                ("colBandSize", "3"),
                ("tblLook", "04A0"),
                ("align", "center"),
                ("indent", "30"),
                ("layout", "fixed"),
                ("cellSpacing", "60"),
                ("caption", "A & B"),
                ("description", "Details"),
                ("width", "71.2%"),
                ("padding.left", "70"),
                ("padding.bottom", "70"),
                ("padding.top", "70"),
                ("padding.right", "70"),
            ] {
                assert_eq!(
                    layout_value(read, TABLE_PATH, key).as_deref(),
                    Some(expected),
                    "{key}"
                );
            }
            let row = "/body/tbl[1]/tr[2]";
            for (key, expected) in [
                ("height", "420dxa"),
                ("height.rule", "exact"),
                ("header", "true"),
                ("cantSplit", "true"),
            ] {
                assert_eq!(
                    layout_value(read, row, key).as_deref(),
                    Some(expected),
                    "{key}"
                );
            }
            assert_eq!(
                layout_value(read, "/body/tbl[1]/tr[2]/tc[1]", "width").as_deref(),
                Some("40%")
            );
            let same = read
                .set(row, props! {Key::wire("height")=>"420dxa"})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), read.to_bytes().unwrap());
        }
    }
}

#[test]
fn reconcile_look_without_changing_revision_or_other_table() {
    let table = r#"<w:tbl><w:tblPr><w:tblLook w:val="8420" w:firstRow="0" w:noVBand="0"/><w:tblPrChange w:id="3" w:author="A"><w:tblPr><w:tblLook w:val="0000"/></w:tblPr></w:tblPrChange></w:tblPr><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let file = litchi_ops::open_bytes(bytes_with_xml(
        &XML.replace("<w:sectPr/>", &table.repeat(2)),
    ))
    .unwrap();
    let fixed = file
        .set(TABLE_PATH, props! {Key::wire("tblLook")=>"8420"})
        .unwrap();
    let xml = main_document_xml(&fixed);
    assert!(
        xml.contains(r#"w:firstRow="1""#) && xml.contains(r#"w:noVBand="1""#),
        "{xml}"
    );
    assert_eq!(xml.matches(table).count(), 1);
    assert_eq!(xml.matches(r#"<w:tblLook w:val="0000"/>"#).count(), 2);
    let same = fixed
        .set(TABLE_PATH, props! {Key::wire("tblLook")=>"8420"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), fixed.to_bytes().unwrap());
    let changed = same
        .set(
            TABLE_PATH,
            props! {Key::wire("tblLook.bandCol")=>true,Key::wire("lastColumn")=>true},
        )
        .unwrap();
    assert_eq!(
        layout_value(&changed, TABLE_PATH, "tblLook").as_deref(),
        Some("8120")
    );
}

#[test]
fn reject_overlapping_properties_in_both_orders() {
    let file = open(false).batch(items(r#"[{"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":2,"width":"auto"}}]"#),BatchMode::Atomic).unwrap().into_file();
    for (path, a, b) in [
        (TABLE_PATH, ("tblLook", "0000"), ("firstRow", "true")),
        (TABLE_PATH, ("firstColumn", "true"), ("firstCol", "true")),
        (TABLE_PATH, ("padding", "1"), ("padding.left", "1")),
        (TABLE_PATH, ("direction", "rtl"), ("direction", "rtl")),
        (
            "/body/tbl[1]/tr[1]/tc[1]",
            ("width", "400"),
            ("colspan", "2"),
        ),
    ] {
        for [x, y] in [[a, b], [b, a]] {
            let result = file.set(path, props! {Key::wire(x.0)=>x.1,Key::wire(y.0)=>y.1});
            let error = result.unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{x:?} {y:?}");
            assert_eq!(error.property_wire(), Some(y.0));
        }
    }
}

#[test]
fn omitted_columns_must_fit_the_grid_and_move_together() {
    let commands = items(
        r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":3}},
        {"command":"add","parent":"/body/tbl[1]","type":"row","props":{"gridBefore":1,"wBefore":"450dxa","wAfter":"nil","height":"25pt"}},
        {"command":"set","path":"/body/tbl[1]/tr[2]","props":{"gridBefore":0,"gridAfter":1,"cellSpacing":50,"cnfStyle":"101"}},
        {"command":"set","path":"/body/tbl[1]/tr[2]/tc[2]","props":{"width":"auto","cnfStyle":"01"}}
    ]"#,
    );
    let file = open(false)
        .batch(&commands, BatchMode::Atomic)
        .unwrap()
        .into_file();
    let row = "/body/tbl[1]/tr[2]";
    let cell = "/body/tbl[1]/tr[2]/tc[2]";
    assert!(file.get("/body/tbl[1]/tr[2]/tc[3]").is_err());
    assert!(file.set(row, props! {Key::wire("gridBefore")=>1}).is_err());
    for bad in ["01A", "1111111111111"] {
        assert!(file.set(cell, props! {Key::wire("cnfStyle")=>bad}).is_err());
    }
    let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    for f in [&file, &replay] {
        for (key, expected) in [
            ("gridBefore", "0"),
            ("gridAfter", "1"),
            ("wAfter", "nil"),
            ("wBefore", "450dxa"),
            ("height", "500dxa"),
            ("cnfStyle", "101000000000"),
            ("cellSpacing", "50"),
        ] {
            assert_eq!(
                layout_value(f, row, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
        assert_eq!(
            layout_value(f, cell, "cnfStyle").as_deref(),
            Some("010000000000")
        );
        let same = f
            .set(
                cell,
                props! {Key::wire("cnfStyle")=>"010000000000",Key::wire("width")=>"auto"},
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), f.to_bytes().unwrap());
    }
}

#[test]
fn continuations_require_a_predecessor_and_replay_in_order() {
    let file = open(false).batch(
        items(r#"[{"command":"add","parent":"/body","type":"table","props":{"rows":2,"cols":2}}]"#),BatchMode::Atomic).unwrap().into_file();
    let start = "/body/tbl[1]/tr[1]/tc[1]";
    for (key, next) in [
        ("vmerge", "/body/tbl[1]/tr[2]/tc[1]"),
        ("hmerge", "/body/tbl[1]/tr[1]/tc[2]"),
    ] {
        let marker = |value: &'static str| props! {Key::wire(key)=>value};
        assert!(file.set(next, marker("continue")).is_err());
        let changed = file
            .set(start, marker("restart"))
            .unwrap()
            .set(next, marker("continue"))
            .unwrap();
        let width = layout_value(&changed, next, "width").unwrap();
        let unchanged = changed
            .set(next, props! {Key::wire("width")=>width})
            .unwrap();
        assert_eq!(unchanged.to_bytes().unwrap(), changed.to_bytes().unwrap());
        let same = changed.set(next, marker("continue")).unwrap();
        assert_eq!(same.to_bytes().unwrap(), changed.to_bytes().unwrap());
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(changed.dump().unwrap().items(), BatchMode::Atomic)
            .unwrap()
            .into_file();
        assert_eq!(
            layout_value(&replay, start, key).as_deref(),
            Some("restart")
        );
        assert_eq!(
            layout_value(&replay, next, key).as_deref(),
            Some("continue")
        );
    }
}

#[test]
fn nested_layout_does_not_change_the_containing_table() {
    let commands = items(
        r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]","type":"table","props":{"rows":1,"cols":1,"direction":"rtl","padding":15}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]/tc[1]","props":{"width":"nil","padding.left":75}}
    ]"#,
    );
    let file = open(false)
        .batch(&commands, BatchMode::Atomic)
        .unwrap()
        .into_file();
    let nested = "/body/tbl[1]/tr[1]/tc[1]/tbl[1]";
    assert_eq!(layout_value(&file, TABLE_PATH, "direction"), None);
    assert_eq!(
        layout_value(&file, nested, "direction").as_deref(),
        Some("rtl")
    );
    assert_eq!(
        layout_value(&file, &format!("{nested}/tr[1]/tc[1]"), "width").as_deref(),
        Some("nil")
    );
}

#[test]
fn story_tables_keep_separate_owners() {
    use litchi_ops::NewNode;
    let initial = open(false)
        .add(
            "/",
            NewNode::wire("header").prop(Key::wire("text"), "Header"),
        )
        .unwrap()
        .into_file();
    let note = initial
        .add(
            "/body/p[1]",
            NewNode::wire("footnote").prop(Key::wire("text"), "Note"),
        )
        .unwrap();
    let note_path = note.path.to_string();
    let file = note.into_file();
    let mut edited = file.clone();
    for parent in ["/header[1]", &note_path] {
        let result = edited
            .add(
                parent,
                NewNode::wire("table")
                    .prop(Key::wire("data"), "A,B")
                    .prop(Key::wire("padding"), 20),
            )
            .unwrap();
        let path = result.path.to_string();
        let edited_table = result
            .file
            .set(&path, props! {Key::wire("tblLook")=>"0420"})
            .unwrap();
        let edited_row = edited_table
            .set(&format!("{path}/tr[1]"), props! {Key::wire("header")=>true})
            .unwrap();
        edited = edited_row
            .set(
                &format!("{path}/tr[1]/tc[2]"),
                props! {Key::wire("width")=>"45%"},
            )
            .unwrap();
        let saved = litchi_ops::open_bytes(edited.to_bytes().unwrap()).unwrap();
        assert_eq!(
            layout_value(&saved, &path, "tblLook").as_deref(),
            Some("0420")
        );
        assert_eq!(
            layout_value(&saved, &format!("{path}/tr[1]/tc[2]"), "width").as_deref(),
            Some("45%")
        );
    }
    assert_eq!(main_document_xml(&edited), main_document_xml(&file));
}

#[test]
fn warning_mode_names_the_incompatible_setting_and_keeps_the_rest() {
    use litchi_ops::batch::{Options, Unsupported};
    let initial = open(false).batch(items(r#"[{"command":"add","parent":"/body","type":"table","props":{"rows":2,"cols":2}}]"#),BatchMode::Atomic).unwrap().into_file();
    for (path, bad, value, valid, keep) in [
        (TABLE_PATH, "tblLook.FirstRow", "true", "caption", "kept"),
        ("/body/tbl[1]/tr[1]", "GRIDbefore", "1", "cantSplit", "true"),
        (
            "/body/tbl[1]/tr[1]/tc[1]",
            "vMERGE",
            "continue",
            "nowrap",
            "true",
        ),
        (
            "/body/tbl[1]/tr[1]/tc[1]",
            "hMerge",
            "continue",
            "nowrap",
            "true",
        ),
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let mut batch = items(
                r#"[{"command":"set","path":"/body/p[1]","props":{"text":"first"}},{"command":"set","path":"/"}]"#,
            );
            batch[1].path = Some(path.into());
            let mut props = litchi_ops::Props::new().with(Key::wire(valid), keep);
            if path == TABLE_PATH {
                props.push(Key::wire("tblLook"), "0420");
            }
            props.push(Key::wire(bad), value);
            batch[1].props = Some(props);
            let single = initial.apply_with(&batch[1], &options).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some(bad));
            assert_eq!(
                layout_value(single.file(), path, valid).as_deref(),
                Some(keep)
            );
            let commit = initial.batch_with(&batch, &options).unwrap();
            let warnings = &super::applied(&commit.value()[1]).warnings;
            assert_eq!(warnings.len(), 1);
            assert_eq!(warnings[0].code(), Code::UnsupportedProperty);
            assert_eq!(warnings[0].property_wire(), Some(bad));
            assert_eq!(warnings[0].item(), Some(1));
            assert_eq!(
                layout_value(commit.file(), path, valid).as_deref(),
                Some(keep)
            );
        }
    }
}

#[test]
fn a_duplicate_region_does_not_hide_an_independent_dimension_or_merge() {
    use litchi_ops::batch::{Options, Unsupported};
    let duplicate = r#"<w:cnfStyle w:val="000000000000"/><w:cnfStyle w:val="000000000000"/>"#;
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:trPr>{duplicate}</w:trPr><w:tc><w:tcPr>{duplicate}</w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", &table))).unwrap();
    let commands = items(
        r#"[
        {"command":"set","path":"/body/tbl[1]/tr[1]","props":{"cellSpacing":50,"CnFStyle":"10"}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]","props":{"CnFStyle":"10","vmerge":"restart"}}
    ]"#,
    );
    let result = file
        .batch_with(&commands, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    for (i, item) in result.value().iter().enumerate() {
        let applied = super::applied(item);
        assert_eq!(applied.warnings.len(), 1);
        assert_eq!(applied.warnings[0].property_wire(), Some("CnFStyle"));
        assert_eq!(applied.warnings[0].item(), Some(i));
        assert!(applied.changed);
    }
    assert_eq!(
        main_document_xml(result.file()).matches(duplicate).count(),
        2
    );
}

#[test]
fn table_wire_values_and_clears_round_trip() {
    let cmds = items(
        r#"[
        {"command":"add","parent":"/body","type":"table","props":{"data":"A,B;C,D","direction":true,"padding":"5pt","tblLook":"0x04A0"}},
        {"command":"set","path":"/body/tbl[1]/tr[1]","props":{"cnfStyle":"01","cellSpacing":"2pt","gridBefore":"0","wBefore":"auto","wAfter":"20dxa","gridAfter":"0"}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]","props":{"vmerge":"restart","cnfStyle":"1"}},
        {"command":"set","path":"/body/tbl[1]/tr[2]/tc[1]","props":{"vmerge":true}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"hmerge":"restart"}}
    ]"#,
    );
    let row = "/body/tbl[1]/tr[1]";
    let start = "/body/tbl[1]/tr[1]/tc[1]";
    let next = "/body/tbl[1]/tr[2]/tc[1]";
    let clear = items(
        r#"[
        {"command":"set","path":"/body/tbl[1]","props":{"direction":"false","tblLook":""}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"hmerge":""}},
        {"command":"set","path":"/body/tbl[1]/tr[2]/tc[1]","props":{"vmerge":"none"}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]","props":{"vmerge":"clear","cnfStyle":"","width":""}},
        {"command":"set","path":"/body/tbl[1]/tr[1]","props":{"cnfStyle":"","cellSpacing":"","gridBefore":"","wBefore":"","gridAfter":"","wAfter":""}}
    ]"#,
    );
    for eager in [false, true] {
        let saved = open(eager)
            .batch(&cmds, BatchMode::Atomic)
            .unwrap()
            .into_file();
        for (path, key, want) in [
            (TABLE_PATH, "direction", "rtl"),
            (TABLE_PATH, "padding.top", "100"),
            (TABLE_PATH, "tblLook", "04A0"),
            (row, "cellSpacing", "40"),
            (next, "vmerge", "continue"),
        ] {
            assert_eq!(layout_value(&saved, path, key).as_deref(), Some(want));
        }
        let commit = saved.batch(&clear, BatchMode::Atomic).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
        for (path, key) in [
            (TABLE_PATH, "tblLook"),
            (TABLE_PATH, "direction"),
            (row, "cellSpacing"),
            (row, "gridBefore"),
            (row, "wBefore"),
            (row, "wAfter"),
            (row, "gridAfter"),
            (row, "cnfStyle"),
            (start, "width"),
            (start, "cnfStyle"),
            (start, "vmerge"),
            (next, "vmerge"),
            (super::CELL_PATH, "hmerge"),
        ] {
            assert_eq!(layout_value(&reopened, path, key), None, "{path} {key}");
        }
        assert_eq!(
            reopened
                .batch(&clear, BatchMode::Atomic)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            bytes
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved.to_bytes().unwrap()
        );
    }
}

#[test]
fn existing_table_properties_keep_last_assignment() {
    let cmds = items(
        r#"[
        {"command":"add","parent":"/body","type":"table","props":{"data":"X,Y"}},
        {"command":"set","path":"/body/tbl[1]","props":{"ALIGN":"right","align":"center","padding.left":2,"padding.left":10}},
        {"command":"set","path":"/body/tbl[1]/tr[1]","props":{"height.exact":"1cm","height":"1cm","Header":false,"header":true}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"fill":"FF0000","Fill":"00FF00"}}
    ]"#,
    );
    let file = open(false)
        .batch(&cmds, BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert_eq!(
        layout_value(&file, TABLE_PATH, "align").as_deref(),
        Some("center")
    );
    assert_eq!(
        layout_value(&file, TABLE_PATH, "padding.left").as_deref(),
        Some("10")
    );
    assert_eq!(
        layout_value(&file, "/body/tbl[1]/tr[1]", "height.rule"),
        None
    );
    assert_eq!(
        layout_value(&file, "/body/tbl[1]/tr[1]", "header").as_deref(),
        Some("true")
    );
    assert!(main_document_xml(&file).contains(r#"w:fill="00FF00""#));
}

#[test]
fn batch_formats_story_paragraphs_tables_rows_and_cell_text() {
    let commands = items(
        r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"Header"}},
        {"command":"add","parent":"/","type":"footer","props":{"text":"Footer"}},
        {"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"Note"}}
    ]"#,
    );
    let initial = open(false)
        .batch(&commands, BatchMode::Atomic)
        .unwrap()
        .into_file();
    let mut file = initial.clone();
    for parent in ["/header[1]", "/footer[1]", "/footnote[1]"] {
        let wire = format!(
            r#"[
            {{"command":"add","parent":"{parent}","type":"table","props":{{"data":"A,B"}}}},
            {{"command":"set","path":"{parent}/p[1]","props":{{"align":"right"}}}},
            {{"command":"set","path":"{parent}/tbl[1]","props":{{"align":"center","border.top":"single"}}}},
            {{"command":"set","path":"{parent}/tbl[1]/tr[1]","props":{{"header":true,"cnfStyle":"1"}}}},
            {{"command":"set","path":"{parent}/tbl[1]/tr[1]/tc[1]","props":{{"text":"hello","bold":true,"align":"center","valign":"bottom","fitText":true}}}}
        ]"#
        );
        let commit = file.batch(items(&wire), BatchMode::Atomic).unwrap();
        let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        for (suffix, key, want) in [
            ("/p[1]", "align", "right"),
            ("/tbl[1]", "align", "center"),
            ("/tbl[1]/tr[1]", "header", "true"),
            ("/tbl[1]/tr[1]/tc[1]", "valign", "bottom"),
            ("/tbl[1]/tr[1]/tc[1]/p[1]", "align", "center"),
            ("/tbl[1]/tr[1]/tc[1]/p[1]/r[1]", "bold", "true"),
        ] {
            assert_eq!(
                layout_value(&reopened, &format!("{parent}{suffix}"), key).as_deref(),
                Some(want),
                "{parent}{suffix}"
            );
        }
        assert_eq!(
            reopened
                .get(&format!("{parent}/tbl[1]/tr[1]/tc[1]"))
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("hello")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        file = reopened;
    }
    assert_eq!(main_document_xml(&file), main_document_xml(&initial));
}

#[test]
fn tracked_cell_alignment_replays_only_as_history() {
    let history = r#"<w:tcPr><w:tcPrChange w:id="1" w:author="A"><w:tcPr><w:vAlign w:val="top"/></w:tcPr></w:tcPrChange></w:tcPr>"#;
    for mode in [super::SourceMode::Auto, super::SourceMode::Eager] {
        let file = super::layout_file(mode, history);
        let dump = file.dump().unwrap();
        assert!(dump.warnings().is_empty());
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            layout_value(replay.file(), super::CELL_PATH, "valign"),
            None
        );
        let xml = main_document_xml(replay.file());
        let (_, old) = xml.split_once("<w:tcPrChange ").unwrap();
        assert!(
            old.split_once("</w:tcPrChange>")
                .unwrap()
                .0
                .contains(r#"<w:vAlign w:val="top""#)
        );
    }
}

#[test]
fn warnings_count_only_direct_omissions_per_table() {
    let row = r#"<w:tr><w:trPr><w:gridBefore w:val="2"/></w:trPr><w:tc><w:p/></w:tc></w:tr>"#;
    let table = format!("<w:tbl><w:tblPr/><w:tblGrid/>{}</w:tbl>", row.repeat(5));
    let other = r#"<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:trPr><w:jc w:val="center"/></w:trPr><w:tc><w:tcPr><w:tcPrChange w:id="1" w:author="A"><w:tcPr><w:vMerge/></w:tcPr></w:tcPrChange></w:tcPr><w:p><w:r><w:t>vMerge hMerge</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let direct = r#"<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:trPr><w:jc w:val="center"/></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let file = litchi_ops::open_bytes(bytes_with_xml(
        &XML.replace("<w:sectPr/>", &format!("{table}{table}{direct}{other}")),
    ))
    .unwrap();
    let dump = file.dump().unwrap();
    let messages = dump
        .warnings()
        .iter()
        .map(|w| w.message())
        .collect::<Vec<_>>();
    assert!(
        !messages.iter().any(|m| m.contains("merge markers")),
        "{messages:?}"
    );
    assert_eq!(
        messages.iter().filter(|m| m.contains("5 rows")).count(),
        2,
        "{messages:?}"
    );
    assert!(
        messages
            .iter()
            .any(|m| m.contains("tbl[3]") && m.contains("1 row")),
        "{messages:?}"
    );
    assert_eq!(messages.len(), 3, "{messages:?}");
    let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let xml = main_document_xml(replay.file());
    let fourth = xml
        .rsplit_once("</w:tbl>")
        .unwrap()
        .0
        .rsplit_once("</w:tbl>")
        .unwrap()
        .1;
    assert!(fourth.contains(r#"<w:jc w:val="center""#));
    assert!(fourth.contains("tcPrChange"));
}

#[test]
fn dense_tables_omit_extra_edits_before_collecting_rows_and_merges() {
    let row = r#"<w:tr><w:trPr><w:trHeight w:val="400"/></w:trPr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p/></w:tc></w:tr>"#;
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>{}</w:tbl>"#,
        row.repeat(1500)
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", &table))).unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .all(|i| i.path.as_deref().is_none_or(|p| !p.contains("/tr[")))
    );
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|e| e.message().contains("3001 table, row or cell edits"))
            .count(),
        1
    );
}

#[test]
fn setting_a_reported_percentage_indent_keeps_its_original_bytes() {
    let table = r#"<w:tbl><w:tblPr><w:tblInd w:type="pct" w:w="5678"/></w:tblPr><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let file = litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", table))).unwrap();
    let value = layout_value(&file, TABLE_PATH, "indent").unwrap();
    assert_eq!(value, "113.56%");
    let commit = file
        .set(TABLE_PATH, props! {Key::wire("indent")=>value})
        .unwrap();
    assert_eq!(commit.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn strict_table_borders_use_leading_and_trailing_edges() {
    let table = "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
    let xml = XML.replace("<w:sectPr/>", table).replace(
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let saved = file
        .set(
            TABLE_PATH,
            props! {Key::wire("border.all")=>"single;4;FF0000"},
        )
        .unwrap();
    let result = main_document_xml(&saved);
    assert!(
        result.contains("<w:start ") && result.contains("<w:end "),
        "{result}"
    );
    assert!(!result.contains("<w:left ") && !result.contains("<w:right "));
}

#[test]
fn wide_columns_alone_can_push_a_table_over_the_replay_history_limit() {
    let cell = r#"<w:tc><w:tcPr><w:tcW w:w="12345" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>"#;
    let row = format!("<w:tr>{cell}{cell}</w:tr>");
    let grid = r#"<w:gridCol w:w="12345"/>"#;
    for (n, settings) in [
        (567, ""),
        (
            568,
            r#"<w:bidiVisual/><w:jc w:val="center"/><w:tblLook w:val="04A0"/>"#,
        ),
        (569, ""),
    ] {
        let table = format!(
            "<w:tbl><w:tblPr>{settings}</w:tblPr><w:tblGrid>{grid}{grid}</w:tblGrid>{}</w:tbl>",
            row.repeat(n)
        );
        let file =
            litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", &table))).unwrap();
        let dump = file.dump().unwrap();
        let items = dump.items();
        let add = items
            .iter()
            .find(|i| i.kind.as_deref() == Some("table"))
            .unwrap()
            .props
            .as_ref()
            .unwrap();
        for key in ["colWidths", "tblLook", "direction"] {
            assert!(add.get(Key::wire(key)).is_none());
        }
        if !settings.is_empty() {
            assert_eq!(
                add.get(Key::wire("align")).and_then(|v| v.as_text()),
                Some("center")
            );
        }
        assert_eq!(
            items
                .iter()
                .filter(|i| i
                    .props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("valign")).is_some()))
                .count(),
            n * 2
        );
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|e| e.message().contains("replay history"))
                .count(),
            1
        );
    }
}

#[test]
fn clearing_an_absent_merge_in_a_spanned_table_preserves_all_bytes() {
    let table = r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let file = litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", table))).unwrap();
    let before = file.to_bytes().unwrap();
    for row in [1, 2] {
        let path = format!("{TABLE_PATH}/tr[{row}]/tc[1]");
        let cleared = file
            .set(path.as_str(), props! {Key::wire("vmerge")=>"none"})
            .unwrap();
        assert_eq!(cleared.to_bytes().unwrap(), before);
    }
}

#[test]
fn shading_never_displaces_the_layout_of_any_table() {
    let shade = r#"<w:shd w:val="clear" w:fill="DDEEFF" w:color="auto"/>"#;
    for (rows, cols, copies) in [(50, 6, 1), (5, 5, 20), (40, 5, 1)] {
        let grid = r#"<w:gridCol w:w="1500"/>"#.repeat(cols);
        let mut table = format!(
            r#"<w:tbl><w:tblPr><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>"#
        );
        for r in 0..rows {
            table.push_str("<w:tr>");
            for c in 0..cols {
                let merge = match (r, c) {
                    (1, 0) => r#"<w:vMerge w:val="restart"/>"#,
                    (2, 0) => "<w:vMerge/>",
                    _ => "",
                };
                table.push_str(&format!(r#"<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/>{merge}{shade}</w:tcPr><w:p><w:r><w:t>v</w:t></w:r></w:p></w:tc>"#));
            }
            table.push_str("</w:tr>");
        }
        table.push_str("</w:tbl><w:p/>");
        let source = XML.replace("<w:sectPr/>", &table.repeat(copies));
        let dump = |xml: &str| {
            litchi_ops::open_bytes(bytes_with_xml(xml))
                .unwrap()
                .dump()
                .unwrap()
        };
        let reference = dump(&source.replace(shade, ""));
        let shaded = dump(&source);
        let mut actual = serde_json::to_value(&shaded).unwrap();
        let mut colors = 0;
        actual.as_array_mut().unwrap().retain_mut(|item| {
            if let Some(props) = item.get_mut("props").and_then(|p| p.as_object_mut())
                && props.remove("shd").is_some()
            {
                colors += 1;
                return !props.is_empty();
            }
            true
        });
        assert!(
            actual == serde_json::to_value(&reference).unwrap(),
            "{copies} tables of {rows} x {cols} lost required edits"
        );
        assert_eq!(colors % (rows * cols), 0);
        if rows == 40 {
            assert_eq!(colors, rows * cols);
        }
        if colors < rows * cols * copies {
            assert!(
                shaded
                    .warnings()
                    .iter()
                    .any(|w| w.message().contains("shading"))
            );
        }
    }
}
