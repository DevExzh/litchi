use super::*;
use litchi_ops::{BatchMode, batch};

#[test]
fn external_workbooks_need_their_cache_but_local_references_stay_formulas() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1">
        <c r="A1" t="str"><f>[1]Sheet1!A1</f><v>Andy</v></c>
        <c r="B1"><f>'[book.xlsx]Sheet 2'!A2</f><v>42</v></c>
        <c r="C1"><f>IF(A1="[1]Sheet!A1",1,0)</f><v>0</v></c>
        <c r="D1"><f>SUM(Table1[Amount])+Sheet1!B1</f></c>
        </row></sheetData></worksheet>"#
    );
    let file = open_bytes_owner(package_with(false, &xml), false);
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let sheet = String::from_utf8(member(
        &replay.file().to_bytes().unwrap(),
        "xl/worksheets/sheet1.xml",
    ))
    .unwrap();
    assert!(
        sheet.contains("Andy") && sheet.contains("<v>42</v>"),
        "{sheet}"
    );
    assert!(sheet.contains("[1]Sheet!A1") && sheet.contains("Table1[Amount]"));
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("external"))
            .count(),
        1
    );
}

#[test]
fn cells_replay_past_the_default_command_limit() {
    let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    for i in 1..=10001 {
        let level = 1 + (i - 1) / 100 % 2;
        xml.push_str(&format!(
            r#"<row r="{i}" outlineLevel="{level}"><c r="A{i}"><v>{i}</v></c></row>"#
        ));
    }
    xml.push_str("</sheetData></worksheet>");
    let file = open_bytes_owner(package_with(false, &xml), false);
    let dump = file.dump().unwrap();
    let items = serde_json::to_vec(&dump).unwrap();
    let commands = batch::from_bytes(&items, &Default::default()).unwrap();
    assert_eq!(
        commands
            .iter()
            .filter(|c| c.kind.as_deref() == Some("cells"))
            .count(),
        1
    );
    assert!(
        commands
            .iter()
            .any(|c| c.path.as_deref() == Some("/sheet[1]/1:100"))
    );
    let blank = create(FileFormat::Xlsx).unwrap();
    let replay = blank.batch(&commands, BatchMode::Atomic).unwrap();
    let sheet = String::from_utf8(member(
        &replay.file().to_bytes().unwrap(),
        "xl/worksheets/sheet1.xml",
    ))
    .unwrap();
    assert!(sheet.contains("<v>10001</v>"));
}

#[test]
fn block_limits_warnings_and_undo_are_per_item() {
    use litchi_ops::{BatchItem, EditOptions, Props, transaction::SemanticLimits};
    let blank = create(FileFormat::Xlsx).unwrap();
    let make = |pairs: Vec<(&'static str, &'static str)>| {
        let mut item = BatchItem::new("import");
        item.path = Some("/sheet[1]".into());
        item.kind = Some("cells".into());
        item.props = Some(Props::from_wire(pairs));
        item
    };
    let a = make(vec![
        ("A1.value", "first"),
        ("A1.font.bold", "true"),
        ("B1.formula", "LEN(A1)"),
    ]);
    let b = make(vec![("A1.value", "second"), ("A1.font.bold", "false")]);
    let before = blank.apply(&a).unwrap().into_file();
    assert_eq!(
        before.apply(&a).unwrap().file().to_bytes().unwrap(),
        before.to_bytes().unwrap()
    );
    let commit = before.batch([&b, &a], BatchMode::Atomic).unwrap();
    assert_eq!(
        commit
            .file()
            .get("/Sheet1/A1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "first"
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before.to_bytes().unwrap()
    );
    for bad in [
        make(vec![("A1.value", "x"), ("A1.VALUE", "y")]),
        make(vec![("A1.value", "x"), ("A1.formula", "1")]),
        make(vec![("A1.value", "x"), ("B1.font.size", "garbage")]),
        make(vec![("A1.value", "x"), ("A0.value", "y")]),
    ] {
        let err = blank.batch([&a, &bad], BatchMode::Atomic).unwrap_err();
        assert_eq!(err.item(), Some(1));
    }
    let small = SemanticLimits::builder()
        .max_expanded_targets(1)
        .unwrap()
        .build()
        .unwrap();
    let err = blank
        .batch_with_options(
            [&a],
            BatchMode::Atomic,
            EditOptions::new().semantic_limits(small),
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::LimitExceeded);
    for pairs in [
        vec![("A1.value", "x"), ("B1.UnknownKey", "y")],
        vec![("B1.UnknownKey", "y"), ("A1.value", "x")],
    ] {
        let item = make(pairs);
        let options = batch::Options::default().unsupported(batch::Unsupported::Warn);
        let single = blank.apply_with(&item, &options).unwrap();
        assert_eq!(
            single.value().warnings[0].property_wire(),
            Some("B1.UnknownKey")
        );
        assert!(single.value().changed);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = blank.batch_with([&item], &options.mode(mode)).unwrap();
            let batch::ItemResult::Applied(result) = &commit.value()[0] else {
                panic!("expected a partial import")
            };
            assert_eq!(result.warnings[0].property_wire(), Some("B1.UnknownKey"));
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                single.file().to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn shared_ranges_keep_every_rule_and_their_priority_gaps() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData/>
      <conditionalFormatting sqref="A3:A6 C3:C6">
        <cfRule type="expression" priority="7"><formula>ISODD(A3)</formula></cfRule>
        <cfRule type="cellIs" priority="2" operator="greaterThan" stopIfTrue="1"><formula>4</formula></cfRule>
      </conditionalFormatting>
    </worksheet>"#
    );
    for eager in [false, true] {
        let source = open_bytes_owner(package_with(false, &xml), eager);
        let dump = source.dump().unwrap();
        let blank = create(FileFormat::Xlsx).unwrap();
        let commit = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let sheet = String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
        assert_eq!(sheet.matches("A3:A6 C3:C6").count(), 2, "{sheet}");
        assert!(
            sheet.contains(r#"priority="7""#)
                && sheet.contains(r#"priority="2""#)
                && sheet.contains("stopIfTrue")
                && sheet.contains("ISODD(A3)"),
            "{sheet}"
        );
        assert_eq!(
            open_bytes_owner(bytes, eager).dump().unwrap().items(),
            dump.items()
        );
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
fn hidden_local_and_builtin_names_precede_cross_sheet_validation() {
    use litchi_ops::{Key, NewNode};
    let blank = create(FileFormat::Xlsx).unwrap();
    let source = blank
        .add(
            "/",
            NewNode::wire("sheet").prop(Key::wire("name"), "List Data"),
        )
        .unwrap()
        .file;
    let source = source
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "OptionsList")
                .prop(Key::wire("ref"), "'List Data'!$A$1:$A$2")
                .prop(Key::wire("scope"), "Sheet1")
                .prop(Key::wire("hidden"), true)
                .prop(Key::wire("comment"), "Options"),
        )
        .unwrap()
        .file;
    let source = source
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "_xlnm.Criteria")
                .prop(Key::wire("ref"), "Sheet1!$A$1:$C$1"),
        )
        .unwrap()
        .file;
    let source = source
        .add(
            "/Sheet1",
            NewNode::wire("dataValidation")
                .prop(Key::wire("ref"), "A2:A4 C2:C4")
                .prop(Key::wire("type"), "list")
                .prop(Key::wire("formula1"), "='List Data'!$A$1:$A$2")
                .prop(Key::wire("promptTitle"), "Choose")
                .prop(Key::wire("prompt"), "Pick one")
                .prop(Key::wire("errorTitle"), "Invalid")
                .prop(Key::wire("error"), "Not a choice"),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = open_bytes_owner(source.to_bytes().unwrap(), eager);
        let dump = file.dump().unwrap();
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let bytes = replay.file().to_bytes().unwrap();
        let book = String::from_utf8(member(&bytes, "xl/workbook.xml")).unwrap();
        assert!(
            book.contains("OptionsList")
                && book.contains("_xlnm.Criteria")
                && book.contains("hidden=")
                && book.contains("localSheetId=")
                && book.contains("comment="),
            "{book}"
        );
        let xml = String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
        for needle in [
            "A2:A4 C2:C4",
            "List Data",
            "$A$1:$A$2",
            "Choose",
            "Pick one",
            "Invalid",
            "Not a choice",
        ] {
            assert!(xml.contains(needle), "{needle} {xml}");
        }
        assert_eq!(dump.items(), replay.file().dump().unwrap().items());
    }
}

#[test]
fn arrays_keep_cached_results_and_their_neighbours() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData>
        <row r="1"><c r="A1"><f t="array" ref="A1:A2">_xlfn.SEQUENCE(2)</f><v>1</v></c>
        <c r="B1" t="e"><f>[1]Sheet1!A1</f><v>#REF!</v></c>
        <c r="C1" t="b"><f>[1]Sheet1!A2</f><v>1</v></c>
        <c r="D1" t="d"><f>[1]Sheet1!A3</f><v>2020-05-12</v></c></row>
        <row r="2"><c r="A2"><v>2</v></c><c r="B2"><f>SUM(A1:A2)</f><v>3</v></c></row>
    </sheetData></worksheet>"#
    );
    let source = open_bytes_owner(package_with(false, &xml), false);
    let dump = source.dump().unwrap();
    let replay = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let xml = String::from_utf8(member(
        &replay.file().to_bytes().unwrap(),
        "xl/worksheets/sheet1.xml",
    ))
    .unwrap();
    for text in [
        "<v>1</v>",
        "<v>2</v>",
        "SUM(A1:A2)",
        r#"t="e""#,
        "#REF!",
        r#"t="b""#,
        r#"t="d""#,
        "2020-05-12",
    ] {
        assert!(xml.contains(text), "{text} {xml}");
    }
    assert!(!xml.contains("SEQUENCE"));
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("array"))
    );
}

#[test]
fn empty_text_caches_are_distinct_from_missing_caches() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1">
      <c r="A1" t="str"><f t="array" ref="A1">IF(TRUE,"","x")</f><v/></c>
      <c r="B1" t="str"><f>[1]Sheet1!A1</f><v></v></c>
      <c r="C1" t="str"><f t="array" ref="C1">IF(TRUE,"","x")</f></c>
      <c r="D1"><f>ISBLANK(A1)</f></c>
    </row></sheetData></worksheet>"#
    );
    for eager in [false, true] {
        let file = open_bytes_owner(package_with(false, &xml), eager);
        let dump = file.dump().unwrap();
        let blank = create(FileFormat::Xlsx).unwrap();
        let commit = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let sheet = String::from_utf8(member(
            &commit.file().to_bytes().unwrap(),
            "xl/worksheets/sheet1.xml",
        ))
        .unwrap();
        assert_eq!(sheet.matches("inlineStr").count(), 2, "{sheet}");
        assert!(!sheet.contains("C1"));
        assert_eq!(commit.file().dump().unwrap().items(), dump.items());
        assert!(sheet.contains("ISBLANK(A1)"));
    }
}

#[test]
fn block_target_warnings_preserve_the_qualified_key_and_valid_neighbours() {
    use litchi_ops::{BatchItem, Props};
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="3"><c r="A3"><f t="array" ref="A3:A4">ROW(A3:A4)</f><v>3</v></c><c r="B3"><f>2*A1</f><v>2</v></c><c r="C3" t="str"><v>word</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells></worksheet>"#
    );
    let file = open_bytes_owner(package_with(false, &xml), false);
    for (key, value) in [
        ("A2.FiLlBg", "#FF0000"),
        ("A2.BoRdEr.Left.CoLoR", "#FF0000"),
        ("B1.VaLuE", "1"),
        ("A3.VaLuE", "2"),
        ("B3.TyPe", "string"),
        ("C3.tYPE", "number"),
    ] {
        for mut pairs in [
            vec![(key, value), ("C2.value", "GOOD")],
            vec![("C2.value", "GOOD"), (key, value)],
        ] {
            let mut item = BatchItem::new("import");
            item.path = Some("/sheet[1]".into());
            item.kind = Some("cells".into());
            item.props = Some(Props::from_wire(pairs.clone()));
            let options = batch::Options::default().unsupported(batch::Unsupported::Warn);
            let single = file.apply_with(&item, &options).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some(key));
            assert_eq!(
                single
                    .file()
                    .get("/Data/C2")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .unwrap(),
                "GOOD"
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file.batch_with([&item], &options.mode(mode)).unwrap();
                let batch::ItemResult::Applied(applied) = &result.value()[0] else {
                    panic!("expected a partial import")
                };
                assert_eq!(applied.warnings[0].property_wire(), Some(key));
                assert_eq!(
                    result.file().to_bytes().unwrap(),
                    single.file().to_bytes().unwrap()
                );
            }
            pairs.push(("D1.font.size", "garbage"));
            item.props = Some(Props::from_wire(pairs));
            let err = file.apply_with(&item, &options).unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
            assert_eq!(err.property_wire(), Some("D1.font.size"));
        }
    }
    for (bad, code) in [
        (("B3.type", "garbage"), Code::InvalidValue),
        (("B3.formula", "A1"), Code::InvalidArgument),
    ] {
        let mut props = vec![bad, ("C2.value", "GOOD")];
        if code == Code::InvalidArgument {
            props.push(("B3.type", "string"));
        }
        for _ in 0..2 {
            let mut item = BatchItem::new("import");
            item.path = Some("/sheet[1]".into());
            item.kind = Some("cells".into());
            item.props = Some(Props::from_wire(props.clone()));
            let options = batch::Options::default().unsupported(batch::Unsupported::Warn);
            assert_eq!(file.apply_with(&item, &options).unwrap_err().code(), code);
            props.reverse();
        }
    }
}

#[test]
fn omitted_drawings_warn_once_for_each_kind() {
    let bytes = include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsx"
    );
    let file = open_bytes_owner(bytes.to_vec(), false);
    let dump = file.dump().unwrap();
    for what in ["pictures", "shapes"] {
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains(what))
                .count(),
            1,
            "{:?}",
            dump.warnings()
        );
    }
}

#[test]
fn differential_appearance_loss_is_reported_once_per_sheet() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData/>
    <conditionalFormatting sqref="A1:A4">
    <cfRule type="expression" priority="1" dxfId="0"><formula>A1=1</formula></cfRule>
    <cfRule type="expression" priority="2" dxfId="0"><formula>A1=2</formula></cfRule>
    </conditionalFormatting></worksheet>"#
    );
    for (style, warnings) in [
        (r#"<font><b/><color theme="4" tint="0.3"/></font>"#, 1),
        (r#"<font><b/><color rgb="FF448822" tint="0.3"/></font>"#, 1),
        (
            r#"<fill><patternFill patternType="darkGrid"><fgColor rgb="FF448822"/><bgColor rgb="FF442288"/></patternFill></fill>"#,
            1,
        ),
        (
            r#"<font><b/></font><fill><patternFill><bgColor indexed="22"/></patternFill></fill>"#,
            1,
        ),
        (
            r#"<font><b/></font><fill><patternFill><bgColor rgb="FF22FF22"/></patternFill></fill>"#,
            0,
        ),
    ] {
        let dxfs = format!(r#"<dxfs count="1"><dxf>{style}</dxf></dxfs>"#);
        let source = open_bytes_owner(package_with_parts(false, &xml, "", &dxfs), false);
        let dump = source.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("conditional formatting"))
                .count(),
            warnings,
            "{style}"
        );
    }
}

#[test]
fn print_name_aliases_do_not_depend_on_declaration_order() {
    let sheet = format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#);
    for (name, area) in [("Print_Area", "$A$1:$D$5"), ("Print_Titles", "$1:$2")] {
        let alias =
            format!(r#"<definedName name="MyArea" localSheetId="0">_xlnm.{name}</definedName>"#);
        let print = format!(
            r#"<definedName name="_xlnm.{name}" localSheetId="0">Data!{area}</definedName>"#
        );
        for pair in [format!("{alias}{print}"), format!("{print}{alias}")] {
            let names = format!("<definedNames>{pair}</definedNames>");
            let file = open_bytes_owner(package_with_parts(false, &sheet, &names, ""), false);
            let dump = file.dump().unwrap();
            assert_eq!(
                dump.items()
                    .iter()
                    .filter(|i| i.kind.as_deref() == Some("namedrange"))
                    .count(),
                1,
                "{pair}"
            );
            let blank = create(FileFormat::Xlsx).unwrap();
            let commit = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
            let xml = String::from_utf8(member(
                &commit.file().to_bytes().unwrap(),
                "xl/workbook.xml",
            ))
            .unwrap();
            assert!(xml.contains("MyArea") && xml.contains(area), "{xml}");
            assert_eq!(xml.matches("<definedName ").count(), 2);
        }
    }
}

#[test]
fn grouped_rule_priorities_do_not_take_a_snapshot_per_gap() {
    let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    let text = "x".repeat(30_000);
    for i in 1..=174 {
        xml.push_str(&format!(
            r#"<row r="{i}"><c r="A{i}" t="inlineStr"><is><t>{text}</t></is></c></row>"#
        ));
    }
    xml.push_str("</sheetData>");
    for i in 2..=12 {
        xml.push_str(&format!(r#"<conditionalFormatting sqref="A{i}"><cfRule type="expression" priority="{i}"><formula>A{i}&gt;0</formula></cfRule></conditionalFormatting>"#));
    }
    xml.push_str("</worksheet>");
    let file = open_bytes_owner(package_with(false, &xml), false);
    let dump = file.dump().unwrap();
    let blank = create(FileFormat::Xlsx).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = blank.batch(dump.items(), mode).unwrap();
        assert!(
            commit
                .value()
                .iter()
                .all(|r| !matches!(r, batch::ItemResult::Failed(_)))
        );
        let sheet = String::from_utf8(member(
            &commit.file().to_bytes().unwrap(),
            "xl/worksheets/sheet1.xml",
        ))
        .unwrap();
        assert_eq!(sheet.matches("<cfRule ").count(), 11);
        assert!(sheet.contains(r#"priority="12""#));
        assert_eq!(sheet.matches(&text).count(), 174);
    }
}

#[test]
fn rule_groups_leave_room_for_formula_dependencies() {
    let names = r#"<definedNames><definedName name="Test_1">1</definedName></definedNames>"#;
    let mut xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><f>Test_1*2</f></c></row></sheetData>"#
    );
    for i in 1..=500 {
        xml.push_str(&format!(r#"<conditionalFormatting sqref="A{i}"><cfRule type="expression" priority="{i}"><formula>A{i}&gt;0</formula></cfRule></conditionalFormatting>"#));
    }
    xml.push_str("</worksheet>");
    let source = open_bytes_owner(package_with_parts(false, &xml, names, ""), false);
    let dump = source.dump().unwrap();
    let blank = create(FileFormat::Xlsx).unwrap();
    let result = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let bytes = result.file().to_bytes().unwrap();
    let book = String::from_utf8(member(&bytes, "xl/workbook.xml")).unwrap();
    let sheet = String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(book.contains("Test_1"), "{book}");
    assert_eq!(sheet.matches("<cfRule ").count(), 500);
}

#[test]
fn expanded_text_fits_the_published_worksheet_across_blocks() {
    for (rows, columns, size) in [(19_231, "ABCD", 3), (16_000, "A", 960)] {
        let mut xml = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
        let text = "x".repeat(size);
        for i in 1..=rows {
            xml.push_str(&format!(r#"<row r="{i}">"#));
            for col in columns.chars() {
                xml.push_str(&format!(r#"<c r="{col}{i}" t="str"><v>{text}</v></c>"#));
            }
            xml.push_str("</row>");
        }
        xml.push_str("</sheetData></worksheet>");
        let file = open_bytes_owner(package_with(false, &xml), false);
        let dump = file.dump().unwrap();
        let cells = dump
            .items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("cells"))
            .map(|i| i.props.as_ref().unwrap().len())
            .sum::<usize>();
        assert!((9_999..rows * columns.len()).contains(&cells), "{cells}");
        let column = columns.as_bytes()[cells % columns.len()] as char;
        let row = cells / columns.len() + 1;
        let lost = rows * columns.len() - cells;
        let detail = format!("({lost}, first at /sheet[1]/{column}{row})");
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains(&detail)),
            "{detail}"
        );
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("worksheet XML"))
                .count(),
            1
        );
    }
}

#[test]
fn scalar_catalog_keeps_its_prefix_and_alias_targets_at_the_history_limit() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><f>Current*2</f></c></row></sheetData></worksheet>"#
    );
    let mut names = String::from("<definedNames>");
    for i in 0..1_200 {
        names.push_str(&format!(
            r#"<definedName name="Unused_{i}">1</definedName>"#
        ));
    }
    names.push_str(r#"<definedName name="Current">Target</definedName><definedName name="Target">21</definedName></definedNames>"#);
    let source = open_bytes_owner(package_with_parts(false, &xml, &names, ""), false);
    let dump = source.dump().unwrap();
    let catalog: Vec<_> = dump
        .items()
        .iter()
        .filter(|i| i.kind.as_deref() == Some("namedrange"))
        .filter_map(|i| {
            i.props
                .as_ref()?
                .get(litchi_ops::Key::wire("name"))?
                .as_text()
        })
        .collect();
    // The scalar projection retains its declaration order. Earlier
    // unrelated names can stay as long as the whole dependency chain
    // precedes the cell that uses it.
    assert_eq!(&catalog[..2], ["Unused_0", "Unused_1"]);
    assert!(catalog.windows(2).any(|pair| pair == ["Target", "Current"]));
    let position = |path| {
        dump.items()
            .iter()
            .position(|i| i.path.as_deref() == Some(path))
            .unwrap()
    };
    let last_name = dump
        .items()
        .iter()
        .rposition(|i| i.kind.as_deref() == Some("namedrange"))
        .unwrap();
    assert!(last_name < position("/sheet[1]/A1"));
    assert!(catalog.len() < 1_200);
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("named ranges"))
            .count(),
        1
    );
}

#[test]
fn only_forward_references_move_the_needed_sheets_ahead_of_cells() {
    use litchi_ops::{Key, NewNode};
    let mut source = create(FileFormat::Xlsx).unwrap();
    for tab in ["Next Tab", "Last"] {
        source = source
            .add("/", NewNode::wire("sheet").prop(Key::wire("name"), tab))
            .unwrap()
            .file;
    }
    for (reference, formula, block, ahead) in [
        ("", "1", true, 0),
        ("1", "1", false, 0),
        ("Sheet1!A1", "Extra", false, 0),
        ("'Next Tab'!A1", "1", false, 0),
        ("'Next Tab'!A1", "Extra", false, 1),
        ("", r#"LEN("Last!A1")"#, true, 0),
        ("", "'Next Tab'!A1", true, 1),
        ("", "Last!A1", false, 2),
    ] {
        let bytes = settings::modify(&source.to_bytes().unwrap(), |parts| {
            if !reference.is_empty() {
                let xml = parts.get_mut("xl/workbook.xml").unwrap();
                xml.insert_str(xml.find("</workbook>").unwrap(), &format!(r#"<definedNames><definedName name="Extra" hidden="1">{reference}</definedName></definedNames>"#));
            }
            let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
            let mut data = format!(
                r#"<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>{formula}</f></c></row>"#
            );
            if block {
                for i in 2..=10_000 {
                    data.push_str(&format!(r#"<row r="{i}"><c r="A{i}"><v>1</v></c></row>"#));
                }
            }
            data.push_str("</sheetData>");
            *sheet = sheet.replace("<sheetData/>", &data);
        });
        let file = open_bytes_owner(bytes, false);
        let dump = file.dump().unwrap();
        let cell = dump
            .items()
            .iter()
            .position(|i| {
                i.path.as_deref() == Some("/sheet[1]/B1") || i.kind.as_deref() == Some("cells")
            })
            .unwrap();
        let before = &dump.items()[..cell];
        assert_eq!(
            before
                .iter()
                .filter(|i| i.kind.as_deref() == Some("sheet"))
                .count(),
            ahead,
            "{reference} {formula}"
        );
        if formula == "Extra" {
            assert!(
                before
                    .iter()
                    .any(|i| i.kind.as_deref() == Some("namedrange"))
            );
        }
    }
}

#[test]
fn linked_bar_extension_has_a_slot_at_the_operation_limit() {
    use litchi_ops::{Key, NewNode};
    let source = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/C2", props! {Key::wire("value")=>-3})
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("databar")
                .prop(Key::wire("ref"), "C1:C10")
                .prop(Key::wire("negativeColor"), "#C80064")
                .prop(Key::wire("axisPosition"), "middle")
                .prop(Key::wire("direction"), "rightToLeft"),
        )
        .unwrap()
        .file;
    let bytes = settings::modify(&source.to_bytes().unwrap(), |parts| {
        let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
        let mut rules = String::new();
        for i in 2..=9_997 {
            rules.push_str(&format!(r#"<conditionalFormatting sqref="A{i}"><cfRule type="expression" priority="{i}"><formula>A{i}&gt;0</formula></cfRule></conditionalFormatting>"#));
        }
        sheet.insert_str(sheet.find("<conditionalFormatting ").unwrap(), &rules);
    });
    let dump = open_bytes_owner(bytes, false).dump().unwrap();
    assert_eq!(dump.items().len(), 10_000);
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("conditionalFormatting"))
            .count(),
        9_997
    );
    let extension = dump.items().last().unwrap();
    assert_eq!(extension.path.as_deref(), Some("/sheet[1]/cf[1]"));
    assert_eq!(
        extension
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("negativeColor"))
            .unwrap()
            .as_text(),
        Some("#C80064")
    );
}

#[test]
fn validation_survives_a_large_hidden_catalog() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
        <conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>RuleTarget&gt;0</formula></cfRule></conditionalFormatting>
        <dataValidations count="2"><dataValidation type="list" sqref="D2:D4"><formula1>VisibleLast</formula1></dataValidation>
        <dataValidation type="list" sqref="E2:E4"><formula1>DirectLast</formula1></dataValidation></dataValidations></worksheet>"#
    );
    let mut names = String::from("<definedNames>");
    for i in 1..=900 {
        names.push_str(&format!(
            r#"<definedName name="Test_{i}" hidden="1">Data!$A${i}</definedName>"#
        ));
    }
    names.push_str(r#"<definedName name="VisibleLast">MiddleName</definedName><definedName name="MiddleName" hidden="1">HiddenLast</definedName><definedName name="HiddenLast" hidden="1">Data!$A$1</definedName>
    <definedName name="DirectLast" hidden="1">Data!$A$1</definedName>
    <definedName name="RuleTarget" hidden="1">Data!$A$1</definedName></definedNames>"#);
    let file = open_bytes_owner(package_with_parts(false, &xml, &names, ""), false);
    let dump = file.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("dataValidation"))
    );
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("namedrange"))
    );

    let blank = create(FileFormat::Xlsx).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = blank.batch(dump.items(), mode).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let xml = String::from_utf8(member(&bytes, "xl/workbook.xml")).unwrap();
        for name in [
            "HiddenLast",
            "MiddleName",
            "VisibleLast",
            "DirectLast",
            "RuleTarget",
        ] {
            assert!(xml.contains(&format!(r#"name="{name}""#)), "{name}");
        }
        let sheet = String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
        assert!(sheet.contains("<formula1>VisibleLast</formula1>"));
        assert!(sheet.contains("<formula1>DirectLast</formula1>"));
        assert!(sheet.contains("RuleTarget"));
    }
}

#[test]
fn a_forward_local_name_delays_only_the_using_cell() {
    use litchi_ops::{Key, NewNode};
    let blank = create(FileFormat::Xlsx).unwrap();
    let book = blank
        .add(
            "/",
            NewNode::wire("sheet").prop(Key::wire("name"), "Middle"),
        )
        .unwrap()
        .file
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Last"))
        .unwrap()
        .file
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("scope"), "Last")
                .prop(Key::wire("name"), "LocalName")
                .prop(Key::wire("ref"), "Last!$A$1"),
        )
        .unwrap()
        .file
        .set(
            "/Sheet1/A1",
            props! { Key::wire("formula")=>"Last!LocalName" },
        )
        .unwrap()
        .set("/Middle/A1", props! { Key::wire("value")=>7 })
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("dataValidation")
                .prop(Key::wire("type"), "whole")
                .prop(Key::wire("ref"), "A1:A2")
                .prop(Key::wire("operator"), "greaterThan")
                .prop(Key::wire("formula1"), "0"),
        )
        .unwrap()
        .file;
    let dump = book.dump().unwrap();
    let items = dump.items();
    let middle = items
        .iter()
        .position(|i| i.path.as_deref() == Some("/sheet[2]/A1"))
        .unwrap();
    let last = items
        .iter()
        .rposition(|i| i.kind.as_deref() == Some("sheet"))
        .unwrap();
    let name = items
        .iter()
        .position(|i| i.kind.as_deref() == Some("namedrange"))
        .unwrap();
    let dependent = items
        .iter()
        .position(|i| i.path.as_deref() == Some("/sheet[1]/A1"))
        .unwrap();
    assert!(middle < last && last < name && name < dependent);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(items, mode).unwrap();
        let reopened = open_bytes_owner(replay.file().to_bytes().unwrap(), false);
        assert!(reopened.get("/namedrange[1]").is_ok());
        assert!(reopened.get("/Sheet1/dataValidation[1]").is_ok());
    }
}

#[test]
fn empty_text_does_not_displace_formulas_or_formats_in_the_replay_prefix() {
    use std::fmt::Write as _;
    let blank = create(FileFormat::Xlsx).unwrap();
    let source = settings::modify(&blank.to_bytes().unwrap(), |parts| {
        let styles = parts.get_mut("xl/styles.xml").unwrap();
        *styles=styles.replace(r#"<cellXfs count="1">"#,r#"<cellXfs count="2">"#).replace("</cellXfs>",r#"<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>"#);
        let mut data = String::from(
            r#"<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t/></is></c></row>"#,
        );
        let text = "z".repeat(960);
        for i in 2..=16_002 {
            write!(data, r#"<row r="{i}">"#).unwrap();
            match i {
                2..=16 => write!(data, r#"<c r="A{i}" s="1"><v>{i}</v></c>"#),
                10_000 => write!(data, r#"<c r="A{i}"><f>40+2</f></c>"#),
                _ => write!(data, r#"<c r="A{i}" t="str"><v>{text}</v></c>"#),
            }
            .unwrap();
            data.push_str("</row>");
        }
        data.push_str("</sheetData>");
        let sheet = parts.get_mut("xl/worksheets/sheet1.xml").unwrap();
        *sheet = sheet.replace("<sheetData/>", &data);
    });
    let dump = open_bytes_owner(source, false).dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        let bytes = replay.file().to_bytes().unwrap();
        let xml = String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
        assert!(xml.contains("<f>40+2</f>"));
        assert_eq!(xml.matches(" s=\"").count(), 15);
        assert!(xml.matches("<c ").count() >= 9_999);
        assert!(open_bytes_owner(bytes, false).get("/Sheet1/A10000").is_ok());
    }
}

#[test]
fn repeating_a_stored_comparison_with_equals_keeps_its_spelling() {
    use litchi_ops::Key;
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetData/><conditionalFormatting sqref="A1">
        <cfRule type="cellIs" operator="between" priority="1">
        <formula>=1</formula><formula>=5</formula></cfRule></conditionalFormatting></worksheet>"#
    );
    let bytes = package_with(false, &xml);
    let file = open_bytes_owner(bytes.clone(), false);
    let repeated = file
        .set(
            "/Data/cf[1]",
            props! {Key::wire("value") => "=1", Key::wire("value2") => "=5"},
        )
        .unwrap();
    assert_eq!(repeated.to_bytes().unwrap(), bytes);
}
