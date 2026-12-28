use super::*;

#[test]
fn a_removed_pivot_leaves_the_file_as_before_it() {
    let base = sales();
    let empty = part(&base, "/xl/worksheets/sheet2.xml");
    let file = run(&base, &format!("[{PIVOT}]"));
    assert_eq!(
        prop(&file, "/Report/pivottable[1]", "location").as_deref(),
        Some("B4:E9")
    );
    let before = file.to_bytes().unwrap();
    let edit = file
        .edit(|tx| {
            tx.remove("/Report/pivottable[1]")?;
            Ok(())
        })
        .unwrap();
    let after = edit.file();
    assert_eq!(parts(after, "pivot"), Vec::<String>::new());
    let types = String::from_utf8(
        litchi_opc::OpcPackage::from_bytes(&after.to_bytes().unwrap(), Default::default())
            .unwrap()
            .iter_parts()
            .flat_map(|part| part.content_type().bytes().collect::<Vec<_>>())
            .collect(),
    )
    .unwrap();
    assert!(!types.contains("pivot"));
    assert!(!part(after, "/xl/workbook.xml").contains("pivotCache"));
    let sheet = part(after, "/xl/worksheets/sheet2.xml");
    assert!(!sheet.contains("<c ") && !empty.contains("<c "), "{sheet}");
    assert_eq!(
        part(after, "/xl/worksheets/sheet1.xml"),
        part(&file, "/xl/worksheets/sheet1.xml")
    );
    let undone = edit.patch().inverse().apply(after).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), before);
}

#[test]
fn a_shared_cache_stays_until_its_last_pivot() {
    let second = PIVOT.replace("\"B2\"", "\"B20\"");
    let file = run(&sales(), &format!("[{PIVOT},{second}]"));
    assert_eq!(parts(&file, "pivotCache").len(), 2);
    let one = file.remove("/Report/pivottable[1]").unwrap();
    assert_eq!(parts(&one, "pivotCache").len(), 2);
    assert_eq!(parts(&one, "pivotTables").len(), 1);
    assert_eq!(prop(&one, "/Report/C5", "display"), None);
    assert_eq!(prop(&one, "/Report/C24", "display").as_deref(), Some("25"));
    let none = one.remove("/Report/pivottable[1]").unwrap();
    assert_eq!(parts(&none, "pivot").len(), 0);
}

#[test]
fn cells_beside_the_report_keep_their_content_and_format() {
    let file = run(
        &sales(),
        &format!(
            r#"[{PIVOT},
            {{"command":"set","path":"/Report/B3","props":{{"value":"between"}}}},
            {{"command":"set","path":"/Report/F5","props":{{"value":"beside","font.bold":true}}}},
            {{"command":"set","path":"/Report/C6","props":{{"font.bold":true}}}},
            {{"command":"set","path":"/Sheet1/G1","props":{{"formula":"Report!E9*2"}}}},
            {{"command":"remove","path":"/Report/pivottable[1]"}}]"#
        ),
    );
    assert_eq!(
        prop(&file, "/Report/B3", "display").as_deref(),
        Some("between")
    );
    assert_eq!(
        prop(&file, "/Report/F5", "font.bold").as_deref(),
        Some("true")
    );
    assert_eq!(prop(&file, "/Report/C6", "font.bold"), None);
    assert_eq!(prop(&file, "/Report/B2", "display"), None);
    // The formula has to be calculated again.
    assert!(part(&file, "/xl/workbook.xml").contains("fullCalcOnLoad=\"true\""));
}

#[test]
fn formulas_that_read_the_report_refuse_its_removal() {
    let base = run(&sales(), &format!("[{PIVOT}]"));
    for (formula, used) in [
        (r#"GETPIVOTDATA(\"Price\",Report!$B$4)"#, true),
        (
            r#"IF(1=1,getpivotdata(\"Pri,ce\",'Report'!C2,\"Region\",\"West\"),0)"#,
            true,
        ),
        (r#"GETPIVOTDATA(\"Price\",INDIRECT(\"Report!B4\"))"#, true),
        // Another sheet or another place on this one.
        (r#"GETPIVOTDATA(\"Price\",$B$4)"#, false),
        (r#"GETPIVOTDATA(\"Price\",Report!$B$30)"#, false),
    ] {
        let file = run(
            &base,
            &format!(
                r#"[{{"command":"set","path":"/Sheet1/G1","props":{{"formula":"{formula}"}}}}]"#
            ),
        );
        let before = file.to_bytes().unwrap();
        let result = file.remove("/Report/pivottable[1]");
        if used {
            let error = result.err().unwrap();
            assert_eq!(error.code(), Code::UnsupportedCapability, "{formula}");
            assert!(error.message().contains("GETPIVOTDATA"), "{error}");
            assert_eq!(file.to_bytes().unwrap(), before);
        } else {
            assert_eq!(parts(&result.unwrap(), "pivot").len(), 0, "{formula}");
        }
    }
}

#[test]
fn slicers_timelines_and_charts_refuse_the_removal() {
    let file = fixture("microsoft-office/excel/excel-pivot-controls.xlsx");
    let mut path = None;
    for sheet in 1..10 {
        let candidate = format!("/sheet[{sheet}]/pivottable[1]");
        if file.get(candidate.as_str()).is_ok() {
            path = Some((sheet, candidate));
            break;
        }
    }
    let (sheet, path) = path.unwrap();
    let error = file.remove(path.as_str()).err().unwrap();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.message().contains("slicer") || error.message().contains("timeline"));
    let error = file
        .remove(format!("/sheet[{sheet}]").as_str())
        .err()
        .unwrap();
    assert!(error.message().contains("slicer") || error.message().contains("timeline"));

    let file = fixture("poi/test-data/spreadsheet/WithChartSheet.xlsx");
    let mut charts = 0;
    for sheet in 1..10 {
        for index in 1..10 {
            let path = format!("/sheet[{sheet}]/pivottable[{index}]");
            if file.get(path.as_str()).is_err() {
                break;
            }
            match file.remove(path.as_str()) {
                Ok(after) => {
                    assert!(parts(&after, "pivotTables").len() < parts(&file, "pivotTables").len())
                },
                Err(error) => {
                    assert!(error.message().contains("pivot chart"), "{error}");
                    charts += 1;
                },
            }
        }
    }
    assert_eq!(charts, 1);
}

#[test]
fn a_removed_sheet_takes_its_pivots_and_their_caches_with_it() {
    let file = run(&sales(), &format!("[{PIVOT}]"));
    let before = file.to_bytes().unwrap();
    let edit = file
        .edit(|tx| {
            tx.remove("/Report")?;
            Ok(())
        })
        .unwrap();
    assert_eq!(parts(edit.file(), "pivot"), Vec::<String>::new());
    assert!(!part(edit.file(), "/xl/workbook.xml").contains("pivotCache"));
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    // The source of a pivot on another sheet cannot go.
    assert!(file.remove("/Sheet1").is_err());
    // A pivot beside its own source goes with it.
    let own = run(
        &sales(),
        r#"[{"command":"add","parent":"/Sheet1","type":"pivottable","props":{"source":"A1:E6","rows":"Region","values":"Price"}}]"#,
    );
    assert_eq!(parts(&own, "pivot").len(), 3);
    let own = own.remove("/Sheet1").unwrap();
    assert_eq!(parts(&own, "pivot").len(), 0);
}

#[test]
fn a_batch_removes_adds_and_removes_again() {
    let base = sales();
    let file = run(
        &base,
        &format!(
            r#"[{PIVOT},{{"command":"remove","path":"/Report/pivottable[1]"}},{PIVOT},
            {{"command":"remove","path":"/Report/pivottable[1]"}},{PIVOT}]"#
        ),
    );
    assert_eq!(parts(&file, "pivotTables").len(), 1);
    assert_eq!(parts(&file, "pivotCache").len(), 2);
    let error = file
        .set("/Report/pivottable[2]", props! {Key::wire("style")=>"X"})
        .err()
        .unwrap();
    assert_eq!(error.code(), Code::PathNotFound);
}

#[test]
fn selections_and_conditional_formats_of_the_report_go_with_it() {
    let file = run(&sales(), &format!("[{PIVOT}]"));
    let sheet = part(&file, "/xl/worksheets/sheet2.xml");
    let views = r#"<sheetViews><sheetView workbookViewId="0"><selection activeCell="B4"/><pivotSelection count="1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"><pivotArea/></pivotSelection></sheetView></sheetViews>"#;
    let rules = r#"<conditionalFormatting pivot="1" sqref="C6:D8"><cfRule type="cellIs" priority="1" operator="lessThan"><formula>5</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="C6:D8"><cfRule type="cellIs" priority="2" operator="lessThan"><formula>5</formula></cfRule></conditionalFormatting>"#;
    let at = sheet.find("<sheetData").unwrap();
    let mut edited = sheet.clone();
    if let Some(start) = edited.find("<sheetViews") {
        let end = edited.find("</sheetViews>").unwrap() + 13;
        edited.replace_range(start..end, views);
    } else {
        edited.insert_str(at, views);
    }
    let edited = edited.replace("</sheetData>", &format!("</sheetData>{rules}"));
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let name = litchi_opc::PackURI::new("/xl/worksheets/sheet2.xml").unwrap();
    package
        .get_part_mut(&name)
        .unwrap()
        .set_blob(edited.into_bytes());
    let file =
        litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap();
    // The selection may name a field that a changed report does not have.
    let changed = part(&set(&file, r#""cols":"""#), "/xl/worksheets/sheet2.xml");
    assert!(!changed.contains("pivotSelection") && changed.contains(rules));
    let after = file.remove("/Report/pivottable[1]").unwrap();
    let sheet = part(&after, "/xl/worksheets/sheet2.xml");
    assert!(!sheet.contains("pivotSelection") && !sheet.contains("pivot=\"1\""));
    assert!(sheet.contains(r#"<selection activeCell="B4"/>"#), "{sheet}");
    assert!(sheet.contains(r#"<conditionalFormatting sqref="C6:D8">"#));
}

#[test]
fn a_refused_removal_names_its_item_and_the_others_are_applied() {
    let file = run(
        &sales(),
        &format!(
            r#"[{PIVOT},{{"command":"set","path":"/Sheet1/G1","props":{{"formula":"GETPIVOTDATA(\"Price\",Report!B4)"}}}}]"#
        ),
    );
    let items = batch::from_bytes(
        br#"[{"command":"remove","path":"/Report/pivottable[1]"},{"command":"set","path":"/Sheet1/H1","props":{"value":"after"}}]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    assert!(file.batch(&items, BatchMode::Atomic).is_err());
    let commit = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(!matches!(commit.value()[0], ItemResult::Applied(_)));
    assert!(matches!(commit.value()[1], ItemResult::Applied(_)));
    assert_eq!(parts(commit.file(), "pivotTables").len(), 1);
    assert_eq!(
        prop(commit.file(), "/Sheet1/H1", "display").as_deref(),
        Some("after")
    );
}

#[test]
fn byte_order_marks_do_not_move_what_is_removed() {
    let second = PIVOT
        .replace("\"B2\"", "\"B20\"")
        .replace("Sheet1!A1:E6", "Sheet1!A1:D6");
    let file = run(&sales(), &format!("[{PIVOT},{second}]"));
    let sheet = "/xl/worksheets/sheet2.xml";
    let rule = r#"</sheetData><conditionalFormatting pivot="1" sqref="C6:D8"><cfRule type="cellIs" priority="1" operator="lessThan"><formula>5</formula></cfRule></conditionalFormatting>"#;
    let [plain, marked] = [false, true].map(|marked| {
        let mut package =
            litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default())
                .unwrap();
        let names: Vec<_> = package
            .iter_parts()
            .map(|part| part.partname().clone())
            .filter(|name| name.as_str().ends_with(".xml"))
            .collect();
        for name in names {
            let part = package.get_part_mut(&name).unwrap();
            let mut text = String::from_utf8(part.blob().to_vec()).unwrap();
            if name.as_str() == sheet {
                text = text.replace("</sheetData>", rule);
            }
            if marked {
                text.insert(0, '\u{feff}');
            }
            part.set_blob(text.into_bytes());
        }
        litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap()
    });
    for path in ["/Report/pivottable[1]", "/Report/pivottable[2]", "/Report"] {
        let [plain, marked] = [&plain, &marked].map(|file| file.remove(path).unwrap());
        assert_eq!(parts(&plain, "/xl/"), parts(&marked, "/xl/"), "{path}");
        for name in parts(&plain, "/xl/") {
            let text = part(&marked, &name);
            assert_eq!(
                text.trim_start_matches('\u{feff}'),
                part(&plain, &name),
                "{path} {name}"
            );
        }
    }
}

#[test]
fn slicer_precedes_timeline_on_a_report_with_both() {
    for _ in 0..24 {
        let file = fixture("microsoft-office/excel/excel-pivot-controls.xlsx");
        let error = file.remove("/sheet[2]/pivottable[1]").unwrap_err();
        assert!(error.message().contains("a slicer filters"), "{error}");
    }
}
