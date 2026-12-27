use super::*;
use litchi_ops::{Error, ItemResult};

fn pivot() -> File {
    run(&sales(), &format!("[{PIVOT}]"))
}

pub(super) fn refused(file: &File, props: &str) -> Error {
    let json = format!(r#"[{{"command":"set","path":"{PATH}","props":{{{props}}}}}]"#);
    let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    file.apply(&items[0]).err().unwrap()
}

#[test]
fn fields_measures_and_place_are_written_again() {
    let file = pivot();
    let next = set(
        &file,
        r#""rows":"Channel,Region","cols":"","filters":"","values":"Units:max,Price","position":"A1""#,
    );
    assert_eq!(
        cells(&next, "A1:D8"),
        [
            ["", "Values", "", ""],
            ["Row Labels", "Max of Units", "Sum of Price", ""],
            ["Online", "4", "60", ""],
            ["East", "2", "40", ""],
            ["West", "4", "20", ""],
            ["Retail", "3", "40", ""],
            ["East", "3", "25", ""],
            ["North", "1", "5", ""],
        ]
    );
    assert_eq!(prop(&next, PATH, "rows").as_deref(), Some("Channel,Region"));
    assert_eq!(parts(&next, "pivot"), parts(&file, "pivot"));
    // The source and the other sheet part keep their bytes.
    assert_eq!(
        part(&next, "/xl/worksheets/sheet1.xml"),
        part(&file, "/xl/worksheets/sheet1.xml")
    );
    let back = set(
        &next,
        r#""position":"B2","rows":"Region","cols":"Year","filters":"Channel","values":"Price:sum""#,
    );
    assert_eq!(cells(&back, "A1:G12"), cells(&file, "A1:G12"));
    assert_eq!(
        part(&back, "/xl/pivotTables/pivotTable1.xml"),
        part(&file, "/xl/pivotTables/pivotTable1.xml")
    );
}

#[test]
fn several_measures_without_row_fields_start_in_the_first_column() {
    let next = set(
        &pivot(),
        r#""rows":"","filters":"","values":"Units:max,Price","position":"A1""#,
    );
    let max = "Max of Units";
    let sum = "Sum of Price";
    let totals = ["Total Max of Units", "Total Sum of Price"];
    assert_eq!(
        cells(&next, "A1:F4"),
        [
            ["Column Labels", "", "", "", "", ""],
            ["2020", "", "2021", "", totals[0], totals[1]],
            [max, sum, max, sum, "", ""],
            ["3", "40", "4", "60", "4", "100"],
        ]
    );
    // Other layouts head the measures like a field.
    let next = set(&next, r#""layout":"outline","rows":"Region""#);
    assert_eq!(
        cells(&next, "A1:D2"),
        [["", "Year", "Values", ""], ["", "2020", "", "2021"]]
    );
}

#[test]
fn a_change_reads_the_present_source_and_can_be_undone() {
    let file = pivot()
        .set("/Sheet1/D2", props! {Key::wire("value") => 110.0})
        .unwrap();
    assert_eq!(prop(&file, "/Report/C8", "display").as_deref(), Some("10"));
    let before = file.to_bytes().unwrap();
    let edit = file
        .edit(|tx| tx.set(PATH, props! {Key::wire("aggregate") => "max"}))
        .unwrap();
    let next = edit.file();
    assert_eq!(prop(next, "/Report/C8", "display").as_deref(), Some("110"));
    assert_eq!(prop(next, PATH, "values").as_deref(), Some("Price:max"));
    let undone = edit.patch().inverse().apply(next).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), before);
}

/// A copy of the file with another text in some places of its parts.
fn changed(file: &File, part: &str, old: &str, new: &str) -> File {
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let name = litchi_opc::PackURI::new(part).unwrap();
    let part = package.get_part_mut(&name).unwrap();
    let text = String::from_utf8(part.blob().to_vec()).unwrap();
    assert!(text.contains(old), "{old}");
    part.set_blob(text.replacen(old, new, 1).into_bytes());
    litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap()
}

#[test]
fn present_values_leave_the_file_as_it_is() {
    // A heading with a comma is one field.
    let comma = run(
        &sales(),
        r#"[{"command":"set","path":"/Sheet1/A1","props":{"value":"Land, Region:sum"}},
        {"command":"add","parent":"/Report","type":"pivottable","props":{"source":"Sheet1!A1:E6","rows":"0","values":"0:count,Price"}}]"#,
    );
    for file in [
        pivot(),
        comma,
        fixture("ooxml/xlsx/Pivot2_Row_Subtotals_SortDescendingAll.xlsx"),
        // A pivot that cannot be written again.
        fixture("microsoft-office/excel/excel-pivot-controls.xlsx"),
    ] {
        let bytes = file.to_bytes().unwrap();
        let sheets = ["/Report", "/sheet[1]", "/sheet[2]"];
        let path = sheets
            .iter()
            .map(|sheet| format!("{sheet}/pivottable[1]"))
            .find(|path| file.get(path).is_ok())
            .unwrap();
        let mut all = file.clone();
        for key in ["source", "rows", "cols", "filters", "values"] {
            let Some(value) = prop(&file, &path, key) else {
                continue;
            };
            let props = || props! {Key::wire(key) => value.as_str()};
            let next = file
                .set(&path, props())
                .unwrap_or_else(|e| panic!("{key}={value}: {e}"));
            assert!(next.to_bytes().unwrap() == bytes, "{key}={value}");
            all = all.set(&path, props()).unwrap();
        }
        assert!(all.to_bytes().unwrap() == bytes);
    }
    // Keys that are not reported, and other spellings of the same thing.
    let file = pivot();
    for props in [
        r#""position":"b2""#,
        r#""aggregate":"sum""#,
        r#""rows":" region ","values":"price:SUM""#,
        r#""source":"'Sheet1'!$A$1:$E$6""#,
    ] {
        assert!(
            set(&file, props).to_bytes().unwrap() == file.to_bytes().unwrap(),
            "{props}"
        );
    }
}

#[test]
fn a_value_and_back_in_one_batch_ends_with_the_first_report() {
    for (key, other, first) in [
        ("rows", "Units", "Region"),
        ("cols", "", "Year"),
        ("filters", "", "Channel"),
        ("values", "Units", "Price"),
        ("aggregate", "max", "sum"),
        ("source", "Sheet1!A1:E4", "Sheet1!A1:E6"),
        ("position", "D20", "B2"),
    ] {
        let file = pivot();
        let item = |value: &str| {
            format!(r#"{{"command":"set","path":"{PATH}","props":{{"{key}":"{value}"}}}}"#)
        };
        let next = run(&file, &format!("[{},{}]", item(other), item(first)));
        assert_eq!(cells(&next, "A1:J30"), cells(&file, "A1:J30"), "{key}");
        for key in ["source", "rows", "cols", "filters", "values", "location"] {
            assert_eq!(prop(&next, PATH, key), prop(&file, PATH, key), "{key}");
        }
        // Another source has its own cache, and the way back makes a new one.
        assert_eq!(parts(&next, "pivot").len(), parts(&file, "pivot").len());
        for name in parts(&file, "pivot").iter().filter(|n| n.ends_with(".xml")) {
            if key != "source" {
                assert_eq!(part(&next, name), part(&file, name), "{key}");
            }
        }
    }
}

#[test]
fn settings_and_fields_change_together_in_any_order() {
    let props = [
        r#""layout":"tabular""#,
        r#""rows":"Region,Channel""#,
        r#""filters":"""#,
        r#""grandTotals":"none""#,
    ];
    let mut backwards = props;
    backwards.reverse();
    let file = pivot();
    let one = set(&file, &props.join(","));
    let two = set(&file, &backwards.join(","));
    assert_eq!(one.to_bytes().unwrap(), two.to_bytes().unwrap());
    assert_eq!(prop(&one, PATH, "refreshOnLoad").as_deref(), Some("false"));
    assert_eq!(
        cells(&one, "B2:E8"),
        [
            ["Sum of Price", "", "Year", ""],
            ["Region", "Channel", "2020", "2021"],
            ["East", "Online", "", "40"],
            ["", "Retail", "25", ""],
            ["East Total", "", "25", "40"],
            ["North", "Retail", "5", ""],
            ["North Total", "", "5", ""],
        ]
    );
}

#[test]
fn a_layout_changed_before_is_that_of_the_new_report() {
    let first = PIVOT.replace(r#""rows""#, r#""layout":"tabular","rows""#);
    let file = run(&sales(), &format!("[{first}]"));
    for layout in ["compact", "outline"] {
        let next = set(&file, &format!(r#""layout":"{layout}""#));
        let next = set(&next, r#""rows":"Region,Units""#);
        let fresh = PIVOT
            .replace(r#""rows":"Region""#, r#""rows":"Region,Units""#)
            .replace(r#""cols""#, &format!(r#""layout":"{layout}","cols""#));
        let fresh = run(&sales(), &format!("[{fresh}]"));
        assert_eq!(cells(&next, "A1:H20"), cells(&fresh, "A1:H20"), "{layout}");
    }
}

#[test]
fn another_report_keeps_the_shared_cache() {
    let second = PIVOT.replace("\"B2\"", "\"B20\"");
    let file = run(&sales(), &format!("[{PIVOT},{second}]"));
    let cache = part(&file, "/xl/pivotCache/pivotCacheDefinition1.xml");
    let next = set(&file, r#""source":"Sheet1!A1:E4""#);
    assert_eq!(
        part(&next, "/xl/pivotCache/pivotCacheDefinition1.xml"),
        cache
    );
    assert_eq!(parts(&next, "pivotCacheDefinition").len(), 2);
    assert_eq!(
        prop(&next, "/Report/pivottable[2]", "source"),
        prop(&file, PATH, "source")
    );
    let back = set(&next, r#""source":"Sheet1!A1:E6""#);
    assert_eq!(parts(&back, "pivotCache"), parts(&file, "pivotCache"));
}

#[test]
fn occupied_cells_and_missing_fields_are_refused_without_a_change() {
    let file = pivot()
        .set("/Report/G5", props! {Key::wire("value") => "note"})
        .unwrap();
    for (props, code, key) in [
        (r#""position":"F2""#, Code::InvalidValue, "position"),
        (
            r#""position":"G1","rows":"Region""#,
            Code::InvalidValue,
            "position",
        ),
        (r#""rows":"Country""#, Code::InvalidValue, "rows"),
        // The field is on the other axis, which the caller did not name.
        (r#""rows":"Year""#, Code::UnsupportedProperty, "rows"),
        (r#""rows":"Year","cols":"Year""#, Code::InvalidValue, "cols"),
        (r#""values":"""#, Code::InvalidValue, "values"),
        (r#""source":"Sheet1!B1:E6""#, Code::InvalidValue, "source"),
        (r#""source":"Nowhere""#, Code::InvalidValue, "source"),
        (r#""source":"""#, Code::InvalidValue, "source"),
        (r#""aggregate":"most""#, Code::InvalidValue, "aggregate"),
        (r#""values":"Price:most""#, Code::InvalidValue, "values"),
        // The cell is in the way of fields, not of a place the caller named.
        (r#""cols":"Units""#, Code::UnsupportedProperty, "cols"),
    ] {
        let error = refused(&file, props);
        assert_eq!(
            (error.code(), error.property_wire()),
            (code, Some(key)),
            "{props}"
        );
        if props.contains("Units") {
            assert!(error.message().contains("G5"), "{error}");
        }
    }
}

#[test]
fn text_beside_the_filters_stays() {
    let mut file = pivot();
    for cell in ["D2", "B3", "E3"] {
        file = file
            .set(
                &format!("/Report/{cell}"),
                props! {Key::wire("value") => "own"},
            )
            .unwrap();
    }
    let next = set(&file, r#""values":"Units""#);
    for cell in ["D2", "B3", "E3"] {
        let text = prop(&next, &format!("/Report/{cell}"), "display");
        assert_eq!(text.as_deref(), Some("own"));
    }
    // A second filter needs the cells of the free row.
    let error = refused(&file, r#""filters":"Channel,Units""#);
    assert!(error.message().contains("B3"), "{error}");
}

#[test]
fn warnings_name_a_refused_key_and_apply_the_others() {
    let locked = run(
        &pivot(),
        r#"[{"command":"set","path":"/Report","props":{"protect":true}}]"#,
    );
    for (file, refused) in [
        (
            repeated_fields("Region,Year,Channel", "", &[1]),
            r#""valueFields":"Price:max""#,
        ),
        (pivot(), r#""labelFilter":"Channel:equals:Retail""#),
        (pivot(), r#""valueFields":"Price:sum:normal:custom""#),
        (pivot(), r#""Rows":"Year:quarter""#),
        (locked, r#""rowFields":"Channel""#),
        (
            pivot()
                .set("/Report/G5", props! {Key::wire("value") => "note"})
                .unwrap(),
            r#""columns":"Units""#,
        ),
        (
            run(
                &pivot(),
                r#"[{"command":"set","path":"/Sheet1/G1","props":{"formula":"GETPIVOTDATA(\"Price\",Report!B4)"}}]"#,
            ),
            r#""aggregate":"max""#,
        ),
        // A heading of the present report is no longer in the source.
        (
            pivot()
                .set("/Sheet1/D1", props! {Key::wire("value") => "Cost"})
                .unwrap(),
            r#""rows":"Channel""#,
        ),
        // Reports with constructs that a new one would lose.
        (
            fixture("microsoft-office/excel/excel-pivot-controls.xlsx"),
            r#""rows":"""#,
        ),
    ] {
        let sheet = if file.get("/Report").is_ok() {
            "/Report"
        } else {
            "/sheet[2]"
        };
        let key = refused.split('"').nth(1).unwrap();
        for props in [
            format!(r#"{refused},"showRowStripes":true"#),
            format!(r#""showRowStripes":true,{refused}"#),
        ] {
            let json = format!(
                r#"[{{"command":"set","path":"{sheet}/pivottable[1]","props":{{{props}}}}}]"#
            );
            let items =
                batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
            let error = file.apply(&items[0]).err().unwrap();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{props}: {error}");
            assert_eq!(error.property_wire(), Some(key), "{props}");
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = batch::Options::new()
                    .mode(mode)
                    .unsupported(batch::Unsupported::Warn);
                let commit = file.batch_with(&items, &options).unwrap();
                let ItemResult::Applied(result) = &commit.value()[0] else {
                    panic!("{props}")
                };
                assert_eq!(result.warnings.len(), 1, "{props}");
                assert_eq!(result.warnings[0].property_wire(), Some(key));
                let path = format!("{sheet}/pivottable[1]");
                assert_eq!(
                    prop(commit.file(), &path, "showRowStripes").as_deref(),
                    Some("true")
                );
            }
        }
    }
}

#[test]
fn reports_saved_by_excel_keep_their_captions_and_formats() {
    for (path, sheet, pivot) in [
        ("ooxml/xlsx/Pivot2_Row_Grand_Subtotals.xlsx", 2, 1),
        ("ooxml/xlsx/Pivot3_Column_Grand_Subtotals.xlsx", 2, 1),
        ("microsoft-office/excel/excel-visual-analytics.xlsx", 1, 1),
        ("poi/test-data/spreadsheet/WithChartSheet.xlsx", 4, 1),
    ] {
        let file = fixture(path);
        let sheet = format!("/sheet[{sheet}]");
        let pivot = format!("{sheet}/pivottable[{pivot}]");
        let area = prop(&file, &pivot, "location").unwrap();
        let read = |file: &File, area: &str| -> Vec<Option<String>> {
            super::area(area)
                .concat()
                .iter()
                // Excel also formats the empty cells beside a centred heading.
                .filter(|at| {
                    prop(file, &format!("{sheet}/{at}"), "display").is_some_and(|v| !v.is_empty())
                })
                .flat_map(|at| {
                    ["display", "numFmt", "alignment.horizontal", "indent"]
                        .map(|key| prop(file, &format!("{sheet}/{at}"), key))
                })
                .collect()
        };
        // Moving writes every cell again.
        let moved = file
            .set(&pivot, props! {Key::wire("position") => "AZ5"})
            .unwrap();
        let there = prop(&moved, &pivot, "location").unwrap();
        assert_eq!(read(&moved, &there), read(&file, &area), "{path}");
        assert_eq!(read(&moved, &area), []);
    }
}

#[test]
fn what_a_new_report_would_lose_is_named_and_stays() {
    const TABLE: &str = "/xl/pivotTables/pivotTable1.xml";
    const CACHE: &str = "/xl/pivotCache/pivotCacheDefinition1.xml";
    let first = pivot();
    for (part, old, new) in [
        (
            TABLE,
            r#"axis="axisRow""#,
            r#"axis="axisRow" sortType="descending""#,
        ),
        (
            TABLE,
            r#"showItems="1""#,
            r#"showItems="1" showEmptyRow="1""#,
        ),
        (TABLE, r#" fld="3""#, r#" fld="3" showDataAs="percent""#),
        (
            TABLE,
            "</pivotTableDefinition>",
            "<filters count=\"0\"/></pivotTableDefinition>",
        ),
        (TABLE, r#"<item x="0"/>"#, r#"<item x="0" h="1"/>"#),
        (TABLE, r#"<item x="0"/>"#, r#"<item x="0" sd="0"/>"#),
        (TABLE, r#" hier="#, r#" item="1" hier="#),
        (
            CACHE,
            r#"name="Units""#,
            r#"name="Units" formula="Price*2""#,
        ),
    ] {
        let hier = r#"<pageField fld="2""#;
        let file = if old == " hier=" {
            changed(&first, part, hier, r#"<pageField fld="2" item="1""#)
        } else {
            changed(&first, part, old, new)
        };
        let error = refused(&file, r#""rows":"Units""#);
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::UnsupportedProperty, Some("rows")),
            "{new}"
        );
        let name = [
            "sortType",
            "showEmptyRow",
            "showDataAs",
            "filters",
            "h=",
            "sd=",
            "item=",
            "formula",
        ]
        .into_iter()
        .find(|name| new.contains(name))
        .unwrap();
        assert!(error.message().contains(name), "{new}: {error}");
        // Its settings can change as before.
        let next = set(&file, r#""style":"PivotStyleDark1""#);
        assert_eq!(
            prop(&next, PATH, "style").as_deref(),
            Some("PivotStyleDark1")
        );
    }
    let file = run(
        &sales(),
        &format!(
            "[{}]",
            PIVOT.replace(r#""rows""#, r#""showDrill":false,"rows""#)
        ),
    );
    let error = refused(&file, r#""rows":"Units""#);
    assert!(error.message().contains("showDrill"), "{error}");
}

#[test]
fn order_names_and_subtotals_of_the_fields_remain() {
    const TABLE: &str = "/xl/pivotTables/pivotTable1.xml";
    let file = run(
        &sales(),
        r#"[{"command":"add","parent":"/Report","type":"pivottable","props":{"source":"Sheet1!A1:E6","rows":"Region,Channel","values":"Price,Units","layout":"tabular","position":"B2"}}]"#,
    );
    // West is first, Region has another name and no subtotals, and the first
    // measure has a caption.
    let file = changed(
        &file,
        TABLE,
        "<item x=\"1\"/><item x=\"2\"/><item x=\"0\"/>",
        "<item x=\"0\"/><item x=\"1\"/><item x=\"2\"/>",
    );
    let file = changed(
        &file,
        TABLE,
        r#"axis="axisRow""#,
        r#"name="Area" axis="axisRow" defaultSubtotal="0""#,
    );
    let file = changed(&file, TABLE, "Sum of Price", "Revenue");
    let next = set(&file, r#""values":"Units:max,Price""#);
    assert_eq!(
        cells(&next, "B3:E9"),
        [
            ["Area", "Channel", "Max of Units", "Revenue"],
            ["West", "Online", "4", "20"],
            ["", "Retail", "1", "10"],
            ["East", "Online", "2", "40"],
            ["", "Retail", "3", "25"],
            ["North", "Retail", "1", "5"],
            ["Grand Total", "", "4", "100"],
        ]
    );
}

#[test]
fn a_refused_change_names_its_item_and_leaves_the_batch_undone() {
    let file = pivot();
    let text = format!(
        r#"[{{"command":"set","path":"{PATH}","props":{{"rows":"Units"}}}},{{"command":"set","path":"{PATH}","props":{{"rows":"Country"}}}}]"#
    );
    let items = batch::from_bytes(text.as_bytes(), &batch::SourceLimits::default()).unwrap();
    assert!(file.batch(&items, BatchMode::Atomic).is_err());
    let commit = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(matches!(commit.value()[0], ItemResult::Applied(_)));
    assert!(!matches!(commit.value()[1], ItemResult::Applied(_)));
    assert_eq!(prop(commit.file(), PATH, "rows").as_deref(), Some("Units"));
}

#[test]
fn definitions_with_a_byte_order_mark_change_like_others() {
    let file = pivot();
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let name = litchi_opc::PackURI::new("/xl/pivotTables/pivotTable1.xml").unwrap();
    let part = package.get_part_mut(&name).unwrap();
    let marked = [&b"\xEF\xBB\xBF"[..], part.blob()].concat();
    part.set_blob(marked);
    let file =
        litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap();
    for (key, value) in [("rows", "Units"), ("values", "Price:max")] {
        let file = set(&file, &format!(r#""{key}":"{value}""#));
        assert_eq!(prop(&file, PATH, key).as_deref(), Some(value));
    }
}

#[test]
fn settings_keep_the_byte_order_marks_on_the_table_and_cache() {
    let table = "/xl/pivotTables/pivotTable1.xml";
    let cache = "/xl/pivotCache/pivotCacheDefinition1.xml";
    let file = changed(&pivot(), table, "<?xml", "\u{feff}<?xml");
    let file = changed(&file, cache, "<?xml", "\u{feff}<?xml");
    let updated = set(
        &file,
        r#""style":"PivotStyleDark1","grandTotalCaption":"All""#,
    );
    assert_eq!(
        prop(&updated, PATH, "grandTotalCaption").as_deref(),
        Some("All")
    );
    assert_eq!(
        prop(&updated, PATH, "refreshOnLoad").as_deref(),
        Some("true")
    );
    for name in [table, cache] {
        assert!(part(&updated, name).starts_with("\u{feff}<?xml"));
    }
}

#[test]
fn unrecognized_calculations_are_not_a_normal_display() {
    let file = changed(
        &pivot(),
        "/xl/pivotTables/pivotTable1.xml",
        r#" fld="3""#,
        r#" fld="3" showDataAs="percent""#,
    );
    assert_eq!(prop(&file, PATH, "showDataAs"), None);
    let error = refused(&file, r#""SHOWdataAS":"normal""#);
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("SHOWdataAS"));
}

#[test]
fn dump_leaves_the_grid_for_hidden_items_and_nonstandard_pages() {
    let file = set(&pivot(), r#""sort":"desc""#);
    for (a, b) in [
        (r#"<item x="0""#, r#"<item h="1" x="0""#),
        (r#"pageOverThenDown="0""#, r#"pageOverThenDown="1""#),
        (r#"showDrill="1""#, r#"showDrill="0""#),
    ] {
        let input = changed(&file, "/xl/pivotTables/pivotTable1.xml", a, b);
        let dump = input.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("pivot tables"))
                .count(),
            1
        );
        assert!(
            !dump
                .items()
                .iter()
                .any(|item| item.kind.as_deref() == Some("pivottable"))
        );
    }
}

#[test]
fn excel_saved_filters_can_be_changed() {
    const TABLE: &str = "/xl/pivotTables/pivotTable1.xml";
    let both = set(&pivot(), r#""topN":"1","labelFilter":"Region:equals:East""#);
    let file = changed(&both, TABLE, r#" multipleFieldFilters="1""#, "");
    let file = changed(
        &file,
        TABLE,
        r#"<customFilters><customFilter operator="equal" val="East"/></customFilters>"#,
        r#"<filters><filter val="East"/></filters>"#,
    );
    let edited = set(&file, r#""values":"Units:sum","topN":"""#);
    assert_eq!(cells(&edited, "E6:E6"), [["5"]]);
}

#[test]
fn preserve_both_filter_operands_across_a_rebuild() {
    const TABLE: &str = "/xl/pivotTables/pivotTable1.xml";
    let between = set(&pivot(), r#""labelFilter":"Region:between:A:Z""#);
    let file = changed(
        &between,
        TABLE,
        r#"stringValue1="A""#,
        r#"stringValue1="A:2""#,
    );
    let edited = set(&file, r#""values":"Units:sum""#);
    assert!(part(&edited, TABLE).contains(r#"stringValue1="A:2" stringValue2="Z""#));
    assert_eq!(
        refused(&pivot(), r#""labelFilter":"Region:between:08:00:17:00""#).code(),
        Code::UnsupportedProperty
    );
}

#[test]
fn valid_options_without_a_matching_axis_name_the_key() {
    let file = set(&pivot(), r#""rows":"","cols":"""#);
    for (key, v) in [
        ("blankLine", "true"),
        ("repeatLabels", "true"),
        ("SHOWdataAS", " percent "),
        ("showDataAs", "rank_ascending"),
        ("showDataAs", "percent_of_parent"),
    ] {
        let e = refused(&file, &format!(r#""{key}":"{v}""#));
        assert_eq!(
            (e.code(), e.property_wire()),
            (Code::UnsupportedProperty, Some(key))
        );
    }
}

#[test]
fn caption_delimiters_in_field_names_are_unsupported() {
    let file = run(
        &sales(),
        r#"[{"command":"set","path":"/Sheet1/A1","props":{"value":"Sales:Region"}}]"#,
    );
    let file = run(
        &file,
        &format!("[{}]", PIVOT.replace("Region", "Sales:Region")),
    );
    let e = refused(&file, r#""LABELFilter":"Sales:Region:equals:East""#);
    assert_eq!(
        (e.code(), e.property_wire()),
        (Code::UnsupportedProperty, Some("LABELFilter"))
    );
}

#[test]
fn a_partial_field_sort_has_no_table_wide_direction() {
    let file = changed(
        &pivot(),
        "/xl/pivotTables/pivotTable1.xml",
        r#"axis="axisRow""#,
        r#"axis="axisRow" sortType="descending""#,
    );
    assert_eq!(prop(&file, PATH, "sort"), None);
    assert_eq!(
        prop(&file, PATH, "sortByField").as_deref(),
        Some("Region:desc")
    );
}

#[test]
fn a_partial_sort_is_not_an_equal_write() {
    let file = fixture("ooxml/xlsx/Pivot1_Row.xlsx");
    let path = "/Sheet2/pivottable[1]";
    let e = file
        .set(path, props! {Key::wire("SoRT")=>"locale-desc"})
        .err()
        .unwrap();
    assert_eq!(
        (e.code(), e.property_wire()),
        (Code::UnsupportedProperty, Some("SoRT"))
    );
}

fn repeated_fields(rows: &str, cols: &str, flags: &[usize]) -> File {
    let file = set(
        &pivot(),
        &format!(r#""rows":"{rows}","cols":"{cols}","filters":"","layout":"tabular""#),
    );
    let path = "/xl/pivotTables/pivotTable1.xml";
    let xml = part(&file, path);
    let mut updated = xml.clone();
    if flags.len() > xml.matches("</pivotField>").count() {
        // The fields on no axis have no content of their own.
        let mut fields = xml.split("<pivotField ");
        updated = fields.next().unwrap().to_owned();
        for field in fields {
            let (attributes, rest) = field.split_once('>').unwrap();
            updated += "<pivotField ";
            match attributes.strip_suffix('/') {
                Some(attributes) => updated += &format!("{attributes}></pivotField>{rest}"),
                None => updated += field,
            }
        }
    }
    let open = updated.clone();
    for &i in flags.iter().rev() {
        let at = open.match_indices("</pivotField>").nth(i).unwrap().0;
        updated.insert_str(at, r#"<extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}"><x14:pivotField xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" fillDownLabels="1"/></ext></extLst>"#);
    }
    changed(&file, path, &xml, &updated)
}

#[test]
fn repeated_inner_fields_and_partial_axes_survive_presentation_edits() {
    let table = "/xl/pivotTables/pivotTable1.xml";
    for (rows, cols, flags) in [
        ("Region,Year,Channel", "", &[1][..]),
        ("Region,Year,Channel", "", &[2]),
        ("Region,Channel", "Year,Units", &[0]),
        ("Region,Channel", "Year,Units", &[1]),
    ] {
        let file = repeated_fields(rows, cols, flags);
        assert_eq!(prop(&file, PATH, "repeatLabels"), None);
        for key in ["values", "position", "topN"] {
            let value = match key {
                "position" => "A5",
                "topN" => "9",
                _ => "Price:max",
            };
            let e = refused(&file, &format!(r#""{key}":"{value}""#));
            assert_eq!(
                (e.code(), e.property_wire()),
                (Code::UnsupportedProperty, Some(key))
            );
        }
        for props in [
            r#""blankRows":true"#,
            r#""name":"Sales""#,
            r#""grandTotals":"none""#,
        ] {
            let next = set(&file, props);
            let fields = |f: &File| {
                part(f, table)
                    .split("</pivotField>")
                    .take(4)
                    .map(|s| s.contains("fillDownLabels"))
                    .collect::<Vec<_>>()
            };
            assert_eq!(fields(&next), fields(&file));
        }
        assert!(
            file.dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.message().contains("pivot tables"))
        );
        let off = set(&file, r#""repeatLabels":false"#);
        assert_eq!(prop(&off, PATH, "repeatLabels").as_deref(), Some("false"));
        for props in [
            r#""repeatLabels":true,"values":"Price:max""#,
            r#""values":"Price:max","repeatLabels":true"#,
        ] {
            let on = set(&file, props);
            assert_eq!(prop(&on, PATH, "repeatLabels").as_deref(), Some("true"));
            assert_eq!(
                part(&on, table).matches("fillDownLabels").count(),
                part(&on, table).matches("<pivotField ").count()
            );
        }
    }
}

#[test]
fn labels_repeated_on_all_fields_stay_repeated_through_rewrites() {
    let table = "/xl/pivotTables/pivotTable1.xml";
    let marks = |f: &File| part(f, table).matches("fillDownLabels").count();
    for (rows, cols, flags) in [
        // Excel marks every field, or every field on an axis.
        ("Channel,Year,Region", "", &[0, 1, 2, 3][..]),
        ("Channel,Year,Region", "", &[0, 1, 2]),
        ("Region,Channel", "Year,Units", &[0, 1, 2, 3]),
        ("Region,Channel", "Year", &[0, 1, 2]),
        // The innermost field has nothing to repeat.
        ("Region,Channel", "Year", &[0]),
        ("Region,Channel", "", &[0, 1]),
    ] {
        let file = repeated_fields(rows, cols, flags);
        assert_eq!(prop(&file, PATH, "repeatLabels").as_deref(), Some("true"));
        let same = set(&file, r#""repeatLabels":true"#);
        assert_eq!(part(&same, table), part(&file, table));
        for props in [
            r#""values":"Price:max""#,
            r#""repeatLabels":true,"values":"Price:max""#,
        ] {
            let next = set(&file, props);
            assert_eq!(prop(&next, PATH, "repeatLabels").as_deref(), Some("true"));
            assert!(marks(&next) >= flags.len(), "{rows} {cols} {flags:?}");
            if rows.len() > 14 {
                // No level of the row labels leaves an empty cell.
                let rows = cells(&next, "B4:D16");
                let retail: Vec<_> = rows.iter().filter(|row| row[1] == "2020").collect();
                assert_eq!(retail.len(), 3, "{rows:?}");
                assert!(retail.iter().all(|row| row[0] == "Retail"), "{rows:?}");
            }
        }
        let off = set(&file, r#""repeatLabels":false"#);
        assert_eq!(prop(&off, PATH, "repeatLabels").as_deref(), Some("false"));
        assert!(!part(&off, table).contains(r#"fillDownLabels="1""#));
    }
}

#[test]
fn unavailable_refresh_names_the_layout_or_label_property() {
    let cache = "/xl/pivotCache/pivotCacheDefinition1.xml";
    let file = changed(&pivot(), cache, r#"type="worksheet""#, r#"type="external""#);
    for (key, v) in [
        ("LayOut", "tabular"),
        ("blankLine", "true"),
        ("repeatItemLabels", "true"),
    ] {
        let error = refused(&file, &format!(r#""{key}":"{v}","bandedRows":true"#));
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::UnsupportedProperty, Some(key))
        );
    }
}
