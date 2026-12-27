use super::*;

fn add(props: &str) -> File {
    let request = PIVOT.replace("\"position\":", &format!("{props},\"position\":"));
    run(&sales(), &format!("[{request}]"))
}

#[test]
fn sort_and_filter_use_visible_records_for_both_axes() {
    for props in [
        r#""sort":"desc","topN":"2","labelFilter":"Region:notEquals:North""#,
        r#""labelFilter":"Region:notEquals:North","topN":"2","sort":"desc""#,
    ] {
        let file = add(props);
        assert_eq!(
            cells(&file, "B5:E8"),
            [
                ["Row Labels", "2021", "2020", "Grand Total"],
                ["West", "20", "10", "30"],
                ["East", "40", "25", "65"],
                ["Grand Total", "60", "35", "95"],
            ]
        );
        for (key, value) in [
            ("sort", "desc"),
            ("topN", "2"),
            ("labelFilter", "Region:notEquals:North"),
        ] {
            assert_eq!(prop(&file, PATH, key).as_deref(), Some(value));
        }
        let unchanged = set(&file, props);
        assert_eq!(file.to_bytes().unwrap(), unchanged.to_bytes().unwrap());
        let changed = set(&file, r#""topN":"1","sort":"value-desc""#);
        assert_eq!(
            cells(&changed, "B6:E7"),
            [
                ["East", "25", "40", "65"],
                ["Grand Total", "25", "40", "65"],
            ]
        );
        let cleared = set(&changed, r#""labelFilter":"","topN":"","sort":"asc""#);
        assert_eq!(prop(&cleared, PATH, "topN"), None);
        assert_eq!(
            cells(&cleared, "B6:E9"),
            [
                ["East", "25", "40", "65"],
                ["North", "5", "", "5"],
                ["West", "10", "20", "30"],
                ["Grand Total", "40", "60", "100"],
            ]
        );
    }
}

#[test]
fn label_comparisons_and_tied_top_members() {
    let file = add(r#""sort":"asc""#);
    for (predicate, expected) in [
        ("equals:east", 65),
        ("notEquals:North", 95),
        ("beginsWith:W", 30),
        ("endsWith:t", 95),
        ("contains:ST", 95),
        ("notContains:st", 5),
        ("greaterThan:East", 35),
        ("greaterThanEqual:North", 35),
        ("lessThan:West", 70),
        ("lessThanEqual:North", 70),
        ("between:East:North", 70),
        ("notBetween:East:North", 30),
    ] {
        let changed = set(&file, &format!(r#""labelFilter":"Region:{predicate}""#));
        let range = prop(&changed, PATH, "location").unwrap();
        let last = range.split_once(':').unwrap().1;
        assert_eq!(
            prop(&changed, &format!("/Report/{last}"), "display"),
            Some(expected.to_string()),
            "{predicate}"
        );
    }
    let tied = set(&file, r#""values":"Price:count","topN":"1""#);
    assert_eq!(cells(&tied, "B6:B8"), [["East"], ["West"], ["Grand Total"]]);
    let cache = part(&tied, "/xl/pivotCache/pivotCacheRecords1.xml");
    assert!(cache.contains(r#"count="5""#));
}

#[test]
fn reversing_a_staged_selection_uses_the_staged_report() {
    let file = add(r#""sort":"asc","topN":"2","labelFilter":"Region:endsWith:t""#);
    let next = run(
        &file,
        r#"[
      {"command":"set","path":"/Report/pivottable[1]","props":{"sort":"desc","topN":"1","labelFilter":"Region:equals:North"}},
      {"command":"set","path":"/Report/pivottable[1]","props":{"sort":"asc","topN":"2","labelFilter":"Region:endsWith:t"}}
    ]"#,
    );
    for key in ["sort", "topN", "labelFilter", "location"] {
        assert_eq!(prop(&next, PATH, key), prop(&file, PATH, key), "{key}");
    }
    assert_eq!(cells(&next, "B5:E9"), cells(&file, "B5:E9"));
}

#[test]
fn modes_keep_totals_for_the_calculation_even_when_hidden() {
    for (mode, expected) in [
        ("percentOfTotal", "0.25"),
        ("percentOfRow", "0.38461538461538464"),
        ("percentOfCol", "0.625"),
        ("normal", "25"),
    ] {
        let file = add(&format!(r#""grandTotals":"none","showDataAs":"{mode}""#));
        assert_eq!(prop(&file, PATH, "showDataAs").as_deref(), Some(mode));
        let value = prop(&file, "/Report/C6", "display").unwrap();
        assert!((value.parse::<f64>().unwrap() - expected.parse::<f64>().unwrap()).abs() < 1e-12);
        let kept = set(&file, &format!(r#""showDataAs":"{mode}""#));
        assert!(file.to_bytes().unwrap() == kept.to_bytes().unwrap());
    }
    let file = add(r#""showDataAs":"running_total""#);
    assert_eq!(cells(&file, "E6:E8"), [["65"], ["70"], ["100"]]);
    let next = set(&file, r#""showDataAs":"normal""#);
    assert_eq!(cells(&next, "E6:E8"), [["65"], ["5"], ["30"]]);
}

#[test]
fn tuple_mode_overrides_a_default_and_survives_a_rebuild() {
    for props in [
        r#""showDataAs":"percentOfTotal","values":"Price:sum:normal,Price:sum""#,
        r#""values":"Price:sum:normal,Price:sum","showDataAs":"percentOfTotal""#,
    ] {
        let file = set(&set(&add(r#""sort":"asc""#), r#""cols":"""#), props);
        assert_eq!(cells(&file, "C6:D6"), [["65", "0.65"]]);
        let file = set(&file, r#""sort":"desc""#);
        assert_eq!(cells(&file, "C6:D6"), [["30", "0.3"]]);
    }
}

#[test]
fn an_empty_label_selection_retains_the_grand_total() {
    let file = set(
        &add(r#""sort":"asc""#),
        r#""cols":"","labelFilter":"Region:equals:Absent""#,
    );
    assert_eq!(cells(&file, "B5:C5"), [["Grand Total", ""]]);
    let file = set(&file, r#""labelFilter":"""#);
    assert_eq!(cells(&file, "B8:C8"), [["Grand Total", "100"]]);
}

#[test]
fn tabular_groups_repeat_merge_or_leave_a_blank_line() {
    for (name, option, second) in [
        ("repeatLabels", "fillDownLabels", "East"),
        ("mergeLabels", "mergeLabels", ""),
    ] {
        let request = PIVOT.replace(
            r#""rows":"Region","cols":"Year""#,
            &format!(r#""rows":"Region,Year","layout":"tabular","blankLine":true,"{option}":true"#),
        );
        let file = run(&sales(), &format!("[{request}]"));
        assert_eq!(prop(&file, PATH, name).as_deref(), Some("true"));
        assert_eq!(prop(&file, PATH, "blankRows").as_deref(), Some("true"));
        assert_eq!(
            cells(&file, "B5:B9"),
            [["East"], [second], ["East Total"], [""], ["North"]]
        );
        let xml = part(&file, "/xl/worksheets/sheet2.xml");
        assert_eq!(xml.contains(r#"ref="B5:B6""#), name == "mergeLabels");
        if name == "mergeLabels" {
            let repeat = set(&file, r#""repeatLabels":true,"mergeLabels":false"#);
            assert_eq!(cells(&repeat, "B5:B6"), [["East"], ["East"]]);
            assert!(!part(&repeat, "/xl/worksheets/sheet2.xml").contains("mergeCell"));
        }
        let kept = set(&file, &format!(r#""{name}":true,"blankRows":true"#));
        assert!(kept.to_bytes().unwrap() == file.to_bytes().unwrap());
        let changed = set(&file, r#""sort":"desc""#);
        assert_eq!(prop(&changed, PATH, name).as_deref(), Some("true"));
        assert_eq!(prop(&changed, PATH, "blankRows").as_deref(), Some("true"));
    }
}

#[test]
fn dump_replays_the_source_first_and_keeps_cells_beside_the_filter() {
    let file = add(
        r#""sort":"desc","topN":"2","labelFilter":"Region:notEquals:North","showDataAs":"percentOfTotal""#,
    );
    let file = file
        .set("/Report/D2", props! {Key::wire("value")=>"beside"})
        .unwrap();
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.message().contains("pivot tables"))
    );
    let replay = litchi_ops::create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    for key in [
        "source",
        "location",
        "sort",
        "topN",
        "labelFilter",
        "showDataAs",
    ] {
        assert_eq!(prop(&file, PATH, key), prop(&replay, PATH, key), "{key}");
    }
    assert_eq!(cells(&file, "B2:E8"), cells(&replay, "B2:E8"));
}

#[test]
fn repeat_and_merge_account_for_the_present_setting() {
    for (on, other) in [
        ("repeatLabels", "MERGElabels"),
        ("mergeLabels", "repeatItemLabels"),
    ] {
        let file = add(&format!(r#""{on}":true"#));
        let failed = file
            .set(PATH, props! {Key::wire(other)=>true})
            .err()
            .unwrap();
        assert_eq!(failed.code(), Code::UnsupportedProperty);
        assert_eq!(failed.property_wire(), Some(other));
        for props in [
            format!(r#""{on}":false,"{other}":true"#),
            format!(r#""{other}":true,"{on}":false"#),
        ] {
            let next = set(&file, &props);
            assert_eq!(prop(&next, PATH, on).as_deref(), Some("false"));
        }
    }
}

#[test]
fn ranking_keeps_columns_that_have_no_winning_row() {
    let file = add(r#""topN":"1""#);
    let file = set(&file, r#""rows":"Year","cols":"Region""#);
    assert_eq!(
        cells(&file, "B5:F7"),
        [
            ["Row Labels", "East", "North", "West", "Grand Total"],
            ["2021", "40", "", "20", "60"],
            ["Grand Total", "40", "", "20", "60"],
        ]
    );
    let file = set(&file, r#""labelFilter":"Year:equals:2021""#);
    assert_eq!(
        cells(&file, "B5:E5"),
        [["Row Labels", "East", "West", "Grand Total"]]
    );
}

#[test]
fn no_matches_do_not_override_the_grand_total_flags() {
    for option in ["cols", "none"] {
        let file = add(&format!(
            r#""grandTotals":"{option}","labelFilter":"Region:equals:Absent""#
        ));
        assert_eq!(cells(&file, "B6:B6"), [[""]]);
        assert!(prop(&file, PATH, "location").unwrap().ends_with('5'));
    }
}

#[test]
fn outer_column_labels_repeat_over_measures_and_inner_fields() {
    for layout in ["compact", "outline", "tabular"] {
        let file = set(
            &add(r#""repeatLabels":true"#),
            &format!(r#""layout":"{layout}","values":"Price,Units""#),
        );
        assert_eq!(cells(&file, "C5:F5"), [["2020", "2020", "2021", "2021"]]);
        let two = set(
            &file,
            r#""rows":"Channel","cols":"Region,Year","filters":"","values":"Price""#,
        );
        assert_eq!(cells(&two, "C3:E3"), [["East", "East", "East Total"]]);
    }
}

#[test]
fn label_ranges_without_a_known_result_are_refused() {
    let file = add(r#""sort":"asc""#)
        .set("/Sheet1/A5", props! {Key::wire("value")=>10})
        .unwrap();
    for predicate in ["notBetween:10:East", "between:East:10"] {
        let e = file
            .set(
                PATH,
                props! {Key::wire("LABELfilter")=>format!("Region:{predicate}")},
            )
            .err()
            .unwrap();
        assert_eq!(
            (e.code(), e.property_wire()),
            (Code::UnsupportedProperty, Some("LABELfilter"))
        );
    }
}

#[test]
fn sparse_data_fields_calculate_missing_intersections() {
    for (mode, expected) in [
        ("percentOfTotal", "0"),
        ("percentOfRow", "0"),
        ("percentOfCol", "0"),
        ("index", "0"),
        ("difference", "-40"),
        ("percentDifference", "#NULL!"),
        ("runningTotal", "40"),
    ] {
        let file = add(&format!(r#""showDataAs":"{mode}""#));
        assert_eq!(cells(&file, "D7:D7"), [[expected]], "{mode}");
        let multi = set(&file, &format!(r#""values":"Price:sum:{mode},Units:sum""#));
        assert_eq!(cells(&multi, "E8:F8"), [[expected, ""]], "{mode}");
    }
}

#[test]
fn layout_only_changes_rewrite_the_saved_groups() {
    let file = set(
        &add(r#""layout":"tabular""#),
        r#""rows":"Region,Year","cols":"""#,
    );
    let repeated = set(&file, r#""repeatLabels":true"#);
    assert_eq!(cells(&repeated, "B5:B6"), [["East"], ["East"]]);
    let spaced = set(&repeated, r#""blankRows":true"#);
    assert_eq!(cells(&spaced, "B8:B9"), [[""], ["North"]]);
    let reset = set(&spaced, r#""blankRows":false,"repeatLabels":false"#);
    assert_eq!(cells(&reset, "B5:D12"), cells(&file, "B5:D12"));
}

#[test]
fn dump_counts_report_sheets_before_opening_candidates() {
    let mut commands = Vec::new();
    for i in 0..9 {
        commands.push(format!(
            r#"{{"command":"add","parent":"/","type":"sheet","props":{{"name":"P{i}"}}}}"#
        ));
        let pivot = PIVOT.replace("/Report", &format!("/P{i}"));
        commands.push(if i == 8 {
            pivot.replace("\"position\":", "\"topN\":\"2\",\"position\":")
        } else {
            pivot
        });
    }
    let file = run(&sales(), &format!("[{}]", commands.join(",")));
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("pivot tables"))
            .count(),
        9
    );
    assert!(
        !dump
            .items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("pivottable"))
    );
}

#[test]
fn a_stale_or_styled_report_keeps_its_saved_cells() {
    let file = add(r#""topN":"3""#);
    for edited in [
        file.set("/Sheet1/D3", props! {Key::wire("value")=>400})
            .unwrap(),
        file.set("/Report/E6", props! {Key::wire("bold")=>true})
            .unwrap(),
        set(&set(&file, r#""sort":"desc""#), r#""sort":"none""#),
    ] {
        let dump = edited.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("pivot tables"))
        );
        let replay = litchi_ops::create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .into_file();
        assert_eq!(cells(&edited, "B4:E9"), cells(&replay, "B4:E9"));
    }
}

#[test]
fn a_partial_sort_in_an_excel_report_keeps_the_cells() {
    let file = fixture("ooxml/xlsx/Pivot1_Row.xlsx");
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("pivottable"))
    );
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("pivot tables"))
    );
}

#[test]
fn label_changes_keep_an_excel_cache_with_inline_records() {
    let source = fixture("ooxml/xlsx/Pivot2_Row_Grand_Subtotals.xlsx");
    let records = "/xl/pivotCache/pivotCacheRecords1.xml";
    let result = source
        .set(
            "/Sheet2/pivottable[1]",
            props! {Key::wire("blankRows")=>true},
        )
        .unwrap();
    assert_eq!(part(&source, records), part(&result, records));
    assert_ne!(
        prop(&source, "/Sheet2/pivottable[1]", "location"),
        prop(&result, "/Sheet2/pivottable[1]", "location")
    );
}

#[test]
fn automatic_descending_puts_blank_first() {
    let source = run(
        &sales(),
        r#"[{"command":"set","path":"/Sheet1/A4","props":{"value":null}}]"#,
    );
    let file = run(&source, &format!("[{PIVOT}]"));
    for mode in ["desc", "locale-desc"] {
        let sorted = set(&file, &format!(r#""sort":"{mode}""#));
        assert_eq!(cells(&sorted, "B6:B6"), [["(blank)"]]);
    }
}

#[test]
fn automatic_date_labels_follow_text_and_keep_date_order() {
    let file = sales()
        .edit(|tx| {
            for (row, n) in [(2, 45201), (3, 45200), (4, 45202)] {
                tx.set(
                    format!("/Sheet1/B{row}").as_str(),
                    props! {Key::wire("value")=>n,Key::wire("numFmt")=>"yyyy-mm-dd"},
                )?;
            }
            tx.set("/Sheet1/B5", props! {Key::wire("value")=>"t"})?;
            tx.set("/Sheet1/B6", props! {Key::wire("value")=>5})?;
            Ok(())
        })
        .unwrap()
        .into_file();
    let file = run(&file, &format!("[{PIVOT}]"));
    let file = set(&file, r#""rows":"Year","cols":"","sort":"asc""#);
    assert_eq!(cells(&file, "B5:B6"), [["5"], ["t"]]);
    let asc = cells(&file, "B7:B9");
    let rev = set(&file, r#""sort":"desc""#);
    assert_eq!(
        cells(&rev, "B5:B7"),
        asc.into_iter().rev().collect::<Vec<_>>()
    );
}

#[test]
fn top_filter_keeps_empty_groups_tied_at_zero() {
    let source = run(
        &sales(),
        r#"[
        {"command":"set","path":"/Sheet1/D2","props":{"value":-2}},
        {"command":"set","path":"/Sheet1/D4","props":{"value":-3}},
        {"command":"set","path":"/Sheet1/D5","props":{"value":null}},
        {"command":"set","path":"/Sheet1/D3","props":{"value":0}},
        {"command":"set","path":"/Sheet1/D6","props":{"value":0}}
    ]"#,
    );
    let file = run(&source, &format!("[{PIVOT}]"));
    let top = set(&file, r#""cols":"","topN":"1""#);
    assert_eq!(
        cells(&top, "B5:C7"),
        [["East", "0"], ["North", ""], ["Grand Total", "0"]]
    );
}

#[test]
fn removed_base_item_is_not_replaced_by_first_winner() {
    let file = set(
        &add(r#""sort":"desc""#),
        r#""topN":"1","showDataAs":"percentDifference""#,
    );
    assert_eq!(cells(&file, "B6:E6"), [["East", "#N/A", "#N/A", "#N/A"]]);
}

#[test]
fn mixed_date_subtotals_use_the_pivot_fields_number_format() {
    for (row, date, number) in [
        (2, "2023-10-01 00:00 Total", "1900-01-05 00:00 Total"),
        (3, "10/1/2023 Total", "5 Total"),
    ] {
        let file = sales()
            .edit(|tx| {
                for at in 2..=6 {
                    tx.set(
                        format!("/Sheet1/B{at}").as_str(),
                        props! {Key::wire("value")=>5},
                    )?;
                }
                tx.set(
                    format!("/Sheet1/B{row}").as_str(),
                    props! {Key::wire("value")=>45200,Key::wire("numFmt")=>"yyyy-mm-dd hh:mm"},
                )?;
                Ok(())
            })
            .unwrap()
            .into_file();
        let file = run(&file, &format!("[{PIVOT}]"));
        let report = set(
            &file,
            r#""rows":"Year,Region","cols":"","layout":"tabular""#,
        );
        let labels = cells(&report, "B5:B14");
        for expected in [number, date] {
            assert!(labels.iter().any(|r| r[0] == expected), "{labels:?}");
        }
    }
}

#[test]
fn empty_measure_sorts_between_negative_and_positive_sums() {
    let file = run(
        &sales(),
        r#"[
        {"command":"set","path":"/Sheet1/D2","props":{"value":-40}},
        {"command":"set","path":"/Sheet1/D5","props":{"value":null}}
    ]"#,
    );
    let file = run(&file, &format!("[{PIVOT}]"));
    let sorted = set(&file, r#""sort":"value-asc""#);
    assert_eq!(cells(&sorted, "B6:B8"), [["West"], ["North"], ["East"]]);
    let reversed = set(&sorted, r#""sort":"value-desc""#);
    assert_eq!(cells(&reversed, "B6:B8"), [["East"], ["North"], ["West"]]);
}

#[test]
fn percent_difference_with_an_error_base_leaves_numeric_results_empty() {
    let file = run(
        &sales(),
        r##"[{"command":"set","path":"/Sheet1/D6","props":{"type":"error","value":"#N/A"}}]"##,
    );
    let file = run(&file, &format!("[{PIVOT}]"));
    let pct = set(&file, r#""showDataAs":"percentDifference""#);
    assert_eq!(cells(&pct, "C7:E7"), [["", "#NULL!", ""]]);
    assert_eq!(cells(&pct, "C8:E8"), [["", "-0.5", ""]]);
    let diff = set(&file, r#""showDataAs":"difference""#);
    assert_eq!(cells(&diff, "C7:E7"), [["#N/A", "-40", "#N/A"]]);
}

#[test]
fn filtered_empty_columns_keep_heading_space_without_a_total_label() {
    for mode in ["rows", "none"] {
        let file = add(&format!(
            r#""grandTotals":"{mode}","labelFilter":"Region:equals:Absent""#
        ));
        assert_eq!(cells(&file, "C5:C5"), [[""]]);
        let xml = part(&file, "/xl/pivotTables/pivotTable1.xml");
        assert!(!xml.contains("<colItems"));
        assert_eq!(
            prop(&file, PATH, "location").unwrap(),
            if mode == "rows" { "B4:C6" } else { "B4:C5" }
        );
    }
}

#[test]
fn changing_label_options_keeps_formats_on_unchanged_cells() {
    let file = set(
        &add(r#""layout":"tabular""#),
        r#""rows":"Region,Year","cols":"""#,
    );
    let styled = file
        .set(
            "/Report/D5",
            props! {Key::wire("bold")=>true, Key::wire("fill")=>"FFFF00"},
        )
        .unwrap();
    for change in [r#""repeatLabels":true"#, r#""blankRows":true"#] {
        let edited = set(&styled, change);
        assert_eq!(cells(&edited, "D5:D5"), [["25"]]);
        assert_eq!(
            prop(&edited, "/Report/D5", "font.bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(&edited, "/Report/D5", "fill"),
            prop(&styled, "/Report/D5", "fill")
        );
        assert_ne!(
            prop(&edited, "/Report/D6", "font.bold").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn mixed_labels_match_numeric_suffixes_as_text() {
    let file = sales()
        .set("/Sheet1/A5", props! {Key::wire("value")=>10})
        .unwrap()
        .set("/Sheet1/A3", props! {Key::wire("value")=>"A10"})
        .unwrap();
    let pivot = PIVOT.replace(
        r#""rows":"Region""#,
        r#""rows":"Region","labelFilter":"Region:endsWith:0""#,
    );
    let filtered = run(&file, &format!("[{pivot}]"));
    assert_eq!(
        cells(&filtered, "B6:B8"),
        [["10"], ["A10"], ["Grand Total"]]
    );
    let next = set(&filtered, r#""labelFilter":"Region:endsWith:1""#);
    assert_eq!(cells(&next, "B6:B6"), [["Grand Total"]]);
}

#[test]
fn numeric_label_filters_compare_values_in_the_saved_report() {
    let mut file = sales();
    for (row, size) in [(2, 5), (3, 10), (4, 100), (5, 9)] {
        let path = format!("/Sheet1/A{row}");
        file = file
            .set(&path, props! {Key::wire("value") => size})
            .unwrap();
    }
    let add = |filter: &str| {
        let pivot = PIVOT.replace(
            r#""rows":"Region""#,
            &format!(r#""rows":"Region","labelFilter":"Region:{filter}""#),
        );
        run(&file, &format!("[{pivot}]"))
    };
    let above = add("greaterThan:9");
    let labels = cells(&above, "B4:B12").concat();
    assert!(labels.iter().any(|v| v == "10") && labels.iter().any(|v| v == "100"));
    assert!(!labels.iter().any(|v| v == "5" || v == "9"), "{labels:?}");
    let equal = set(&above, r#""labelFilter":"Region:equals:10.0""#);
    let labels = cells(&equal, "B4:B12").concat();
    assert!(labels.iter().any(|v| v == "10"), "{labels:?}");
    assert!(!labels.iter().any(|v| v == "100"), "{labels:?}");
    let error = set::refused(&equal, r#""labelFilter":"Region:lessThan:50%""#);
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::UnsupportedProperty, Some("labelFilter"))
    );
}
