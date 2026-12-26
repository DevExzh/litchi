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
        let cleared = set(&changed, r#""labelFilter":"","topN":"3","sort":"asc""#);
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
