//! What the kinds of source values and formats become in a report.
use super::*;

/// A sheet Report, and the columns Region and Value on Sheet1. A value is in
/// the notation of a batch, and a date is a number with a format.
fn source(values: &[&str]) -> File {
    let mut commands = String::from(
        r#"[{"command":"add","parent":"/","type":"sheet","props":{"name":"Report"}},
        {"command":"set","path":"/Sheet1/A1","props":{"value":"Region"}},
        {"command":"set","path":"/Sheet1/B1","props":{"value":"Value"}}"#,
    );
    for (row, value) in (2..).zip(values) {
        commands.push_str(&format!(
            r#",{{"command":"set","path":"/Sheet1/A{row}","props":{{"value":"N"}}}}"#
        ));
        if !value.is_empty() {
            commands.push_str(&format!(
                r#",{{"command":"set","path":"/Sheet1/B{row}","props":{{"value":{value}}}}}"#
            ));
        }
    }
    commands.push(']');
    run(&litchi_ops::create(FileFormat::Xlsx).unwrap(), &commands)
}

const DATE: &str = r#"45200,"numFmt":"yyyy-mm-dd""#;

fn add(values: &str, rows: usize) -> String {
    format!(
        r#"[{{"command":"add","parent":"/Report","type":"pivottable","props":{{"source":"Sheet1!A1:B{rows}","rows":"Region","values":"{values}","position":"A1"}}}}]"#
    )
}

#[test]
fn dates_beside_numbers_are_declared_as_excel_declares_them() {
    let declared = |file: &File| {
        let cache = parts(file, "pivotCacheDefinition")
            .into_iter()
            .find(|name| name.ends_with(".xml"))
            .unwrap();
        let xml = part(file, &cache);
        let (_, field) = xml.split_once(r#"<cacheField name="Value""#).unwrap();
        let (_, items) = field.split_once("<sharedItems").unwrap();
        items.split_once('>').unwrap().0.trim().to_owned()
    };
    for (values, expected) in [
        (
            vec![DATE, "7"],
            r#"count="2" containsString="0" containsSemiMixedTypes="0" containsMixedTypes="1" containsDate="1""#,
        ),
        (
            vec![DATE, "7.5", "\"text\"", ""],
            r#"count="4" containsMixedTypes="1" containsDate="1" containsBlank="1""#,
        ),
        (
            vec!["7", "8"],
            r#"count="2" containsString="0" containsSemiMixedTypes="0" containsNumber="1" containsInteger="1""#,
        ),
    ] {
        let rows = values.len() + 1;
        let file = run(&source(&values), &add("Value:count", rows));
        assert_eq!(declared(&file), expected, "{values:?}");
    }
    // A number typed into a column of dates.
    let file = run(&source(&[DATE, DATE]), &add("Value:count", 3));
    let file = run(
        &file,
        r#"[{"command":"set","path":"/Sheet1/B3","props":{"value":7,"numFmt":"General"}}]"#,
    );
    let next = set(&file, r#""values":"Value:max""#);
    assert!(!declared(&next).contains("containsNumber"));
}

#[test]
fn booleans_count_but_are_no_numbers() {
    for (values, expected) in [
        (
            ["true", "false", "true"],
            ["0", "0", "0", "3", "#DIV/0!", "#DIV/0!", "0", "0"],
        ),
        (
            ["true", "5", "3"],
            ["8", "5", "2", "3", "4", "2", "3", "15"],
        ),
    ] {
        let functions = "Value:sum,Value:max,Value:countNums,Value:count,Value:avg,Value:var,Value:min,Value:product";
        let file = run(&source(&values), &add(functions, 4));
        assert_eq!(cells(&file, "B3:I3"), [expected]);
        let next = set(&file, r#""position":"A5""#);
        assert_eq!(cells(&next, "B7:I7"), [expected]);
    }
}

#[test]
fn a_grand_total_switched_on_later_has_its_own_caption() {
    let props = r#""source":"Sheet1!A1:E6","rows":"Region","values":"Price","position":"B2","grandTotals":"none""#;
    let first = format!(
        r#"[{{"command":"add","parent":"/Report","type":"pivottable","props":{{{props}}}}}]"#
    );
    let file = run(&sales(), &first);
    let single = set(
        &set(&file, r#""grandTotals":"both""#),
        r#""values":"Year:count""#,
    );
    let item = |props: &str| format!(r#"{{"command":"set","path":"{PATH}","props":{{{props}}}}}"#);
    let batch = run(
        &file,
        &format!(
            "[{},{}]",
            item(r#""grandTotals":"both""#),
            item(r#""values":"Year:count""#)
        ),
    );
    for file in [single, batch] {
        assert_eq!(cells(&file, "B5:C6"), [["West", "2"], ["Grand Total", "5"]]);
    }
}

#[test]
fn formats_given_by_hand_do_not_spread() {
    let file = run(&sales(), &format!("[{PIVOT}]"));
    for (at, format) in [
        ("B6", r#""fill":"FF0000""#),
        ("B5", r#""bold":true"#),
        ("C6", r#""fill":"FF0000""#),
        ("B6", r#""numFmt":"0.00""#),
        ("B6", r#""alignment.horizontal":"center""#),
    ] {
        let marked = run(
            &file,
            &format!(r#"[{{"command":"set","path":"/Report/{at}","props":{{{format}}}}}]"#),
        );
        let next = set(&marked, r#""values":"Price:max""#);
        let plain = set(&file, r#""values":"Price:max""#);
        for at in area("B2:E9").concat() {
            for key in ["fill", "bold", "numFmt", "alignment.horizontal"] {
                let path = format!("/Report/{at}");
                assert_eq!(
                    prop(&next, &path, key),
                    prop(&plain, &path, key),
                    "{format} {at} {key}"
                );
            }
        }
    }
}

#[test]
fn the_report_itself_is_no_source() {
    let file = run(&sales(), &format!("[{PIVOT}]"));
    let json = format!(
        r#"[{{"command":"set","path":"{PATH}","props":{{"source":"Report!B5:C8","rows":"Region","cols":"","filters":"","values":"2020","position":"J5"}}}}]"#
    );
    let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let error = file.apply(&items[0]).err().unwrap();
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::InvalidValue, Some("source"))
    );
}

#[test]
fn subtotals_set_with_new_fields_are_for_all_of_them() {
    let file = run(&sales(), &format!("[{PIVOT}]"));
    let next = set(
        &file,
        r#""rows":"Region,Channel,Units","cols":"","filters":"","subtotals":"off","layout":"tabular""#,
    );
    let shown = cells(&next, "B4:D20").concat();
    assert!(shown.contains(&"Online".to_owned()));
    assert!(
        !shown
            .iter()
            .any(|text| text.ends_with(" Total") && text != "Grand Total")
    );
    // With the present fields it is for the outer one, as before.
    let file = set(
        &file,
        r#""rows":"Region,Channel,Units","cols":"","filters":"","layout":"tabular""#,
    );
    let next = set(&file, r#""subtotals":"off","values":"Price:max""#);
    let shown = cells(&next, "B4:D20").concat();
    assert!(shown.contains(&"Online Total".to_owned()));
    assert!(!shown.contains(&"East Total".to_owned()));
}

#[test]
fn messages_name_the_field() {
    let file = run(&sales(), &format!("[{PIVOT}]"));
    for (props, key, field) in [
        (r#""rows":"Region,Nope""#, "rows", "Nope"),
        (r#""rows":"Region,Year""#, "rows", "Year"),
        (r#""source":"Sheet1!B1:E6""#, "source", "Region"),
        (r#""source":"Sheet1!A1:C6""#, "source", "Price"),
    ] {
        let json = format!(r#"[{{"command":"set","path":"{PATH}","props":{{{props}}}}}]"#);
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let error = file.apply(&items[0]).err().unwrap();
        assert_eq!(error.property_wire(), Some(key));
        assert!(
            error.message().starts_with(&format!("{field:?}: ")),
            "{error}"
        );
    }
}

/// The grand totals of a report with Region on the rows and Channel on the
/// columns, of the values 3, `other` and `other`.
fn corner(other: &str, values: &str) -> Vec<String> {
    let mut commands =
        String::from(r#"[{"command":"add","parent":"/","type":"sheet","props":{"name":"Report"}}"#);
    for (at, value) in [
        ("A1", r#""Region""#),
        ("B1", r#""Channel""#),
        ("C1", r#""Value""#),
        ("A2", r#""N""#),
        ("B2", r#""x""#),
        ("C2", "3"),
        ("A3", r#""S""#),
        ("B3", r#""x""#),
        ("C3", other),
        ("A4", r#""S""#),
        ("B4", r#""y""#),
        ("C4", other),
    ] {
        commands.push_str(&format!(
            r#",{{"command":"set","path":"/Sheet1/{at}","props":{{"value":{value}}}}}"#
        ));
    }
    commands.push_str(&format!(
        r#",{{"command":"add","parent":"/Report","type":"pivottable","props":{{"source":"Sheet1!A1:C4","rows":"Region","cols":"Channel","values":"{values}","position":"A1"}}}}]"#
    ));
    let file = run(&litchi_ops::create(FileFormat::Xlsx).unwrap(), &commands);
    let (row, area) = if values.contains(',') {
        (6, "F6:G6")
    } else {
        (5, "D5:D5")
    };
    assert_eq!(cells(&file, &format!("A{row}:A{row}")), [["Grand Total"]]);
    cells(&file, area).concat()
}

#[test]
fn totals_of_text_and_errors_are_those_of_excel() {
    let text = r#""text""#;
    assert_eq!(corner(text, "Value:count"), ["3"]);
    assert_eq!(corner(text, "Value:count,Value:sum"), ["3", "3"]);
    // Beside a minimum, maximum or product only rows with numbers are counted.
    assert_eq!(corner(text, "Value:count,Value:max"), ["1", "3"]);
    assert_eq!(corner(text, "Region:sum,Value:max"), ["", "3"]);
    let error = r##""#N/A","type":"error""##;
    assert_eq!(corner(error, "Value:count,Value:countNums"), ["3", "1"]);
    assert_eq!(corner(error, "Value:count,Value:sum"), ["#N/A", "#N/A"]);
}

#[test]
fn labels_of_logical_values_are_text() {
    let file = run(
        &source(&["true"]),
        &add("Value:count", 2).replace(r#""rows":"Region""#, r#""rows":"Value""#),
    );
    assert_eq!(cells(&file, "A2:A2"), [["TRUE"]]);
    assert_eq!(
        prop(&file, "/Report/A2", "type").as_deref(),
        Some("SharedString")
    );
}

#[test]
fn automatic_label_order_follows_excel_across_error_and_date_types() {
    let labels = [
        r##""#REF!","type":"error""##,
        r##""#NULL!","type":"error""##,
        r##""#DIV/0!","type":"error""##,
        r##""#VALUE!","type":"error""##,
        r##""#NAME?","type":"error""##,
        r##""#NUM!","type":"error""##,
        r##""#N/A","type":"error""##,
        "true",
        DATE,
        "5",
        r#""X""#,
        "",
    ];
    let input = run(
        &source(&labels),
        &add("Region:count", labels.len() + 1).replace(r#""rows":"Region""#, r#""rows":"Value""#),
    );
    let asc = set(&input, r#""sort":"asc""#);
    assert_eq!(
        cells(&asc, "A2:A10").concat(),
        [
            "5", "X", "TRUE", "#N/A", "#NUM!", "#NAME?", "#REF!", "#VALUE!", "#DIV/0!"
        ]
    );
    assert_eq!(cells(&asc, "A11:A11"), [["#NULL!"]]);
    assert_eq!(cells(&asc, "A13:A13"), [["(blank)"]]);
    let desc = set(&asc, r#""sort":"locale-desc""#);
    assert_eq!(
        cells(&desc, "A2:A13"),
        cells(&asc, "A2:A13").into_iter().rev().collect::<Vec<_>>()
    );
}
