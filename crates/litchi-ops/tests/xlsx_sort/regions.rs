//! Tables and rules with several areas around the sorted rows.
use super::*;

fn with_table(total: bool) -> File {
    let rows: String = [
        ("Name", "Price"),
        ("pear", "3"),
        ("apple", "1"),
        ("fig", "2"),
    ]
    .iter()
    .zip(1..)
    .map(|((name, price), r)| {
        let price = if r == 1 {
            format!(r#"<c r="B1" t="str"><v>{price}</v></c>"#)
        } else {
            format!(r#"<c r="B{r}"><v>{price}</v></c>"#)
        };
        format!(r#"<row r="{r}"><c r="A{r}" t="str"><v>{name}</v></c>{price}</row>"#)
    })
    .collect();
    let mut table = NewNode::wire("table").prop(Key::wire("ref"), "A1:B4");
    if total {
        table = table
            .prop(Key::wire("totalRow"), true)
            .prop(Key::wire("totalsRowFunction"), "none,sum");
    }
    sheet(&rows, "").add("/Sheet1", table).unwrap().file
}

fn column(file: &File, rows: std::ops::RangeInclusive<u32>) -> Vec<String> {
    rows.map(|r| read(file, &format!("/Sheet1/A{r}"), "value").unwrap_or_default())
        .collect()
}

#[test]
fn a_new_table_keeps_its_header_and_totals_in_place() {
    for total in [false, true] {
        let file = with_table(total);
        let last = 4 + u32::from(total);
        let before = column(&file, 1..=last);
        let sorted = file.apply(set("/Sheet1/A2:B4", "A")).unwrap().into_file();
        let mut expected = before.clone();
        expected[1..4].sort();
        assert_eq!(column(&sorted, 1..=last), expected);
        assert_eq!(
            read(&sorted, "/Sheet1/B5", "formula"),
            read(&file, "/Sheet1/B5", "formula")
        );
        // Any other selection would move the header or the totals row.
        for path in ["/Sheet1", "/Sheet1/A1:B4", "/Sheet1/A2:B5", "/Sheet1/A3:B4"] {
            let error = file.apply(set(path, "A")).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{path}: {error}");
            assert_eq!(error.property_wire(), Some("SoRt"));
            assert!(error.message().contains("A2:B4"), "{path}: {error}");
        }
        let header = file.set(
            "/Sheet1",
            props! {Key::wire("sort")=>"A",Key::wire("sortHeader")=>true},
        );
        if total {
            assert!(header.unwrap_err().message().contains("A2:B4"));
        } else {
            assert_eq!(column(&header.unwrap(), 1..=last), expected);
        }
    }
}

#[test]
fn a_conditional_format_over_several_areas_stays_as_it_is() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/xlsx/conditional_fmt_origin.xlsx"
    ))
    .unwrap();
    let rule = |file: &File| {
        let text = xml(file);
        let start = text.find("<conditionalFormatting").unwrap();
        let end = text.find("</conditionalFormatting>").unwrap();
        text[start..end].to_owned()
    };
    for path in ["/sheet[1]/B3:G5", "/sheet[1]/B1:G5"] {
        let sorted = file.apply(set(path, "B desc")).unwrap().into_file();
        assert_ne!(xml(&sorted), xml(&file));
        assert_eq!(rule(&sorted), rule(&file));
    }
}

#[test]
fn a_split_validation_keeps_the_cell_its_formula_counts_from() {
    let rows = r#"<row r="1"><c r="A1"><v>3</v></c><c r="B1"><v>1</v></c></row><row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row>"#;
    let rule = |areas: &str, formula: &str| {
        sheet(
            rows,
            &format!(
                r#"<dataValidations count="1"><dataValidation type="custom" sqref="{areas}"><formula1>{formula}</formula1></dataValidation></dataValidations>"#
            ),
        )
    };
    let moved = |file: File| {
        let text = xml(&file.apply(set("/Sheet1/A1:A3", "A")).unwrap().into_file());
        let start = text.find("sqref=").unwrap();
        text[start..text.find("</formula1>").unwrap()].to_owned()
    };
    // Row 1 goes to row 3, row 2 to row 1 and row 3 to row 2.
    assert_eq!(
        moved(rule("A1 A3", "A1&gt;0")),
        r#"sqref="A2 A3"><formula1>A2&gt;0"#
    );
    assert_eq!(
        moved(rule("A1 A3", "SUM((A1,B1))")),
        r#"sqref="A2 A3"><formula1>SUM((A2,B2))"#
    );
    // The areas trade places, but the box around them starts at A1 again.
    assert_eq!(
        moved(rule("A1:A2", "A1&gt;0")),
        r#"sqref="A1 A3"><formula1>A1&gt;0"#
    );
    // Column B stays, so no area starts at the corner of the new box.
    let split = rule("A1:B1", "A1&gt;0");
    let error = split.apply(set("/Sheet1/A1:A3", "A")).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty, "{error}");
    assert_eq!(error.property_wire(), Some("SoRt"));
    assert!(error.message().contains("validation"), "{error}");
    // An absolute formula reads the same from every cell.
    assert_eq!(
        moved(rule("A1:B1", "$A$1&gt;0")),
        r#"sqref="B1 A3"><formula1>$A$1&gt;0"#
    );
}
