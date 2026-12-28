//! Chart replay stays within the remaining budget of the workbook.
use super::source::{PART, alter, example};
use super::*;
const DRAWING: &str = "/xl/drawings/drawing1.xml";

#[test]
fn charts_cannot_displace_validations() {
    let file = alter(&example(), "/xl/worksheets/sheet1.xml", |s| {
        use std::fmt::Write as _;
        let mut rules = String::from(r#"<dataValidations count="900">"#);
        for i in 1..=900 {
            write!(rules, r#"<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="D{i}"><formula1>&quot;a,b,c{}&quot;</formula1></dataValidation>"#, i-1).unwrap();
        }
        rules.push_str("</dataValidations><drawing ");
        s.replace("<drawing ", &rules)
    });
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("dataValidation"))
            .count(),
        900
    );
    for w in dump.warnings() {
        if w.message().contains("skipped charts") {
            assert!(w.message().contains("/sheet[1]/chart[1]"));
        }
    }
}

#[test]
fn rejected_chart_markup_still_consumes_the_workbook_budget() {
    let two = example()
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), "funnel")
                .prop(Key::wire("data"), "B:5,4,3"),
        )
        .unwrap()
        .file;
    let many = alter(&two, DRAWING, |s| {
        let start = s.find("<xdr:twoCellAnchor").unwrap();
        let end = s.find("</xdr:twoCellAnchor>").unwrap() + "</xdr:twoCellAnchor>".len();
        s.replace(&s[start..end], &s[start..end].repeat(5))
    });
    let oversized = alter(&many, PART, |s| {
        format!("{s}<!--{}-->", "x".repeat(1024 * 1024))
    });
    let dump = oversized.dump().unwrap();
    assert!(
        !dump
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("chart"))
    );
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("/sheet[1]") && w.message().contains("6"))
    );
}

#[test]
fn unrepresentable_frame_and_companion_changes_warn() {
    for format in [
        FileFormat::Xlsx,
        #[cfg(feature = "xlsb")]
        FileFormat::Xlsb,
    ] {
        let file = create(format)
            .unwrap()
            .add(
                "/Sheet1",
                NewNode::wire("chart")
                    .prop(Key::wire("chartType"), "funnel")
                    .prop(Key::wire("data"), "A:3,2,1")
                    .prop(Key::wire("title"), "Sales"),
            )
            .unwrap()
            .file;
        assert!(
            file.dump()
                .unwrap()
                .items()
                .iter()
                .any(|i| i.kind.as_deref() == Some("chart"))
        );
        for (name, from, to) in [
            (DRAWING, r#"name="Sales""#, r#"name="Sales" hidden="1""#),
            (
                DRAWING,
                r#"name="Sales""#,
                r#"name="Sales" descr="alternative""#,
            ),
            (DRAWING, r#"name="Sales""#, r#"name="Sales" title="other""#),
            (
                DRAWING,
                "<xdr:twoCellAnchor ",
                r#"<xdr:twoCellAnchor editAs="absolute" "#,
            ),
            ("/xl/charts/style1.xml", "id=\"410", "id=\"411"),
            ("/xl/charts/colors1.xml", "id=\"10", "id=\"11"),
        ] {
            let changed = alter(&file, name, |s| s.replacen(from, to, 1));
            let dump = changed.dump().unwrap();
            assert!(
                !dump
                    .items()
                    .iter()
                    .any(|i| i.kind.as_deref() == Some("chart")),
                "{name} {to}"
            );
            assert!(
                dump.warnings()
                    .iter()
                    .any(|w| w.message().contains("/sheet[1]"))
            );
        }
    }
}

#[test]
fn shared_chart_larger_than_the_remaining_budget_is_not_expanded() {
    let file = alter(&example(), DRAWING, |s| {
        let start = s.find("<xdr:twoCellAnchor").unwrap();
        let end = s.find("</xdr:twoCellAnchor>").unwrap() + "</xdr:twoCellAnchor>".len();
        s.replace(&s[start..end], &s[start..end].repeat(1025))
    });
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("chart"))
    );
    assert!(dump.warnings().iter().any(|w| w.message().contains("1025")));
}
