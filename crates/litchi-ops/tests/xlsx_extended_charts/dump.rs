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
