//! Chart replay stays within the remaining budget of the workbook.
use super::source::{alter, example};

#[test]
fn charts_cannot_displace_validations() {
    let file = alter(&example(), "/xl/worksheets/sheet1.xml", |s| {
        use std::fmt::Write as _;
        let mut rules = String::from(r#"<dataValidations count="900">"#);
        for i in 1..=900 {
            write!(rules,r#"<dataValidation type="list" sqref="D{i}"><formula1>"a,b,c{i}"</formula1></dataValidation>"#).unwrap();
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
