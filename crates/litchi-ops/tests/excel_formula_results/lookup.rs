use super::{book, cached, set};

#[test]
fn lookup_uses_both_vectors_and_offset_follows_an_absolute_name() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c>
    <c r="D1"><f>LOOKUP(5,A1:A12,B1:B12)</f><v>2</v></c>
    <c r="E1"><f>SUM(OFFSET(Alias,1,0,2,2))</f><v>0</v></c></row>"#,
        "",
        r#"<definedName name="Origin">Sheet1!$A$1</definedName><definedName name="Alias">Origin</definedName>"#,
    );
    for (at, lookup, offset) in [
        ("Z9", true, true),
        ("B1", false, true),
        ("B3", false, false),
        ("A12", false, true),
    ] {
        let out = set(&f, &format!("/Sheet1/{at}"));
        assert_eq!(cached(&out, "/Sheet1/D1").is_some(), lookup, "{at}");
        assert_eq!(cached(&out, "/Sheet1/E1").is_some(), offset, "{at}");
    }
}

#[test]
fn sheet_skipping_checks_every_input_even_in_the_last_formula() {
    let f = book(
        r#"<row r="1"><c r="A1"><v>1</v></c></row>"#,
        r#"<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>SUM(A1:A1)</f><v>3</v></c>
        <c r="C1"><f>ROUND(A1*Rate,2)</f><v>3</v></c></row>
        <row r="2"><c r="B2"><f>SUM(A2:A2)</f><v>0</v></c>
        <c r="C2"><f>ROUND(A1*Sheet1!A1,2)</f><v>3</v></c></row>"#,
        r#"<definedName name="Rate">Sheet1!$A$1</definedName>"#,
    );
    let far = set(&f, "/Notes/A1");
    let near = set(&f, "/Sheet1/A1");
    for addr in ["/Other/C1", "/Other/C2"] {
        assert!(cached(&far, addr).is_some());
        assert_eq!(cached(&near, addr), None);
    }
    assert_eq!(cached(&near, "/Other/B1").as_deref(), Some("3"));
}
