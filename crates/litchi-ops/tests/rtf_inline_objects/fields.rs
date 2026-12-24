//! Field types, their names and formats, and the results they show.

use super::{P, SOURCE, item, property};
use litchi_ops::{Code, NewNode, open_bytes};

#[test]
fn typed_fields_have_the_instruction_and_result_of_docx() {
    let file = open_bytes(SOURCE).unwrap();
    type Case<'a> = (&'a [(&'static str, &'static str)], &'a str, &'a str);
    let cases: [Case<'_>; 7] = [
        (&[("fieldType", "numpages")], "NUMPAGES", "1"),
        (
            &[("type", "mergefield"), ("name", "First Name")],
            r#"MERGEFIELD "First Name""#,
            "«First Name»",
        ),
        (
            &[("fieldType", "date"), ("format", r#"\@ "yyyy""#)],
            r#"DATE \@ "yyyy""#,
            "",
        ),
        (
            &[("type", "ref"), ("bookmark", "x"), ("hyperlink", "true")],
            r"REF x \h",
            "«x»",
        ),
        (
            &[("type", "seq"), ("identifier", "Figure"), ("text", "4")],
            "SEQ Figure",
            "4",
        ),
        (
            &[("type", "if"), ("condition", "1 = 1"), ("trueText", "y")],
            r#"IF 1 = 1 "y" """#,
            "",
        ),
        // The raw instruction wins over the type.
        (&[("code", "  A  B "), ("type", "page")], "A  B", ""),
    ];
    for (props, code, text) in cases {
        let commit = file.apply(item("field", props)).unwrap();
        let next = commit.file();
        assert_eq!(property(next, "/field[1]", "instruction"), code);
        let node = next.get("/field[1]").unwrap();
        assert_eq!(node.view().text().unwrap().unwrap_or_default(), text);
        assert_eq!(
            next.remove("/field[1]").unwrap().to_bytes().unwrap(),
            SOURCE
        );
    }
    let page = file.add(P, NewNode::wire("pagenum")).unwrap();
    assert_eq!(property(&page.file, "/field[1]", "instruction"), "PAGE");
}

#[test]
fn field_errors_name_the_key_as_typed() {
    let file = open_bytes(SOURCE).unwrap();
    type Case<'a> = (&'a [(&'static str, &'static str)], Code, &'a str);
    let cases: [Case<'_>; 5] = [
        (&[("TYPE", "nonsense")], Code::InvalidValue, "TYPE"),
        (&[("type", "mergefield")], Code::MissingProperty, "name"),
        (
            &[("type", "ref"), ("BookMark", " ")],
            Code::MissingProperty,
            "BookMark",
        ),
        (&[("Instr", " ")], Code::InvalidValue, "Instr"),
        (&[("text", "x")], Code::MissingProperty, "fieldType"),
    ];
    for (props, code, key) in cases {
        let error = file.apply(item("field", props)).unwrap_err();
        assert_eq!((error.code(), error.property_wire()), (code, Some(key)));
    }
}
