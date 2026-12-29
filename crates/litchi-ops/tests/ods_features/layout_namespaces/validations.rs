//! Existing validation definitions and their logical bindings.
use super::super::{Code, File, NewNode, prop};
use super::{Key, Must, OFFICENS, TABLENS, check, packed, part, props};

fn input(extra: &str, name: &str) -> String {
    format!(
        r#"<o:document-content xmlns:o="{OFFICENS}" xmlns:t="{TABLENS}" xmlns:x="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" {extra} o:version="1.3"><o:body><o:spreadsheet>
<t:content-validations><t:content-validation t:name="{name}" t:condition="of:cell-content-is-whole-number() and cell-content()&gt;100" t:allow-empty-cell="false" t:display-list="none" t:base-cell-address="S.A1">
<t:help-message t:title="Input" t:display="false"><x:p>Large only</x:p></t:help-message>
<t:error-message t:title="Error" t:display="false" t:message-type="warning"><x:p>Too small</x:p></t:error-message></t:content-validation></t:content-validations>
<t:table t:name="S"><t:table-row><t:table-cell t:content-validation-name="{name}"/><t:table-cell t:number-columns-repeated="3"/></t:table-row></t:table></o:spreadsheet></o:body></o:document-content>"#
    )
}

fn rule() -> NewNode<'static> {
    NewNode::wire("dataValidation")
        .prop(Key::wire("type"), "whole")
        .prop(Key::wire("operator"), "between")
        .prop(Key::wire("formula1"), "1")
        .prop(Key::wire("formula2"), "9")
}

fn original(file: &File) {
    for (key, expected) in [
        ("ref", "A1"),
        ("type", "whole"),
        ("operator", "greaterThan"),
        ("formula1", "100"),
        ("allowBlank", "false"),
        ("showInput", "false"),
        ("promptTitle", "Input"),
        ("prompt", "Large only"),
        ("showError", "false"),
        ("errorTitle", "Error"),
        ("error", "Too small"),
        ("errorStyle", "warning"),
        ("inCellDropdown", "false"),
    ] {
        assert_eq!(
            prop(file, "/S/dataValidation[1]", key).as_deref(),
            Some(expected),
            "{key}"
        );
    }
}

#[test]
fn existing_rules_keep_their_names_values_and_ownership() {
    for binding in ["", r#"xmlns:table="urn:other""#] {
        let xml = input(binding, "val1");
        let file = packed(&xml).must();
        assert_eq!(file.query("dataValidation").must().count(), 1);
        original(&file);
        let overlap = file.add("/S/A1", rule()).expect_err("A1 is already bound");
        assert_eq!(overlap.code(), Code::InvalidArgument);
        assert_eq!(overlap.property_wire(), Some("ref"));
        let added = file.add("/S/C1", rule()).must();
        assert_eq!(added.path.to_string(), "/sheet[1]/dataValidation[2]");
        let after = part(&added.file, "content.xml");
        check(&after);
        assert!(after.contains(r#"table:name="val2""#), "{after}");
        assert!(
            after.contains(r#"t:content-validation-name="val2""#),
            "{after}"
        );
        original(&added.file);
        assert_eq!(
            prop(&added.file, "/S/dataValidation[2]", "formula2").as_deref(),
            Some("9")
        );
        let updated = added
            .file
            .set(
                "/S/dataValidation[1]",
                props! {Key::wire("formula1")=>"200"},
            )
            .must();
        assert_eq!(
            prop(&updated, "/S/dataValidation[1]", "formula1").as_deref(),
            Some("200")
        );
        assert_eq!(
            prop(&updated, "/S/dataValidation[1]", "prompt").as_deref(),
            Some("Large only")
        );
        assert_eq!(
            prop(&updated, "/S/dataValidation[2]", "ref").as_deref(),
            Some("C1")
        );
        let removed = updated.remove("/S/dataValidation[2]").must();
        assert_eq!(removed.query("dataValidation").must().count(), 1);
        assert_eq!(part(&file, "content.xml"), xml);
    }
}

#[test]
fn overlaps_include_aliased_repeated_rows_and_cells() {
    let xml = input("", "v1")
        .replace(
            "<t:table-row>",
            "<t:table-row t:number-rows-repeated=\"3\">",
        )
        .replace(
            "<t:table-cell t:content-validation-name",
            "<t:table-cell t:number-columns-repeated=\"2\" t:content-validation-name",
        );
    let file = packed(&xml).must();
    for path in ["/S/A1", "/S/B2:C2", "/S/B3"] {
        let error = file
            .add(path, rule())
            .expect_err("existing binding must win");
        assert_eq!(error.code(), Code::InvalidArgument);
        assert_eq!(error.property_wire(), Some("ref"));
    }
    assert_eq!(
        prop(&file, "/S/dataValidation[1]", "ref").as_deref(),
        Some("A1:B3")
    );
}

#[test]
fn ambiguous_or_missing_rules_stop_the_edit() {
    let xml = input("", "val1");
    for bad in [
        xml.replace("t:name=\"val1\"", ""),
        xml.replace(
            "<t:table-cell t:content-validation-name",
            r#"<t:table-cell t:number-columns-repeated="16385" t:content-validation-name"#,
        ),
        xml.replace(
            "</t:content-validations>",
            r#"<t:content-validation t:name="val1"/></t:content-validations>"#,
        ),
        xml.replace(
            "t:content-validation-name=\"val1\"",
            "t:content-validation-name=\"missing\"",
        ),
    ] {
        let file = packed(&bad).must();
        let before = file.to_bytes().must();
        let e = file
            .add("/S/C1", rule())
            .expect_err("ambiguous bindings must be refused");
        assert_eq!(e.property_wire(), Some("ref"), "{e}");
        let e = file
            .add("/S", rule().prop(Key::wire("SqReF"), "C1"))
            .expect_err("unreadable validation");
        assert_eq!(e.property_wire(), Some("SqReF"));
        assert_eq!(file.to_bytes().must(), before);
    }
}

#[test]
fn changing_a_condition_keeps_foreign_attributes_and_message_markup() {
    let xml = input(r#"xmlns:table="urn:extension""#, "old")
        .replace(
            r#"t:name="old""#,
            r#"t:name="old" table:name='other' table:condition='keep'"#,
        )
        .replace("<t:help-message ", "<t:help-message table:title='extra' ");
    let file = packed(&xml).must();
    let changed = file
        .set(
            "/S/dataValidation[1]",
            props! {Key::wire("formula1")=>"200"},
        )
        .must();
    let result = part(&changed, "content.xml");
    check(&result);
    assert_eq!(result, xml.replace("&gt;100", "&gt;200"));
    let changed = changed
        .set(
            "/S/dataValidation[1]",
            props! { Key::wire("error")=>"Retry" },
        )
        .must();
    let result = part(&changed, "content.xml");
    check(&result);
    assert!(result.contains("table:condition='keep'"));
    assert!(result.contains("table:title='extra'"));
    assert_eq!(
        prop(&changed, "/S/dataValidation[1]", "error").as_deref(),
        Some("Retry")
    );
}

#[test]
fn relative_conditions_start_at_the_first_bound_cell() {
    let xml = input("", "v").replace("S.A1", "S.A3").replace(
        "<t:table-row>",
        r#"<t:table-row t:number-rows-repeated="5">"#,
    );
    let file = packed(&xml).must();
    let path = "/S/dataValidation[1]";
    for update in [
        props! { Key::wire("type") => "custom", Key::wire("formula1") => "B1>7" },
        props! { Key::wire("formula1") => "B1>7", Key::wire("type") => "custom" },
        props! { Key::wire("type") => "whole", Key::wire("formula1") => "B1" },
    ] {
        let changed = file.set(path, update).must();
        assert_eq!(prop(&changed, path, "ref").as_deref(), Some("A1:A5"));
        assert!(part(&changed, "content.xml").contains(r#"t:base-cell-address="S.A1""#));
    }
    for update in [
        props! { Key::wire("error") => "No" },
        props! { Key::wire("allowBlank") => true },
    ] {
        let changed = file.set(path, update).must();
        let xml = part(&changed, "content.xml");
        assert!(xml.contains(r#"t:base-cell-address="S.A3""#));
        assert!(xml.contains("cell-content()&gt;100"));
    }
}
