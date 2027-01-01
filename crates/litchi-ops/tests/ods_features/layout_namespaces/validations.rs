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
fn a_bad_binding_does_not_prevent_other_validation_edits() {
    let xml = input("", "val1");
    let other_sheet = r#"<t:table t:name="Other"><t:table-row><t:table-cell t:content-validation-name="val2"/></t:table-row></t:table>"#;
    let sibling = r#"<t:content-validation t:name="other"/>"#;
    for (source, preserved) in [
        (
            xml.replace(
                "</o:spreadsheet>",
                &format!("{other_sheet}</o:spreadsheet>"),
            ),
            other_sheet,
        ),
        (
            xml.replace(
                "<t:table-cell t:number-columns",
                r#"<t:table-cell t:content-validation-name="gone"/><t:table-cell t:number-columns"#,
            ),
            r#"t:content-validation-name="gone""#,
        ),
        (
            xml.replace(
                "<t:table-cell t:number-columns",
                r#"<t:table-cell t:content-validation-name=""/><t:table-cell t:number-columns"#,
            ),
            r#"t:content-validation-name="""#,
        ),
        (
            xml.replace(
                "</t:content-validations>",
                "<t:content-validation/></t:content-validations>",
            ),
            "<t:content-validation/>",
        ),
        (
            xml.replace(
                "</t:content-validations>",
                &format!("{sibling}{sibling}</t:content-validations>"),
            ),
            sibling,
        ),
    ] {
        let file = packed(&source).must();
        let path = "/S/dataValidation[1]";
        let added = file.add("/S/C1", rule()).must();
        assert_eq!(
            prop(&added.file, &added.path.to_string(), "ref").as_deref(),
            Some("C1")
        );
        if preserved == other_sheet {
            assert!(part(&added.file, "content.xml").contains(r#"table:name="val3""#));
        }
        for edited in [
            added.file,
            file.set(path, props! { Key::wire("formula1")=>"3" }).must(),
            file.set(path, props! { Key::wire("ref")=>"D1" }).must(),
            file.remove(path).must(),
        ] {
            let result = part(&edited, "content.xml");
            check(&result);
            assert_eq!(
                result.matches(preserved).count(),
                source.matches(preserved).count(),
                "{result}"
            );
        }
    }
}

#[test]
fn a_dangling_name_is_reserved_even_without_a_rule_block() {
    let mut xml = input("", "val1");
    let start = xml.find("<t:content-validations>").unwrap();
    let end = xml.find("<t:table ").unwrap();
    xml.replace_range(start..end, "");
    let added = packed(&xml).must().add("/S/C1", rule()).must();
    assert!(part(&added.file, "content.xml").contains(r#"table:name="val2""#));
    assert_eq!(
        prop(&added.file, "/S/dataValidation[1]", "ref").as_deref(),
        Some("C1")
    );
}

#[test]
fn validation_edits_follow_the_owning_block_and_catalog_order() {
    let xml = input("", "val1")
        .replace("<t:table ", r#"<t:content-validations><t:content-validation t:name="val2"/></t:content-validations><t:table "#)
        .replace("<t:table-cell t:number-columns", r#"<t:table-cell t:content-validation-name="val2"/><t:table-cell t:number-columns"#);
    let file = packed(&xml).must();
    let added = file.add("/S/C1", rule()).must();
    assert_eq!(added.path.to_string(), "/sheet[1]/dataValidation[3]");
    assert_eq!(
        prop(&added.file, "/S/dataValidation[3]", "ref").as_deref(),
        Some("C1")
    );
    let path = "/S/dataValidation[2]";
    let edited = file
        .set(path, props! { Key::wire("error")=>"Retry" })
        .must();
    assert_eq!(prop(&edited, path, "error").as_deref(), Some("Retry"));
    let removed = file.remove(path).must();
    original(&removed);
    assert_eq!(
        part(&removed, "content.xml")
            .matches("<t:content-validations>")
            .count(),
        1
    );
}

#[test]
fn duplicate_definitions_only_block_edits_of_the_ambiguous_rule() {
    let xml = input("", "val1").replace(
        "</t:content-validations>",
        r#"<t:content-validation t:name="val1"/></t:content-validations>"#,
    );
    let file = packed(&xml).must();
    let added = file.add("/S/C1", rule()).must();
    assert_eq!(
        prop(&added.file, "/S/dataValidation[3]", "ref").as_deref(),
        Some("C1")
    );
    let path = "/S/dataValidation[1]";
    assert!(file.set(path, props! {Key::wire("ref")=>"D1"}).is_err());
    assert!(file.remove(path).is_err());
    assert_eq!(part(&file, "content.xml"), xml);
}

#[test]
fn oversized_validation_spans_still_name_the_reference() {
    let xml = input("", "val1").replace(
        "<t:table-cell t:content-validation-name",
        r#"<t:table-cell t:number-columns-repeated="16385" t:content-validation-name"#,
    );
    let file = packed(&xml).must();
    let e = file
        .add("/S", rule().prop(Key::wire("SqReF"), "C1"))
        .expect_err("oversized validation");
    assert_eq!(e.property_wire(), Some("SqReF"));
    assert_eq!(part(&file, "content.xml"), xml);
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

#[test]
fn replacing_a_condition_accepts_space_between_producer_attributes() {
    let xml = input("", "v").replace("t:name=\"v\" t:condition", "t:name=\"v\"  t:condition");
    let file = packed(&xml).must();
    let path = "/S/dataValidation[1]";
    let changed = file
        .set(path, props! { Key::wire("formula1")=>"200" })
        .must();
    check(&part(&changed, "content.xml"));
    assert_eq!(prop(&changed, path, "formula1").as_deref(), Some("200"));
}

#[test]
fn a_byte_order_mark_counts_towards_sheet_feature_source_offsets() {
    for prologue in ["", "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n"] {
        let xml = format!("\u{feff}{prologue}{}", input("", "条件"));
        let file = packed(&xml).must();
        original(&file);
        let updated = file
            .set(
                "/S/dataValidation[1]",
                props! {Key::wire("formula1")=>"200"},
            )
            .must();
        let after = part(&updated, "content.xml");
        assert_eq!(after, xml.replace("&gt;100", "&gt;200"));
    }
}
