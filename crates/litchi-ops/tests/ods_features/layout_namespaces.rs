//! Expanded names in worksheet layout edits.
use super::{Must, part, props, structure::packed};
use litchi_odf_common::namespace::{OFFICENS, STYLENS, TABLENS};
use litchi_ops::Key;
use quick_xml::{NsReader, events::Event, name::ResolveResult};

fn check(xml: &str) {
    let mut reader = NsReader::from_str(xml);
    loop {
        let (ns, event) = reader.read_resolved_event().unwrap();
        assert!(!matches!(ns, ResolveResult::Unknown(_)), "{xml}");
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let mut seen = std::collections::HashSet::new();
                for attr in tag.attributes() {
                    let key = attr.unwrap().key;
                    if key.as_namespace_binding().is_some() {
                        continue;
                    }
                    let (ns, name) = reader.resolver().resolve_attribute(key);
                    assert!(!matches!(ns, ResolveResult::Unknown(_)), "{xml}");
                    assert!(seen.insert((ns, name)), "{xml}");
                }
            },
            Event::Eof => return,
            _ => {},
        }
    }
}

#[test]
fn missing_columns_inherit_the_sheet_prefix() {
    for extra in ["", r#"xmlns:table="urn:extension""#] {
        let xml = format!(
            r#"<o:document-content xmlns:o="{OFFICENS}" o:version="1.3"><o:body><o:spreadsheet><t:table xmlns:t="{TABLENS}" {extra} t:name="S"><t:table-row/></t:table></o:spreadsheet></o:body></o:document-content>"#
        );
        let out = packed(&xml)
            .must()
            .set("/S/col[B]", props! {Key::wire("width") => "13mm"})
            .must();
        let xml = part(&out, "content.xml");
        check(&xml);
        assert_eq!(xml.matches("<t:table-column ").count(), 2, "{xml}");
        assert!(xml.contains("t:style-name="), "{xml}");
    }
}

#[test]
fn split_runs_keep_local_bindings_and_foreign_attributes() {
    let xml = format!(
        r#"<office:document-content xmlns:office="{OFFICENS}" xmlns:table="{TABLENS}" office:version="1.3"><office:automatic-styles>
<s:style xmlns:s="{STYLENS}" s:name="C" s:family="table-column"><s:table-column-properties xmlns:style="urn:other" style:column-width='old' s:column-width="1cm"/></s:style>
</office:automatic-styles><office:body><office:spreadsheet>
<t:table xmlns:t="{TABLENS}" xmlns:table="urn:other" t:name="S" table:protected='other' t:protected="false">
<t:table-column t:number-columns-repeated="5" t:style-name="C"/>
<t:table-row xmlns:r="{TABLENS}" r:number-rows-repeated="4" r:visibility="visible" table:visibility='keep'><t:table-cell/></t:table-row>
</t:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let file = packed(&xml).must();
    for (path, key, value, fragment) in [
        ("/S/col[B]", "width", "13mm", r#"s:column-width="1.3cm""#),
        ("/S/row[2]", "hidden", "true", r#"r:visibility="collapse""#),
        ("/S", "protect", "true", r#"t:protected="true""#),
    ] {
        let changed = file.set(path, props! {Key::wire(key) => value}).must();
        let result = part(&changed, "content.xml");
        check(&result);
        for expected in [
            fragment,
            "table:protected='other'",
            "table:visibility='keep'",
            "style:column-width='old'",
        ] {
            assert!(result.contains(expected), "{result}");
        }
        assert_eq!(
            changed.to_bytes().must(),
            changed
                .set(path, props! {Key::wire(key) => value})
                .must()
                .to_bytes()
                .must()
        );
    }
}

#[test]
fn validation_replaces_the_aliased_binding_of_just_one_cell() {
    let xml = format!(
        r#"<office:document-content xmlns:office="{OFFICENS}" xmlns:table="{TABLENS}" office:version="1.3"><office:body><office:spreadsheet><table:content-validations><table:content-validation table:name="previous"/></table:content-validations><table:table table:name="S"><t:table-row xmlns:t="{TABLENS}" xmlns:table="urn:other"><t:table-cell t:number-columns-repeated="4" t:content-validation-name="previous" table:content-validation-name='keep'/></t:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let changed = packed(&xml)
        .must()
        .set(
            "/S/dataValidation[1]",
            props! {Key::wire("ref")=>"A1 C1:D1"},
        )
        .must();
    let xml = part(&changed, "content.xml");
    check(&xml);
    assert_eq!(
        xml.matches("table:content-validation-name='keep'").count(),
        3,
        "{xml}"
    );
    assert_eq!(
        xml.matches(r#"t:content-validation-name="previous""#)
            .count(),
        2,
        "{xml}"
    );
    assert_eq!(
        super::prop(&changed, "/S/dataValidation[1]", "ref").as_deref(),
        Some("A1 C1:D1")
    );
}

#[test]
fn validation_definitions_use_the_table_namespace_even_under_a_rebinding() {
    for root in [true, false] {
        let shadow = r#"xmlns:table="urn:foreign" xmlns:of="urn:foreign-formula""#;
        let (doc, parent) = if root { (shadow, "") } else { ("", shadow) };
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICENS}" xmlns:t="{TABLENS}" {doc} office:version="1.3"><office:body><office:spreadsheet {parent}><t:table t:name="S"><t:table-row t:number-rows-repeated="3"><t:table-cell t:number-columns-repeated="4"/></t:table-row></t:table></office:spreadsheet></office:body></office:document-content>"#
        );
        let mut file = packed(&xml).must();
        for (index, range) in [(1, "B2:C2"), (2, "A1")] {
            file = file
                .add(
                    format!("/S/{range}").as_str(),
                    super::NewNode::wire("dataValidation")
                        .prop(Key::wire("type"), "whole")
                        .prop(Key::wire("operator"), "between")
                        .prop(Key::wire("formula1"), "1")
                        .prop(Key::wire("formula2"), "9"),
                )
                .must()
                .file;
            let xml = part(&file, "content.xml");
            assert!(
                xml.contains(&format!(
                    r#"xmlns:of="{}""#,
                    litchi_odf_common::namespace::OFNS
                )),
                "{xml}"
            );
            check(&xml);
            let path = format!("/S/dataValidation[{index}]");
            assert_eq!(super::prop(&file, &path, "ref").as_deref(), Some(range));
            assert_eq!(super::prop(&file, &path, "formula2").as_deref(), Some("9"));
            file = file
                .set(&path, props! { Key::wire("formula2") => "17" })
                .must();
            assert_eq!(super::prop(&file, &path, "formula2").as_deref(), Some("17"));
        }
    }
}

#[test]
fn removing_a_validation_keeps_another_sheets_aliased_binding() {
    let definition = r#"<table:content-validations><table:content-validation table:name="Shared" table:condition="of:cell-content-is-whole-number()"/></table:content-validations>"#;
    let row = r#"<table:table-row><table:table-cell table:content-validation-name="Shared"/></table:table-row>"#;
    let base = super::structure::input("", definition, row, "", "");
    let xml = part(&base,"content.xml").replace("<table:table-row/>", &format!(r#"<table:table-row><t:table-cell xmlns:t="{TABLENS}" xmlns:table="urn:other" t:content-validation-name='Shared'/></table:table-row>"#));
    let file = packed(&xml).must();
    let result = file.remove("/S/dataValidation[1]").must();
    assert_eq!(
        super::prop(&result, "/Other/dataValidation[1]", "ref").as_deref(),
        Some("A1")
    );
}

#[path = "layout_namespaces/validations.rs"]
mod validations;

#[test]
fn an_existing_filter_keeps_its_range_and_name_under_a_rebinding() {
    let xml = format!(
        r#"<o:document-content xmlns:o="{OFFICENS}" xmlns:t="{TABLENS}" xmlns:table="urn:other" o:version="1.3"><o:body><o:spreadsheet>
<t:table t:name="S"><t:table-row><t:table-cell/></t:table-row></t:table>
<t:database-ranges><t:database-range t:name="Sales" t:display-filter-buttons="true" t:target-range-address="S.A1:S.D6" table:target-range-address='keep'/></t:database-ranges>
</o:spreadsheet></o:body></o:document-content>"#
    );
    let file = packed(&xml).must();
    let path = "/S/autofilter";
    assert_eq!(super::prop(&file, path, "range").as_deref(), Some("A1:D6"));
    let file = file.set(path, props! {Key::wire("range")=>"A1:B3"}).must();
    let xml = part(&file, "content.xml");
    check(&xml);
    assert_eq!(xml.matches(":database-range ").count(), 1);
    assert!(xml.contains(r#"t:name="Sales""#) && xml.contains("table:target-range-address='keep'"));
    assert_eq!(super::prop(&file, path, "range").as_deref(), Some("A1:B3"));
}
#[test]
fn page_breaks_cannot_drop_locally_rebound_dimensions() {
    let xml = format!(
        r#"<o:document-content xmlns:o="{OFFICENS}" xmlns:t="{TABLENS}" xmlns:s="{STYLENS}" o:version="1.3"><o:automatic-styles>
<s:style xmlns:style="urn:foreign" s:name="r" s:family="table-row"><s:table-row-properties s:row-height="1cm"/></s:style>
<s:style xmlns:style="urn:foreign" s:name="c" s:family="table-column"><s:table-column-properties s:column-width="2cm"/></s:style>
</o:automatic-styles><o:body><o:spreadsheet><t:table t:name="S"><t:table-column xmlns:table="urn:foreign" t:number-columns-repeated="5" t:style-name="c"/><t:table-row xmlns:table="urn:foreign" t:number-rows-repeated="3" t:style-name="r"><t:table-cell/></t:table-row></t:table></o:spreadsheet></o:body></o:document-content>"#
    );
    let file = packed(&xml).must();
    for (kind, key) in [("rowbreak", "row"), ("colbreak", "col")] {
        let error = file
            .add("/S", super::NewNode::wire(kind).prop(Key::wire(key), 2))
            .expect_err("cannot safely copy the original layout");
        assert!(
            error.message().contains("unbound ODS prefix 'table'"),
            "{error}"
        );
        assert_eq!(part(&file, "content.xml"), xml);
    }
}

#[test]
fn existing_breaks_on_aliased_runs_stay_in_the_plan() {
    let xml = format!(
        r#"<o:document-content xmlns:o="{OFFICENS}" xmlns:t="{TABLENS}" xmlns:style="{STYLENS}" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" o:version="1.3"><o:automatic-styles>
<style:style style:name="r" style:family="table-row"><style:table-row-properties style:row-height="1cm" fo:break-before="page"/></style:style>
</o:automatic-styles><o:body><o:spreadsheet><t:table t:name="S"><t:table-row t:number-rows-repeated="3"><t:table-cell/></t:table-row><t:table-row t:style-name="r"><t:table-cell/></t:table-row></t:table></o:spreadsheet></o:body></o:document-content>"#
    );
    let file = packed(&xml).must();
    assert_eq!(file.query("rowbreak").must().count(), 1);
    let changed = file
        .add(
            "/S",
            super::NewNode::wire("rowbreak").prop(Key::wire("row"), 2),
        )
        .must()
        .file;
    assert_eq!(changed.query("rowbreak").must().count(), 2);
    assert!(part(&changed, "content.xml").contains(r#"t:style-name="r""#));
}

#[test]
fn break_styles_keep_property_prefixes_declared_on_the_source_style() {
    let xml = format!(
        r#"<office:document-content xmlns:office="{OFFICENS}" xmlns:style="{STYLENS}" xmlns:table="{TABLENS}" office:version="1.3"><office:automatic-styles>
<q:style xmlns:q="{STYLENS}" q:name="r" q:family="table-row"><q:table-row-properties q:row-height="1cm"/></q:style>
<q:style xmlns:q="{STYLENS}" xmlns:ext="urn:extra" q:name="c" q:family="table-column"><q:table-column-properties q:column-width="2cm" ext:flag="keep"/></q:style>
</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-column table:style-name="c" table:number-columns-repeated="5"/><table:table-row table:style-name="r" table:number-rows-repeated="4"><table:table-cell/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let file = packed(&xml).must();
    for (kind, key, size) in [
        ("rowbreak", "row", r#"q:row-height="1cm""#),
        ("colbreak", "col", r#"q:column-width="2cm""#),
    ] {
        let changed = file
            .add("/S", super::NewNode::wire(kind).prop(Key::wire(key), 2))
            .must()
            .file;
        let xml = part(&changed, "content.xml");
        check(&xml);
        assert_eq!(xml.matches(size).count(), 2);
        if key == "col" {
            assert_eq!(xml.matches(r#"ext:flag="keep""#).count(), 2);
        }
        let removed = changed.remove(&format!("/S/{kind}[1]")).must();
        let xml = part(&removed, "content.xml");
        check(&xml);
        assert_eq!(xml.matches(size).count(), 2);
    }
}

#[test]
fn removing_the_only_break_property_drops_its_local_binding_too() {
    let xml = format!(
        r#"<office:document-content xmlns:office="{OFFICENS}" xmlns:table="{TABLENS}" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="S"><table:table-column table:number-columns-repeated="4"/><table:table-row table:number-rows-repeated="4"><table:table-cell/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let file = packed(&xml).must();
    for (kind, key) in [("rowbreak", "row"), ("colbreak", "col")] {
        let added = file
            .add("/S", super::NewNode::wire(kind).prop(Key::wire(key), 2))
            .must();
        let result = added.file.remove(&added.path.to_string()).must();
        let xml = part(&result, "content.xml");
        check(&xml);
        assert!(!xml.contains("Litchi_Break_"), "{xml}");
    }
}
