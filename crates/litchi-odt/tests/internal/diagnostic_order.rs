//! A fresh hash seed must not change which invalid XML name is reported.
use crate::variable_declaration::Part;

fn check(error: litchi_core::Error) {
    let message = error.to_string();
    assert!(
        message.contains("aaa") && !message.contains("zzz"),
        "{message}"
    );
}

#[test]
fn unclosed_ranges_name_the_smallest_id() {
    let xml = r#"<o:text xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
        <t:tracked-changes>
            <t:changed-region t:id="zzz"><t:insertion><o:change-info/></t:insertion></t:changed-region>
            <t:changed-region t:id="aaa"><t:insertion><o:change-info/></t:insertion></t:changed-region>
        </t:tracked-changes>
        <t:p>
            <t:toc-mark-start t:id="zzz"/><t:toc-mark-start t:id="aaa"/>
            <t:reference-mark-start t:name="zzz"/><t:reference-mark-start t:name="aaa"/>
            <t:change-start t:change-id="zzz"/><t:change-start t:change-id="aaa"/>
        </t:p></o:text>"#;
    for _ in 0..24 {
        check(crate::index_mark::parse_text_index_marks(xml).unwrap_err());
        check(crate::reference_mark::parse_reference_marks(xml).unwrap_err());
        check(crate::parser::Parser::parse_track_changes(xml).unwrap_err());
    }
}

#[test]
fn unsupported_attributes_name_the_smallest_key() {
    let xml = r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:b="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
        <o:styles>
            <t:bibliography-configuration t:zzz="1" t:aaa="2"/>
            <s:style s:family="paragraph" s:name="Text">
                <s:paragraph-properties><s:tab-stops s:zzz="1" s:aaa="2"/></s:paragraph-properties>
            </s:style>
        </o:styles>
        <o:automatic-styles><s:page-layout s:name="Page"><s:page-layout-properties>
            <s:footnote-sep s:zzz="1" s:aaa="2"/><s:columns s:zzz="1" s:aaa="2"/>
        </s:page-layout-properties></s:page-layout></o:automatic-styles>
        <o:body><o:text>
            <t:p><t:dde-connection t:connection-name="prices" t:zzz="1" t:aaa="2"/></t:p>
            <b:content-validations><b:content-validation b:name="n" b:zzz="1" b:aaa="2"/></b:content-validations>
        </o:text></o:body>
    </o:document>"#;
    for _ in 0..24 {
        check(
            crate::bibliography_configuration::parse_bibliography_configuration(xml).unwrap_err(),
        );
        check(
            crate::dde_connection::parse_dde_connection_parts_with_budget(
                &[(xml, Part::Content)],
                None,
            )
            .unwrap_err(),
        );
        check(crate::footnote_separator::parse(xml).unwrap_err());
        check(crate::style::columns::parse(xml).unwrap_err());
        check(crate::style::paragraph::tab_stop::parse(xml).unwrap_err());
        check(crate::content_validation::parse_content_validations(xml).unwrap_err());
    }
}

#[test]
fn field_and_declaration_attributes_use_the_smallest_name() {
    use crate::elements::field::FieldParser;
    let xml = r#"<o:document-content xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:x="http://www.w3.org/1999/xlink">
        <o:body><o:text>
            <t:variable-decls><t:variable-decl t:name="n" o:value-type="float" t:zzz="1" t:aaa="2"/></t:variable-decls>
            <t:alphabetical-index-auto-mark-file x:href="a.sdi" t:zzz="1" t:aaa="2"/>
            <t:p>
                <t:database-name t:database-name="d" t:table-name="t" t:zzz="1" t:aaa="2"/>
                <t:drop-down t:name="choice" t:zzz="1" t:aaa="2"/>
            </t:p>
        </o:text></o:body></o:document-content>"#;
    for _ in 0..24 {
        let parts = [(xml, Part::Content)];
        check(crate::variable_declaration::parse_parts(&parts).unwrap_err());
        check(crate::auto_mark_file::parse_auto_mark_file_parts(&parts).unwrap_err());
        check(FieldParser::parse_database_fields(xml).unwrap_err());
        check(FieldParser::parse_dynamic_text_fields(xml).unwrap_err());
    }
}
