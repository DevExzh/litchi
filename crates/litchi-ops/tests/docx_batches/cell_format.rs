use super::{
    CELL_PATH, XML, bytes_with_xml, cell_with_content, items, layout_value, main_document_xml,
    refused_cell_content,
};
use litchi_ops::{BatchMode, props};

#[test]
fn cell_formatting_after_a_page_field_is_reversible() {
    let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let table = format!(
        "<w:tbl><w:tr><w:tc>{field}</w:tc><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
    );
    let bytes = bytes_with_xml(&XML.replace("<w:sectPr/>", &format!("{field}{table}")));
    let commands = items(
        r##"[{"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"bold":true,"fill":"#112233","nowrap":true,"border.top":"single;8;FF0000","textDirection":"tbRl"}}]"##,
    );
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
    let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(main_document_xml(&saved).matches(field).count(), 2);
    for (key, value) in [
        ("bold", "true"),
        ("fill", "#112233"),
        ("nowrap", "true"),
        ("border.top", "single;8;FF0000;0"),
        ("textDirection", "tbRl"),
    ] {
        assert_eq!(
            layout_value(&saved, CELL_PATH, key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&saved)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn cell_equations_are_opaque_to_shortcuts_but_allow_layout_edits() {
    use litchi_ops::Key;
    let equation = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#;
    let body = format!("<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r>{equation}</w:p>");
    refused_cell_content(&body, "equation");
    let edited = cell_with_content(&body)
        .set(
            CELL_PATH,
            props! {
                Key::wire("valign") => "center", Key::wire("textDirection") => "tbRl",
                Key::wire("padding.top") => 80
            },
        )
        .unwrap();
    assert!(main_document_xml(&edited).contains(&body));
    let aligned = edited
        .set(
            CELL_PATH,
            props! {
                Key::wire("align") => "center", Key::wire("direction") => "rtl"
            },
        )
        .unwrap();
    let reopened = litchi_ops::open_bytes(aligned.to_bytes().unwrap()).unwrap();
    assert!(main_document_xml(&reopened).contains(equation));
    assert_eq!(
        layout_value(&reopened, CELL_PATH, "align").as_deref(),
        Some("center")
    );
    assert_eq!(
        layout_value(&reopened, CELL_PATH, "direction").as_deref(),
        Some("rtl")
    );
    assert_eq!(layout_value(&reopened, CELL_PATH, "bold"), None);
    assert!(
        reopened
            .set(CELL_PATH, props! {Key::wire("bold") => true})
            .is_err()
    );
    let foreign = body.replace(
        "http://schemas.openxmlformats.org/officeDocument/2006/math",
        "urn:other",
    );
    assert!(
        cell_with_content(&foreign)
            .set(CELL_PATH, props! {Key::wire("align") => "center"})
            .is_err()
    );
}

#[test]
fn cell_text_replaces_a_carriage_return_between_proofing_marks_in_place() {
    use litchi_ops::Key;
    let body = r#"<w:p><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/></w:rPr><w:cr/></w:r><w:proofErr w:type="spellEnd"/></w:p>"#;
    let file = cell_with_content(body);
    let edited = file
        .set(CELL_PATH, props! {Key::wire("text") => "later"})
        .unwrap();
    assert_eq!(
        main_document_xml(&edited),
        main_document_xml(&file).replace("<w:cr/>", "<w:t>later</w:t>")
    );
}

#[test]
fn proofing_marks_do_not_split_replacement_text_across_multiple_runs() {
    use litchi_ops::Key;
    let body = r#"<w:p><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>"#;
    let file = cell_with_content(body);
    let edited = file
        .set(CELL_PATH, props! {Key::wire("text") => "later"})
        .unwrap();
    assert_eq!(
        main_document_xml(&edited),
        main_document_xml(&file).replace(body, "<w:p><w:r><w:t>later</w:t></w:r></w:p>")
    );
}
