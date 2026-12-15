fn consume(_: litchi_ooxml_common::xml::attributes::SeenNames<u32>) {}

#[test]
fn wildcard_imports_keep_the_ooxml_seen_names_type() {
    use litchi_opc::xml_attributes::*;

    use litchi_ooxml_common::xml::attributes::*;

    let tag = quick_xml::events::BytesStart::new("row");
    let _ = tag.checked_attributes();
    let _ = first_wins(&tag);
    consume(SeenNames::new());
}

#[test]
fn explicit_opc_import_accepts_the_same_set_as_ooxml() {
    use litchi_opc::xml_attributes::SeenNames;

    let mut names = SeenNames::<u32>::new();
    assert!(names.insert(42));
    assert!(!names.insert(42));
    consume(names);
}
