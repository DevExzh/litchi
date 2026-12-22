use super::{cold_loads, docx, get, open};

#[test]
fn root_metadata_defers_the_settings_part_until_a_preference_is_read() {
    use super::super::spec::{DOCUMENT_PROPS, index_of};
    let file = open("ooxml/docx/documentProperties.docx");
    let root = get(docx(&file), "/").unwrap();
    let view = root.view();
    let mut format = view.format().unwrap();
    let _ = format.get(index_of(DOCUMENT_PROPS, "title"));
    let metadata = cold_loads(&file);
    assert!(format.get(DOCUMENT_PROPS.len()).is_some());
    assert_eq!(cold_loads(&file), metadata + 1);
    assert!(format.get(DOCUMENT_PROPS.len() + 1).is_some());
    assert_eq!(cold_loads(&file), metadata + 1);
}
