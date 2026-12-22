use super::{cold_loads, docx, get, open};

#[test]
fn root_metadata_defers_the_settings_part_until_a_preference_is_read() {
    use super::super::spec::{DOCUMENT_PROPS, index_of};
    use crate::path::navigate::Navigate;
    use crate::query::inspect::Inspect;

    let file = open("ooxml/docx/documentProperties.docx");
    let nav = super::Nav::new(docx(&file));
    let root = nav.root().unwrap();
    let _scope = crate::path::fence::Scope::enter(nav.fence_key());
    let mut format = nav.format(&root).unwrap();
    let _ = format.get(index_of(DOCUMENT_PROPS, "title"));
    let metadata = cold_loads(&file);
    assert!(format.get(DOCUMENT_PROPS.len()).is_some());
    assert_eq!(cold_loads(&file), metadata + 1);
    assert!(format.get(DOCUMENT_PROPS.len() + 1).is_some());
    assert_eq!(cold_loads(&file), metadata + 1);
    nav.check_source().unwrap();
}

#[cfg(any(unix, windows))]
#[test]
fn root_preferences_are_captured_before_returning_a_format_iterator() {
    let temp = tempfile::NamedTempFile::new().unwrap();
    std::fs::copy(
        super::test_data().join("ooxml/docx/documentProperties.docx"),
        temp.path(),
    )
    .unwrap();
    let file = crate::open(temp.path()).unwrap();
    let root = get(docx(&file), "/").unwrap();
    let view = root.view();
    let mut format = view.format().unwrap();
    std::fs::write(temp.path(), b"changed").unwrap();
    assert!(format.any(|property| property.key() == "protection"));
    assert_eq!(view.format().unwrap_err().code(), crate::Code::IoError);
}
