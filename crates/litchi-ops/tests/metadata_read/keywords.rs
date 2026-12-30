use super::*;

#[test]
fn repeating_keywords_is_a_noop() {
    for format in [Ods, Odp, Odg, Odi, Odc, Odb, Odf, Odt] {
        let words = props! {Key::wire("keywords")=>vec!["North","East & West"]};
        let file = create(format)
            .unwrap()
            .set("/metadata", words.clone())
            .unwrap();
        let before = file.to_bytes().unwrap();
        let commit = file
            .edit(|edit| edit.set("/metadata", words.clone()))
            .unwrap();
        assert_eq!(commit.file().to_bytes().unwrap(), before, "{format:?}");
        assert!(!commit.diagnostics().changed(), "{format:?}");
        for assignments in [
            props! {Key::wire("title")=>"New", Key::wire("keywords")=>vec!["North","East & West"]},
            props! {Key::wire("keywords")=>vec!["North","East & West"], Key::wire("title")=>"New"},
        ] {
            let changed = file.set("/metadata", assignments).unwrap();
            assert_eq!(read(&changed, "/metadata/title")["title"], "New");
            assert_eq!(
                read(&changed, "/metadata/keywords")["keywords"],
                json!(["North", "East & West"])
            );
        }
    }
}
