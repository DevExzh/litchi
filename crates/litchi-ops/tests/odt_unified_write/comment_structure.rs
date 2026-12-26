//! Comment threads and ranges across structural edits.
use super::{
    File,
    marks::{add, apply, check},
    prop,
    regressions::document,
};

const P: &str = "/body/p[1]";
const C: &str = "/body/p[1]/comment[1]";

fn xml(file: &File) -> String {
    String::from_utf8(file.to_bytes().unwrap()).unwrap()
}

#[test]
fn orphan_names_are_not_reused() {
    let file = document(
        "",
        r#"<text:p><office:annotation xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" office:name="child" loext:parent-name="1"><text:p>old</text:p></office:annotation>body<office:annotation-end office:name="2"/></text:p>"#,
    );
    let file = apply(&file, &[add(P, "comment", &[("text", "new")])]);
    assert!(prop(&file, C, "parentId").is_none());
    assert!(xml(&file).contains(r#"loext:parent-name="1""#));
    check(&file, "/body/p[1]/comment[2]", &[("id", "3")]);
}
