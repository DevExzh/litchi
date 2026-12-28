//! Comment threads and ranges across structural edits.
use super::{
    File, Placement,
    marks::{add, apply, check},
    prop,
    regressions::document,
};

const P: &str = "/body/p[1]";
const Q: &str = "/body/p[2]";
const C: &str = "/body/p[1]/comment[1]";

fn xml(file: &File) -> String {
    String::from_utf8(file.to_bytes().unwrap()).unwrap()
}

#[test]
fn orphan_names_are_not_reused() {
    let file = super::comment_namespaces::source(
        r#"<text:p><office:annotation xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" office:name="child" loext:parent-name="1"><text:p>old</text:p></office:annotation>body<office:annotation-end office:name="2"/></text:p>"#,
    );
    let file = apply(&file, &[add(P, "comment", &[("text", "new")])]);
    assert!(prop(&file, C, "parentId").is_none());
    assert!(xml(&file).contains(r#"loext:parent-name="1""#));
    check(&file, "/body/p[1]/comment[2]", &[("id", "3")]);
}

#[test]
fn a_removed_or_reversed_endpoint_leaves_a_point() {
    let file = document(
        "",
        r#"<text:p>A<office:annotation office:name="c"><text:p>note</text:p></office:annotation>B</text:p><text:p>C<office:annotation-end office:name="c"/>D</text:p>"#,
    );
    for changed in [
        file.remove(P).unwrap(),
        file.remove(Q).unwrap(),
        file.swap(P, Q).unwrap(),
        file.move_to(P, Placement::after(Q).unwrap()).unwrap(),
        file.move_to(Q, Placement::Start).unwrap(),
    ] {
        assert_eq!(changed.query("comment").unwrap().count(), 1);
        assert!(
            xml(&changed)
                .contains(r#"</office:annotation><office:annotation-end office:name="c"/>"#)
        );
        assert_eq!(xml(&changed).matches("office:annotation-end").count(), 1);
    }
    let gone = file.remove(C).unwrap();
    assert!(!xml(&gone).contains("office:annotation"));
}

#[test]
fn a_moved_point_stays_a_point_and_undo_is_exact() {
    let file = document(
        "",
        r#"<text:p>A</text:p><text:p>B<office:annotation office:name="a"><text:p>note</text:p></office:annotation><office:annotation-end office:name="a"/></text:p>"#,
    );
    let mut item = litchi_ops::BatchItem::new("move");
    item.path = Some("/body/p[2]/comment[1]".into());
    item.to = Some(P.into());
    let commit = file.batch(&[item], litchi_ops::BatchMode::Atomic).unwrap();
    check(commit.file(), C, &[("range", "false"), ("text", "note")]);
    assert_eq!(
        file.to_bytes().unwrap(),
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap()
    );
}

#[test]
fn deleting_a_parent_relinks_only_its_surviving_replies() {
    let file = document("", "<text:p>body</text:p>");
    let file = apply(
        &file,
        &[
            add(P, "comment", &[("text", "a")]),
            add(P, "comment", &[("text", "b"), ("parentId", "1")]),
            add(P, "comment", &[("text", "c"), ("parentId", "2")]),
        ],
    );
    let middle = file.remove("/body/p[1]/comment[2]").unwrap();
    check(
        &middle,
        "/body/p[1]/comment[2]",
        &[("text", "c"), ("parentId", "1")],
    );
    let detached = apply(
        &middle.remove(C).unwrap(),
        &[add(P, "comment", &[("text", "unrelated")])],
    );
    assert!(prop(&detached, C, "parentId").is_none());
    assert!(!xml(&detached).contains("parent-name"));
}
#[test]
fn removing_a_subtree_detaches_its_outside_reply() {
    let file = document(
        "",
        r#"<text:p><office:annotation office:name="parent"><text:p>old</text:p></office:annotation></text:p><text:p><office:annotation xmlns:e="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" e:parent-name="parent" office:name="reply"><text:p>kept</text:p></office:annotation></text:p>"#,
    );
    let source = xml(&file).replace(
        "<office:document ",
        r#"<office:document xmlns:e="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" "#,
    );
    let file = super::open_bytes(source.into_bytes()).unwrap();
    let remaining = file.remove(P).unwrap();
    check(&remaining, C, &[("text", "kept")]);
    assert!(!xml(&remaining).contains("parent-name"));
}
