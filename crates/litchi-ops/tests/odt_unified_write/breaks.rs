//! Page and column breaks at paragraph boundaries.
use super::{
    FileFormat,
    marks::{add, apply, check, set},
    prop,
    regressions::document,
    reopen,
};
use litchi_ops::{BatchMode, Code, Props, create};

const P: &str = "/body/p[1]";
const FIRST: &str = "/body/p[1]/break[1]";
const SECOND: &str = "/body/p[1]/break[2]";

#[test]
fn add_query_switch_and_replay_breaks() {
    let base = create(FileFormat::Odt).unwrap();
    let mut first = add(P, "pagebreak", &[("type", "column")]);
    first.index = Some(0);
    let file = apply(
        &base,
        &[
            add("/body", "p", &[("text", "one")]),
            add("/body", "p", &[("text", "two")]),
            add(P, "pagebreak", &[]),
            first,
        ],
    );
    for doc in [
        &file,
        &reopen(&file),
        &apply(&base, file.dump().unwrap().items()),
    ] {
        check(doc, FIRST, &[("breakType", "column")]);
        check(doc, SECOND, &[("breakType", "page")]);
        assert_eq!(doc.query("break").unwrap().count(), 2);
        assert_eq!(prop(doc, "/body/p[2]", "breakAfter"), None);
        assert_eq!(
            doc.set(FIRST, Props::from_wire([("breakType", "column")]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            doc.to_bytes().unwrap()
        );
    }
    let commit = file
        .batch(
            &[
                set(FIRST, &[("breakType", "page")]),
                set(SECOND, &[("breakType", "column")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    check(
        commit.file(),
        P,
        &[("pageBreakBefore", "true"), ("breakAfter", "column")],
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let back = apply(
        &file,
        &[
            set(FIRST, &[("breakType", "page")]),
            set(FIRST, &[("breakType", "column")]),
        ],
    );
    check(&back, FIRST, &[("breakType", "column")]);
}

#[test]
fn page_break_preserves_the_master_and_its_neighbour() {
    let styles = r#"<style:style style:name="Heading" style:family="paragraph" style:master-page-name="Landscape"><style:paragraph-properties fo:break-before="page"/></style:style>"#;
    let base = document(
        styles,
        r#"<text:p text:style-name="Heading">one</text:p><text:p text:style-name="Heading">two</text:p>"#,
    );
    let same = base
        .set(P, Props::from_wire([("pageBreakBefore", "true")]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), base.to_bytes().unwrap());
    let file = apply(&base, &[set(P, &[("pageBreakBefore", "false")])]);
    assert!(file.get(FIRST).is_err());
    check(&file, "/body/p[2]/break[1]", &[("breakType", "page")]);
    assert!(
        String::from_utf8(file.to_bytes().unwrap())
            .unwrap()
            .contains(r#"style:master-page-name="Landscape""#)
    );
    for keys in [
        [("pageBreakBefore", "true"), ("BreakBefore", "column")],
        [("BreakBefore", "column"), ("pageBreakBefore", "true")],
    ] {
        let err = base.set(P, Props::from_wire(keys)).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some(keys[1].0))
        );
    }
}
