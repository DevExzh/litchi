//! The add parent decides whether text after the last link run is clickable.
use super::{document_xml, open, package, text};
use litchi_ops::{BatchMode, ItemResult, Key, NewNode, Placement};

fn run(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

fn link(body: &str) -> String {
    format!(r#"<w:hyperlink w:anchor="here">{body}</w:hyperlink>"#)
}

fn document(body: &str) -> String {
    format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
    )
}

fn add_run() -> NewNode<'static> {
    NewNode::wire("run").prop(Key::wire("text"), "N")
}

#[test]
fn paragraph_after_link_matches_a_direct_insertion() {
    let table = |s: &str| format!("<w:tbl><w:tblGrid/><w:tr><w:tc>{s}</w:tc></w:tr></w:tbl>");
    for (path, container) in [
        ("/body/p[1]", "{}".to_owned()),
        ("/body/tbl[1]/tr[1]/tc[1]/p[1]", table("{}")),
        (
            "/body/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]/tc[1]/p[1]",
            table(&table("{}")),
        ),
        (
            "/body/sdt[1]/p[1]",
            "<w:sdt><w:sdtPr/><w:sdtContent>{}</w:sdtContent></w:sdt>".to_owned(),
        ),
    ] {
        for (last, content, tail) in [
            (2, run("B"), String::new()),
            (3, run("B") + &run("C"), run("D")),
        ] {
            let left = run("A") + &link(&content);
            let make = |extra: &str| {
                document(&container.replace("{}", &format!("<w:p>{left}{extra}{tail}</w:p>")))
            };
            let anchor = format!("{path}/r[{last}]");
            for eager in [false, true] {
                let file = open(eager, package(&make("")));
                let added = file
                    .add(
                        path,
                        add_run().at(Placement::after(anchor.as_str()).unwrap()),
                    )
                    .unwrap();
                assert_eq!(document_xml(&added), make(&run("N")), "{anchor}");
                assert_eq!(added.path.to_string(), format!("{path}/r[{}]", last + 1));
                let inner = file
                    .add(
                        &format!("{path}/hyperlink[1]"),
                        add_run().at(Placement::after(anchor.as_str()).unwrap()),
                    )
                    .unwrap();
                assert!(document_xml(&inner).contains(">N</w:t></w:r></w:hyperlink>"));
            }
        }
    }
}

#[test]
fn adjacent_links_keep_the_new_run_between_them() {
    let xml = document(&format!(
        "<w:p>{}{}</w:p>",
        link(&run("A")),
        link(&run("B"))
    ));
    let file = open(false, package(&xml));
    let batch = litchi_ops::batch::from_bytes(
        br#"[
        {"command":"add","type":"run","parent":"/body/p[1]","after":"/body/p[1]/r[1]","props":{"text":"N"}}
        ]"#,
        &Default::default(),
    ).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&batch, mode).unwrap();
        let ItemResult::Applied(change) = &commit.value()[0] else {
            panic!("insert failed")
        };
        assert_eq!(
            text(commit.file(), &change.path.as_ref().unwrap().to_string()),
            "N"
        );
        let after = document_xml(commit.file());
        assert!(
            after.contains("</w:hyperlink><w:r") && after.contains(">N</w:t></w:r><w:hyperlink"),
            "{after}"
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
    }
}

#[test]
fn a_link_edge_survives_nested_inline_wrappers() {
    let b = run("B");
    for wrapped in [
        link(&format!("<w:smartTag>{b}</w:smartTag>")),
        format!(
            "<w:customXml><w:smartTag>{}</w:smartTag></w:customXml>",
            link(&b)
        ),
    ] {
        let xml = document(&format!("<w:p>{wrapped}{}</w:p>", run("D")));
        let file = open(false, package(&xml));
        let added = file
            .add(
                "/body/p[1]",
                add_run().at(Placement::after("/body/p[1]/r[1]").unwrap()),
            )
            .unwrap();
        let saved = document_xml(&added);
        assert!(saved.contains("</w:hyperlink><w:r"), "{saved}");
        assert_eq!(text(&added, "/body/p[1]/r[2]"), "N");
    }
}

#[test]
fn plain_runs_next_to_wrappers_accept_relative_adds() {
    let a = run("A");
    let b = run("B");
    let xml = document(&format!(
        "<w:p>{a}{}</w:p><w:tbl><w:tblGrid/><w:tr><w:tc><w:p>{a}<w:smartTag>{b}</w:smartTag></w:p></w:tc></w:tr></w:tbl>",
        link(&b)
    ));
    let file = open(false, package(&xml));
    for path in ["/body/p[1]", "/body/tbl[1]/tr[1]/tc[1]/p[1]"] {
        let anchor = format!("{path}/r[1]");
        let added = file
            .add(path, add_run().at(Placement::after(&anchor).unwrap()))
            .unwrap();
        assert_eq!(text(&added, path), "ANB");
        assert_eq!(text(&added, &added.path.to_string()), "N");
    }
}

#[test]
fn link_index_counts_a_leading_wrapped_run() {
    let a = run("A");
    let b = run("B");
    let c = run("C");
    for first in [
        format!(r#"<w:ins w:author="Ed" w:id="5">{b}</w:ins>"#),
        format!("<w:smartTag>{b}</w:smartTag>"),
        format!("<w:customXml>{b}</w:customXml>"),
    ] {
        for tail in ["", &c] {
            let xml = document(&format!(
                "<w:p>{a}{}</w:p>",
                link(&format!("{first}{tail}"))
            ));
            let file = open(false, package(&xml));
            for index in [0, 1] {
                let placed = add_run().at(Placement::Position(litchi_core::Position::new(index)));
                let added = file.add("/body/p[1]/hyperlink[1]", placed).unwrap();
                assert_eq!(
                    added.path.to_string(),
                    format!("/body/p[1]/r[{}]", index + 2)
                );
                let body = document_xml(&added);
                assert!(body.contains(&first));
                assert_eq!(
                    body.find(">N</w:t>").unwrap() < body.find(&first).unwrap(),
                    index == 0
                );
                assert_eq!(text(&added, &added.path.to_string()), "N");
            }
        }
    }
}

#[test]
fn indexed_insertion_does_not_split_wrapped_runs() {
    let first = format!("<w:smartTag>{}{}</w:smartTag>", run("A"), run("B"));
    let last = format!("<w:customXml>{}</w:customXml>", run("C"));
    let xml = document(&format!("<w:p>{}</w:p>", link(&format!("{first}{last}"))));
    let file = open(true, package(&xml));
    let added = file
        .add(
            "/body/p[1]/hyperlink[1]",
            add_run().at(Placement::Position(litchi_core::Position::new(1))),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/p[1]/r[3]");
    let saved = document_xml(&added);
    assert!(saved.contains(&first) && saved.contains(&last));
    assert!(saved.contains(">N</w:t></w:r><w:customXml>"));
}

#[test]
fn fragment_refusals_identify_the_selected_paragraph() {
    let field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let xml = document(&format!(
        "<w:p>{}</w:p><w:p/><w:p>{}</w:p>",
        run("A"),
        link(field)
    ));
    let file = open(false, package(&xml));
    let result = "/body/p[3]/r[3]";
    for err in [
        file.swap("/body/p[1]/r[1]", result).unwrap_err(),
        file.swap(result, "/body/p[1]/r[1]").unwrap_err(),
        file.add(
            "/body/p[3]",
            add_run().at(Placement::before(result).unwrap()),
        )
        .unwrap_err(),
        file.add(
            "/body/p[3]/hyperlink[1]",
            add_run().at(Placement::Position(litchi_core::Position::new(2))),
        )
        .unwrap_err(),
    ] {
        assert!(err.message().contains("/body/p[3]"), "{err}");
        assert!(err.message().contains("complex field"), "{err}");
        assert!(!err.message().contains("insertion point"), "{err}");
    }
    let nested = document(&format!(
        "<w:p>{}</w:p><w:sdt><w:sdtContent><w:p>{}</w:p></w:sdtContent></w:sdt>",
        run("A"),
        link(field)
    ));
    let error = open(false, package(&nested))
        .swap("/body/p[1]/r[1]", "/body/sdt[1]/p[1]/r[3]")
        .unwrap_err();
    assert!(
        error.message().contains("/body/sdt[1]/p[1]/r[3]"),
        "{error}"
    );
}
