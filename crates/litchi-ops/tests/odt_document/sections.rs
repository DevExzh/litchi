//! ODT section content and positions in the rebuilt stories.
use super::{File, FileFormat, create, open_bytes};
use litchi_ops::{BatchMode, ItemResult};

fn source(body: &str, header: &str) -> File {
    open_bytes(format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
        <office:styles/><office:automatic-styles/>{header}
        <office:body><office:text>{body}</office:text></office:body></office:document>"#).into_bytes()).unwrap()
}

fn check(source: &File, verify: impl Fn(&File)) {
    let dump = source.dump().unwrap();
    let blank = create(FileFormat::Odt).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = blank.batch(dump.items(), mode).unwrap();
        assert!(
            !commit
                .value()
                .iter()
                .any(|r| matches!(r, ItemResult::Failed(_)))
        );
        verify(&open_bytes(commit.file().to_bytes().unwrap()).unwrap());
    }
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn sections_keep_their_own_block_ordinals() {
    let file = source(
        r#"<text:p>Before</text:p>
    <text:section text:name="Outer" text:display="none" text:protected="true">
      <text:h text:outline-level="2">Title</text:h>
      <text:p>A<draw:frame svg:width="4cm" svg:height="2cm" text:anchor-type="as-char"><draw:text-box><text:p>Box</text:p></draw:text-box></draw:frame>B</text:p>
      <text:list><text:list-item><text:p>List</text:p></text:list-item></text:list>
      <table:table><table:table-row><table:table-cell><text:section text:name="In cell"><text:p>Cell</text:p></text:section><text:p>Tail</text:p></table:table-cell></table:table-row></table:table>
      <text:section text:name="Inner"><text:p>Child</text:p></text:section>
    </text:section><text:p>After</text:p>"#,
        "",
    );
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("Outer") && w.to_string().contains("hidden"))
    );
    check(&file, |copy| {
        assert_eq!(copy.text().unwrap(), file.text().unwrap());
        assert_eq!(text(copy, "/body/p[2]"), "After");
        assert_eq!(text(copy, "/body/section[1]/h[1]"), "Title");
        assert_eq!(
            text(copy, "/body/section[1]/p[1]/frame[1]/textbox[1]"),
            "Box"
        );
        assert_eq!(text(copy, "/body/section[1]/p[2]"), "List");
        assert_eq!(
            text(copy, "/body/section[1]/tbl[1]/tr[1]/tc[1]/section[1]/p[1]"),
            "Cell"
        );
        assert_eq!(text(copy, "/body/section[1]/section[1]/p[1]"), "Child");
        let section = copy.get("/body/section[1]").unwrap();
        for key in ["hidden", "protected"] {
            assert!(
                section
                    .view()
                    .format()
                    .unwrap()
                    .into_iter()
                    .any(|p| p.key() == key && p.to_string() == "true")
            );
        }
    });
}

#[test]
fn sections_in_notes_and_headers_and_unrepresentable_sections() {
    let file = source(
        r#"<text:p>Host<text:note text:note-class="footnote"><text:note-body><text:p>Short</text:p></text:note-body></text:note>
      <text:note text:note-class="footnote"><text:note-body><text:section text:name="Note"><text:p>Note body</text:p></text:section></text:note-body></text:note></text:p>
      <text:section text:display="none"><text:p>Unwrapped</text:p></text:section><text:p>End</text:p>"#,
        r#"<office:master-styles><style:master-page style:name="Standard"><style:header><text:section text:name="HeaderBlock" text:display="none"><text:p>Header</text:p></text:section></style:header></style:master-page></office:master-styles>"#,
    );
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.to_string().contains("HeaderBlock") && w.to_string().contains("hidden"))
            .count(),
        1
    );
    check(&file, |copy| {
        assert_eq!(
            text(copy, "/body/p[1]/footnote[2]/section[1]/p[1]"),
            "Note body"
        );
        assert_eq!(text(copy, "/header[1]"), "Header");
        assert_eq!(text(copy, "/body/p[2]"), "Unwrapped");
        assert_eq!(text(copy, "/body/p[3]"), "End");
    });
}

#[test]
fn real_hidden_section_is_not_exposed_and_the_index_text_occurs_once() {
    let file = open_bytes(include_bytes!("../../../../test-data/libreoffice-core/sw/qa/extras/uiwriter/data/IndexElementsInHiddenSections.fodt").to_vec()).unwrap();
    check(&file, |copy| {
        assert_eq!(
            copy.text().unwrap().split_whitespace().collect::<Vec<_>>(),
            file.text().unwrap().split_whitespace().collect::<Vec<_>>()
        );
    });
}

#[test]
fn cached_index_and_field_results_are_not_repeated() {
    let file = source(
        r#"<text:section text:name="Contents">
        <text:table-of-content text:name="Topics"><text:table-of-content-source text:outline-level="3"/>
        <text:index-body><text:p>Chapter one</text:p></text:index-body></text:table-of-content>
        <text:p>Page <text:page-number>5</text:page-number> of ten</text:p>
        </text:section>"#,
        "",
    );
    check(&file, |copy| {
        assert_eq!(
            copy.text().unwrap().lines().collect::<Vec<_>>(),
            ["Chapter one", "Page 5 of ten"]
        );
    });
}

#[test]
fn long_blocks_and_more_paragraphs_than_commands_keep_their_text() {
    for content in [
        "<text:p>item</text:p>".repeat(10_005),
        format!("<text:p>{}</text:p>", "é".repeat(600_000)),
    ] {
        let file = source(
            &format!(
                r#"<text:section text:name="Large" text:display="none">{content}</text:section><text:p>Last</text:p>"#
            ),
            "",
        );
        let dump = file.dump().unwrap();
        assert!(
            dump.items().len()
                <= litchi_ops::transaction::SemanticLimits::default().max_operations()
        );
        if !dump
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("section"))
        {
            assert!(
                dump.warnings()
                    .iter()
                    .any(|w| w.to_string().contains("Large") && w.to_string().contains("hidden"))
            );
        }
        let text = |doc: &File| {
            doc.text()
                .unwrap()
                .split_whitespace()
                .collect::<Vec<_>>()
                .join(" ")
        };
        let expected = text(&file);
        check(&file, |copy| assert_eq!(text(copy), expected));
    }
}
