//! Package paragraph edits retain source XML outside the selected text.

use litchi_core::edit::RefusalKind;
use litchi_odf_common::package::raw_identical_members;
use litchi_odt::{
    Package,
    transaction::{Error, Position},
};

mod support;

const CONTENT: &str = include_str!("../../../test-data/odf/odt/paragraph-replacement.xml");

fn package(xml: &str) -> Package {
    Package::from_bytes(&support::package(
        "application/vnd.oasis.opendocument.text",
        &[("content.xml", xml.as_bytes()), ("extra.xml", b"<extra/>")],
    ))
    .unwrap()
}

fn content(package: &Package) -> String {
    String::from_utf8(package.document().unwrap().get_file("content.xml").unwrap()).unwrap()
}

#[test]
fn replacing_the_first_paragraph_only_changes_its_text() {
    let source = package(CONTENT);
    let mut edit = source.edit();
    edit.replace_paragraph_at(Position::new(0), "α < β & 雪")
        .unwrap();
    let commit = edit.commit().unwrap();
    let changed = commit.package();
    assert_eq!(
        content(changed),
        CONTENT.replace("Café &amp; 茶", "α &lt; β &amp; 雪")
    );
    let same = raw_identical_members(source.as_bytes(), changed.as_bytes()).unwrap();
    for name in ["mimetype", "META-INF/manifest.xml", "extra.xml"] {
        assert!(same.contains(name), "{name}");
    }
    assert_eq!(
        changed
            .apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .as_bytes(),
        source.as_bytes()
    );
}

#[test]
fn semantic_positions_skip_lists_tables_and_headings_and_keep_span_markup() {
    let xml = format!("\u{feff}{CONTENT}");
    let source = package(&xml);
    let mut edit = source.edit();
    edit.replace_paragraph_at(Position::new(1), "interim")
        .unwrap()
        .replace_paragraph_at(Position::new(1), "é中")
        .unwrap()
        .replace_paragraph_at(Position::new(2), " x\ty\n")
        .unwrap();
    let changed = edit.commit().unwrap();
    assert_eq!(
        content(changed.package()),
        xml.replace("Inside", "é中").replace(
            r#"<t:p xml:id="empty" />"#,
            r#"<t:p xml:id="empty" ><t:s/>x<t:tab/>y<t:line-break/></t:p>"#,
        )
    );
}

#[test]
fn ambiguous_or_computed_content_refuses_the_entire_edit() {
    let source = package(CONTENT);
    for index in [3, 4] {
        let mut edit = source.edit();
        edit.replace_paragraph_at(Position::new(0), "interim")
            .unwrap()
            .replace_paragraph_at(Position::new(index), "lost")
            .unwrap();
        assert!(
            matches!(edit.commit(), Err(Error::Refused(error)) if error.kind() == RefusalKind::UnsupportedContent)
        );
        assert_eq!(content(&source), CONTENT);
    }
}

#[test]
fn whitespace_controls_are_text_but_their_extra_attributes_are_not() {
    let source = package(CONTENT);
    let mut edit = source.edit();
    edit.replace_paragraph_at(Position::new(0), "  a\tb\nc ")
        .unwrap();
    let changed = edit.commit().unwrap();
    let xml = content(changed.package());
    assert_eq!(
        xml,
        CONTENT.replace(
            "Café &amp; 茶",
            r#"<text:s text:c="2"/>a<text:tab/>b<text:line-break/>c<text:s/>"#
        )
    );
    let mut edit = changed.package().edit();
    edit.replace_paragraph_at(Position::new(0), "plain")
        .unwrap();
    assert_eq!(
        content(edit.commit().unwrap().package()),
        CONTENT.replace("Café &amp; 茶", "plain")
    );

    let source = package(&xml.replace("<text:tab/>", r#"<text:tab text:tab-ref="1"/>"#));
    let mut edit = source.edit();
    edit.replace_paragraph_at(Position::new(0), "plain")
        .unwrap();
    assert!(
        matches!(edit.commit(), Err(Error::Refused(error)) if error.kind() == RefusalKind::UnsupportedContent)
    );
}

#[test]
fn numbered_paragraphs_and_note_bodies_keep_their_positions() {
    let xml = CONTENT.replace("Café &amp; 茶", concat!(
        r#"One<text:note text:id="n" text:note-class="footnote"><text:note-citation>1</text:note-citation>"#,
        "<text:note-body><text:p>Note</text:p></text:note-body></text:note>"))
        .replace("<text:list>", concat!(
            r#"<text:numbered-paragraph text:list-id="id"><text:p>Numbered</text:p></text:numbered-paragraph>"#,
            "<text:list>"));
    let source = package(&xml);
    let mut edit = source.edit();
    edit.replace_paragraph_at(Position::new(4), "Here!")
        .unwrap();
    assert_eq!(
        content(edit.commit().unwrap().package()),
        xml.replace("Inside", "Here!")
    );
    for index in [0, 2] {
        let mut edit = source.edit();
        edit.replace_paragraph_at(Position::new(index), "lost")
            .unwrap();
        assert!(
            matches!(edit.commit(), Err(Error::Refused(error)) if error.kind() == RefusalKind::UnsupportedContent)
        );
    }
}

#[test]
fn package_rebuild_cannot_silently_rewrite_the_manifest() {
    use soapberry_zip::office::{StreamingArchiveLimits, StreamingArchiveWriter};

    let original = package(CONTENT).document().unwrap();
    // A compressed mimetype forces the common publisher to rebuild.
    let mut writer = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    writer
        .write_deflated("mimetype", &original.get_file("mimetype").unwrap())
        .unwrap();
    for name in ["content.xml", "extra.xml", "META-INF/manifest.xml"] {
        writer
            .write_stored(name, &original.get_file(name).unwrap())
            .unwrap();
    }
    let source = Package::from_bytes(&writer.finish_to_bytes().unwrap()).unwrap();
    let mut edit = source.edit();
    edit.replace_paragraph_at(Position::new(0), "replacement")
        .unwrap();
    assert!(matches!(edit.commit(), Err(Error::Refused(error))
        if error.kind() == RefusalKind::UnsupportedContent && error.reason().contains("manifest")));
}

#[test]
fn plain_and_empty_paragraphs_can_be_cleared_and_refilled() {
    let source = package(CONTENT);
    let mut noop = source.edit();
    noop.replace_paragraph_at(Position::new(2), "").unwrap();
    assert_eq!(
        noop.commit().unwrap().package().as_bytes(),
        source.as_bytes()
    );
    let mut edit = source.edit();
    edit.replace_paragraph_at(Position::new(0), "")
        .unwrap()
        .replace_paragraph_at(Position::new(0), "one\ntwo")
        .unwrap();
    assert_eq!(
        content(edit.commit().unwrap().package()),
        CONTENT.replace("Café &amp; 茶", "one<text:line-break/>two")
    );
}
