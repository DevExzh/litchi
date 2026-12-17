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

#[test]
fn structural_edits_keep_their_authored_hyperlinks_across_replacements() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/odf/native-resave/litchi-changed/writer-header-footer-litchi.odt"
    ))
    .unwrap();
    let mut edit = source.edit();
    edit.add_hyperlink("https://example.org/kept", "Visit me")
        .unwrap()
        .replace_paragraph_at(Position::new(0), "Changed")
        .unwrap()
        .add_paragraph("Additional")
        .unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(commit.results().len(), 3);
    let reopened = Package::from_bytes(commit.package().as_bytes()).unwrap();
    let xml = content(&reopened);
    assert!(xml.contains(r#"xlink:href="https://example.org/kept""#));
    assert!(xml.contains(">Visit me</text:a>"));
    assert!(xml.contains(">Changed</text:p>"));
    assert!(xml.contains(">Additional</text:p>"));
}

fn assert_unsupported_source(xml: &str) {
    let source = package(xml);
    for mixed in [false, true] {
        let mut edit = source.edit();
        edit.replace_paragraph_at(Position::new(0), "Café 東京")
            .unwrap();
        if mixed {
            edit.add_paragraph("Additional").unwrap();
        }
        assert!(matches!(edit.commit(), Err(Error::Refused(error))
            if error.kind() == RefusalKind::UnsupportedContent));
        assert_eq!(content(&source), xml);
    }
}

#[test]
fn incompatible_encoding_declarations_cannot_label_utf8_replacements() {
    let ascii = CONTENT
        .replace("Café &amp; 茶", "&#233;")
        .replace("É", "&#201;");
    assert!(ascii.is_ascii());
    for encoding in ["US-ASCII", "ISO-8859-1", "windows-1252"] {
        assert_unsupported_source(&ascii.replace("UTF-8", encoding));
    }
    let xml = ascii.replace("UTF-8", "utf-8");
    let mut edit = package(&xml).edit();
    edit.replace_paragraph_at(Position::new(0), "Café 東京")
        .unwrap();
    assert_eq!(
        content(edit.commit().unwrap().package()),
        xml.replace("&#233;", "Café 東京")
    );
}

#[test]
fn escaped_and_shadowed_namespaces_cannot_redirect_a_replacement() {
    for body in [
        r#"<l:list xmlns:l="urn:oasis:names:tc:opendocument:xmlns:t&#x65;xt:1.0"><l:list-item><text:p>Item</text:p></l:list-item></l:list>"#,
        r#"<t:table xmlns:t="urn:oasis:names:tc:opendocument:xmlns:t&#97;ble:1.0"><t:table-row><t:table-cell><text:p>Cell</text:p></t:table-cell></t:table-row></t:table>"#,
        r#"<n:p xmlns:n="urn:oasis:names:tc:opendocument:xmlns:t&#101;xt:1.0">First</n:p>"#,
        r#"<text:p xmlns:text="urn:foreign">Foreign</text:p>"#,
    ] {
        let xml = CONTENT.replace("<office:text>", &format!("<office:text>{body}"));
        assert_unsupported_source(&xml);
        let mut edit = package(&xml).edit();
        edit.insert_paragraph(Position::new(0), "Inserted")
            .unwrap()
            .replace_paragraph_at(Position::new(1), "Changed")
            .unwrap();
        assert!(matches!(edit.commit(), Err(Error::Refused(error))
            if error.kind() == RefusalKind::UnsupportedContent));
    }
}

#[test]
fn unrelated_namespace_references_do_not_block_removal_and_replacement() {
    for removed in [
        r#"<text:p xmlns:foo="https://example.org/data?x=1&amp;y=2">Remove me</text:p>"#,
        r#"<text:p><a:span xmlns:a="urn:oasis:names:tc:opendocument:xmlns:t&#101;xt:1.0">Remove me</a:span></text:p>"#,
    ] {
        let xml = CONTENT.replace("<office:text>", &format!("<office:text>{removed}"));
        let mut edit = package(&xml).edit();
        edit.remove_paragraph_at(Position::new(0))
            .unwrap()
            .replace_paragraph_at(Position::new(0), "Changed")
            .unwrap();
        let changed = content(edit.commit().unwrap().package());
        assert!(changed.contains(">Changed</text:p>"));
        assert!(!changed.contains("Remove me"));
    }
    let xml = CONTENT.replace("<text:list>", r#"<text:list xmlns:t="urn:&#116;est">"#);
    let mut edit = package(&xml).edit();
    edit.replace_paragraph_at(Position::new(0), "Changed")
        .unwrap();
    assert_eq!(
        content(edit.commit().unwrap().package()),
        xml.replace("Café &amp; 茶", "Changed")
    );
}

#[test]
fn descending_edits_expand_empty_paragraphs_without_rewriting_attributes() {
    let xml = CONTENT.replace(
        "<text:p xml:id='first'>Café &amp; 茶</text:p>",
        "<text:p xml:id='first'  />",
    );
    let mut edit = package(&xml).edit();
    for (index, text) in [
        (2, "last"),
        (1, "span"),
        (0, "one & two"),
        (2, ""),
        (0, "a\tb"),
    ] {
        edit.replace_paragraph_at(Position::new(index), text)
            .unwrap();
    }
    let commit = edit.commit().unwrap();
    assert_eq!(commit.results().len(), 5);
    assert_eq!(
        content(commit.package()),
        xml.replace(
            "<text:p xml:id='first'  />",
            "<text:p xml:id='first'  >a<text:tab/>b</text:p>"
        )
        .replace("Inside", "span")
        .replace(
            r#"<t:p xml:id="empty" />"#,
            r#"<t:p xml:id="empty" ></t:p>"#
        )
    );
}

#[test]
fn sorted_lookups_report_the_first_staged_error() {
    let mut edit = package(CONTENT).edit();
    edit.replace_paragraph_at(Position::new(99), "missing")
        .unwrap()
        .replace_paragraph_at(Position::new(3), "field")
        .unwrap();
    assert!(
        matches!(edit.commit(), Err(Error::Core(litchi_core::Error::InvalidFormat(message))) if message.contains("index 99"))
    );
    let mut edit = package(CONTENT).edit();
    edit.replace_paragraph_at(Position::new(3), "field")
        .unwrap()
        .replace_paragraph_at(Position::new(0), "bad\0")
        .unwrap();
    assert!(
        matches!(edit.commit(), Err(Error::Refused(error)) if error.kind() == RefusalKind::UnsupportedContent)
    );
}

#[test]
fn package_replacements_accept_text_beyond_the_body_editor_limit() {
    let source = package(CONTENT);
    let mut edit = source.edit();
    let mut seed = 7_u32;
    let text = (0..=1024 * 1024)
        .map(|_| {
            seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
            char::from(b'a' + ((seed >> 16) % 26) as u8)
        })
        .collect::<String>();
    edit.replace_paragraph_at(Position::new(0), &text).unwrap();
    assert_eq!(
        content(edit.commit().unwrap().package()),
        CONTENT.replace("Café &amp; 茶", &text)
    );
}

#[test]
fn spaces_after_inline_controls_are_explicit() {
    for (text, expected) in [
        ("a\t  b", r#"a<text:tab/><text:s text:c="2"/>b"#),
        ("a\n   b", r#"a<text:line-break/><text:s text:c="3"/>b"#),
        (
            "\n\t \n",
            "<text:line-break/><text:tab/><text:s/><text:line-break/>",
        ),
    ] {
        let mut edit = package(CONTENT).edit();
        edit.replace_paragraph_at(Position::new(0), text).unwrap();
        assert_eq!(
            content(edit.commit().unwrap().package()),
            CONTENT.replace("Café &amp; 茶", expected)
        );
    }
}

#[test]
fn batched_replacements_respect_staging_order_and_keep_other_markup() {
    let xml = CONTENT.replace("Café &amp; 茶", "first");
    let source = package(&xml);
    let mut edit = source.edit();
    for (index, text) in [(1, "temporary"), (0, "x\ty"), (1, "final"), (0, "last")] {
        edit.replace_paragraph_at(Position::new(index), text)
            .unwrap();
    }
    let commit = edit.commit().unwrap();
    assert_eq!(commit.results().len(), 4);
    assert_eq!(
        content(commit.package()),
        xml.replace(">first<", ">last<").replace("Inside", "final")
    );
    let mut edit = source.edit();
    edit.replace_paragraph_at(Position::new(0), "bad\0")
        .unwrap()
        .replace_paragraph_at(Position::new(0), "valid")
        .unwrap();
    assert!(edit.commit().is_err());
    assert_eq!(content(&source), xml);
}

#[test]
fn encoding_check_uses_the_current_serialization() {
    let xml = CONTENT
        .replace("Café &amp; 茶", "&#233;")
        .replace("É", "&#201;")
        .replace("UTF-8", "US-ASCII");
    let mut edit = package(&xml).edit();
    edit.insert_paragraph(Position::new(0), "Inserted")
        .unwrap()
        .replace_paragraph_at(Position::new(0), "Café 東京")
        .unwrap();
    let changed = content(edit.commit().unwrap().package());
    assert!(changed.contains(r#"encoding="UTF-8""#));
    assert!(changed.contains(">Café 東京</text:p>"));
}
