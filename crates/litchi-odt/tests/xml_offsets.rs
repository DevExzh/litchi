//! XML ranges are measured against the original part, including its signature.

mod support;

use litchi_odt::{
    Package, document_scripts::EventListener, flat::Document, section, transaction::Position,
};

const MIME: &str = "application/vnd.oasis.opendocument.text";
const DECL: &str = r#"<?xml version="1.0" encoding="UTF-8"?>"#;
const NS: &str = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3""#;
const SECTION: &str = r#"<text:section text:name="S"><text:p>🙂初夏é</text:p></text:section>"#;

fn xml(flat: bool, prefix: &str, prologue: &str, scripts: &str, body: &str) -> String {
    let (root, mime) = if flat {
        ("document", format!(r#" office:mimetype="{MIME}""#))
    } else {
        ("document-content", String::new())
    };
    format!(
        "{prefix}{prologue}<office:{root} {NS}{mime}>{scripts}<office:body><office:text>{body}</office:text></office:body></office:{root}>"
    )
}

fn package(source: &str) -> Package {
    Package::from_bytes(&support::package(
        MIME,
        &[("content.xml", source.as_bytes())],
    ))
    .unwrap()
}

#[test]
fn flat_edits_and_section_splices_retain_exact_unicode_neighbors() {
    for mark in ["", "\u{feff}"] {
        for decl in ["", DECL] {
            for value in ["x", "é", "初", "abc🙂", "🙂夏é", "é🙂中"] {
                let body = format!("<text:p>{value}</text:p>{SECTION}<text:p>é中🙂</text:p>");
                for flat in [true, false] {
                    let source = xml(flat, mark, decl, "", &body);
                    let unwrapped = source.replace(SECTION, "<text:p>🙂初夏é</text:p>");
                    let removed = source.replace(SECTION, "");
                    assert_eq!(
                        section::unwrap_section_xml(&source, "S").unwrap(),
                        unwrapped
                    );
                    assert_eq!(section::remove_section_xml(&source, "S").unwrap(), removed);
                    if flat {
                        let doc = Document::from_bytes(source.as_bytes()).unwrap();
                        let mut edit = doc.edit();
                        edit.update_paragraph(0, "初🙂 & é").unwrap().unwrap();
                        edit.update_paragraph(1, "ä🙂").unwrap().unwrap();
                        let result = edit.commit().unwrap();
                        let expected = source
                            .replace(&format!(">{value}</text:p>"), ">初🙂 &amp; é</text:p>")
                            .replace(">é中🙂</text:p>", ">ä🙂</text:p>");
                        assert_eq!(result.package().xml(), expected);
                        assert_eq!(result.package().text().unwrap(), "初🙂 & é\n🙂初夏é\nä🙂");
                        let mut clear = doc.edit();
                        clear.update_paragraph(0, "").unwrap().unwrap();
                        assert_eq!(
                            clear.commit().unwrap().package().xml(),
                            source.replace(&format!(">{value}</text:p>"), "></text:p>")
                        );
                        assert_eq!(doc.as_bytes(), source.as_bytes());
                    } else {
                        let doc = package(&source);
                        for unwrap in [true, false] {
                            let mut edit = doc.edit();
                            if unwrap {
                                edit.unwrap_section("S").unwrap();
                            } else {
                                edit.remove_section("S").unwrap();
                            }
                            let commit = edit.commit().unwrap();
                            let result = commit.package().document().unwrap();
                            assert_eq!(
                                result.get_file("content.xml").unwrap(),
                                if unwrap {
                                    unwrapped.as_bytes()
                                } else {
                                    removed.as_bytes()
                                }
                            );
                        }
                        assert_eq!(
                            doc.document().unwrap().get_file("content.xml").unwrap(),
                            source.as_bytes()
                        );
                    }
                }
            }
        }
    }
}

#[test]
fn marked_paragraph_moves_keep_the_original_prefix() {
    for mark in ["", "\u{feff}"] {
        let source = xml(
            false,
            mark,
            DECL,
            "",
            "<text:p>é中🙂</text:p><text:p>🙂夏</text:p>",
        );
        let doc = package(&source);
        let mut edit = doc.edit();
        edit.move_plain_paragraph(Position::new(0), Position::new(1))
            .unwrap();
        let commit = edit.commit().unwrap();
        let doc = commit.package().document().unwrap();
        assert_eq!(doc.text().unwrap(), "🙂夏\né中🙂");
        assert_eq!(
            doc.get_file("content.xml").unwrap(),
            source
                .replace("é中🙂</text:p><text:p>🙂夏", "🙂夏</text:p><text:p>é中🙂")
                .as_bytes()
        );
    }
}

#[test]
fn script_and_listener_payloads_keep_exact_markup() {
    let listener =
        r#"<presentation:event-listener script:event-name="é">初🙂</presentation:event-listener>"#;
    let empty = r#"<presentation:event-listener script:event-name="夏🙂"/>"#;
    for mark in ["", "\u{feff}"] {
        for payload in [
            "Visible",
            "é初🙂",
            "<item xmlns='urn:example'>🙂été</item>",
            "",
        ] {
            let scripts = format!(
                r#"<office:scripts xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"><office:script script:language="sample">{payload}</office:script><office:event-listeners>{listener}{empty}</office:event-listeners></office:scripts>"#
            );
            for flat in [true, false] {
                let source = xml(flat, mark, DECL, &scripts, "<text:p>文🙂</text:p>");
                let found = if flat {
                    Document::from_bytes(source.as_bytes())
                        .unwrap()
                        .document_scripts()
                        .unwrap()
                        .unwrap()
                } else {
                    package(&source)
                        .document()
                        .unwrap()
                        .document_scripts()
                        .unwrap()
                        .unwrap()
                };
                assert_eq!(found.scripts[0].content_xml, payload);
                assert_eq!(
                    found.event_listeners,
                    [
                        EventListener::PresentationXml(listener.into()),
                        EventListener::PresentationXml(empty.into())
                    ]
                );
            }
        }
    }
}

#[test]
fn doctype_tolerance_does_not_resolve_declared_entities() {
    for mark in ["", "\u{feff}"] {
        let source = xml(
            false,
            mark,
            r#"<?xml version="1.0"?><!--🙂--><!DOCTYPE office:document-content [<!ENTITY x "é">]>"#,
            "",
            "<text:p>初🙂</text:p>",
        );
        let doc = package(&source).document().unwrap();
        assert!(!doc.tolerance_report().is_clean());
        assert_eq!(doc.text().unwrap(), "初🙂");
        assert_eq!(doc.get_file("content.xml").unwrap(), source.as_bytes());
        let invalid = source.replace("初🙂", "&x;");
        assert!(
            Package::from_bytes(&support::package(
                MIME,
                &[("content.xml", invalid.as_bytes())]
            ))
            .is_err()
        );
    }
}
