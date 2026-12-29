//! Resolve annotation and position names in the comment's own namespace scope.
use super::{FIRST, FLAT, check, presentations, xml};
use litchi_ops::{BatchMode, Key, NewNode, props};

#[test]
fn comment_coordinates_keep_private_svg_and_source_lexemes() {
    let path = "/slide[1]/comment[1]";
    for uri in [
        "http://openoffice.org/2009/office",
        "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    ] {
        for known in [
            "",
            r#" xmlns:q="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" q:x='2cm'"#,
        ] {
            let private =
                r#"xmlns:svg="urn:private" svg:x="PRIVATE" svg:flag='Keep &amp; me'  svg:code="Z""#;
            let comment = format!(
                r#"<a:annotation xmlns:a="{uri}" {private}{known} ><text:p>Hi</text:p><svg:thread>Keep</svg:thread></a:annotation>"#
            );
            let source = FLAT.replace("</d:page>", &format!("{comment}</d:page>"));
            for file in presentations(&source) {
                if !known.is_empty() {
                    check(&file, path, "x", "2cm");
                }
                let original = file.to_bytes().unwrap();
                let saved = file
                    .edit(|tx| {
                        tx.set(path, props! {Key::wire("x")=>"1cm",Key::wire("y")=>"3cm"})?;
                        Ok(())
                    })
                    .unwrap();
                let changed = saved.file();
                let raw = xml(changed);
                assert!(
                    raw.contains(private) && raw.contains("<svg:thread>Keep</svg:thread>"),
                    "{raw}"
                );
                if !known.is_empty() {
                    assert!(raw.contains("q:x='1cm'"));
                }
                check(changed, path, "x", "1cm");
                check(changed, path, "y", "3cm");
                assert_eq!(
                    changed
                        .set(path, props! {Key::wire("y")=>"3cm",Key::wire("x")=>"1cm"})
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    changed.to_bytes().unwrap()
                );
                assert_eq!(
                    saved
                        .patch()
                        .inverse()
                        .apply(changed)
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    original
                );
            }
        }
    }
}

#[test]
fn adding_comments_works_with_reserved_annotation_prefixes() {
    for uri in [
        "http://openoffice.org/2009/office",
        "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    ] {
        for prefix in ["dc", "meta", "svg", "text"] {
            let comment = format!(
                r#"<{prefix}:annotation xmlns:{prefix}="{uri}"><t:p xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0">Existing</t:p></{prefix}:annotation>"#
            );
            let src = FLAT.replace("</d:page>", &format!("{comment}</d:page>"));
            for file in presentations(&src) {
                let added = file
                    .add(
                        FIRST,
                        NewNode::wire("comment")
                            .prop(Key::wire("author"), "Bee")
                            .prop(Key::wire("text"), "New")
                            .prop(Key::wire("x"), "2cm"),
                    )
                    .unwrap();
                check(&added.file, "/slide[1]/comment[1]", "text", "Existing");
                check(&added.file, "/slide[1]/comment[2]", "author", "Bee");
                check(&added.file, "/slide[1]/comment[2]", "text", "New");
            }
        }
    }
}

#[test]
fn expanding_empty_annotations_keeps_source_tag_spacing() {
    let path = "/slide[1]/comment[1]";
    for uri in [
        "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
        "http://openoffice.org/2009/office",
    ] {
        for space in ["  ", "\t", "\n  "] {
            let private = format!("xmlns:q = 'urn:private'{space}q:flag = 'Keep &amp; me'");
            let open = format!(
                r#"<a:annotation xmlns:a="{uri}" {private} svg:x = '1cm'{space}svg:y="2cm"  />"#
            );
            let src = FLAT.replace("</d:page>", &format!("{open}</d:page>"));
            for file in presentations(&src) {
                for (key, value, x, reverse) in [
                    ("text", "Hello", "1cm", false),
                    ("author", "Bee", "1cm", false),
                    ("text", "First\nLast", "4cm", false),
                    ("text", "First\nLast", "4cm", true),
                ] {
                    let saved = file
                        .edit(|tx| {
                            if x == "1cm" {
                                tx.set(path, props! {Key::wire(key)=>value})?;
                            } else if reverse {
                                tx.set(path, props! {Key::wire("x")=>x,Key::wire(key)=>value})?;
                            } else {
                                tx.set(path, props! {Key::wire(key)=>value,Key::wire("x")=>x})?;
                            }
                            Ok(())
                        })
                        .unwrap();
                    let changed = saved.file();
                    let markup = xml(changed);
                    assert!(markup.contains(&private), "{markup}");
                    assert!(
                        markup.contains(&format!("{space}svg:y=\"2cm\"  >")),
                        "{markup}"
                    );
                    assert!(markup.contains(&format!("svg:x = '{x}'")));
                    check(changed, path, key, value);
                    check(changed, path, "x", x);
                    check(changed, path, "y", "2cm");
                    assert_eq!(
                        saved
                            .patch()
                            .inverse()
                            .apply(changed)
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        file.to_bytes().unwrap()
                    );
                }
            }
        }
    }
}

#[test]
fn a_dump_preserves_absent_and_explicit_comment_initials() {
    let data=FLAT.replace("</d:page>",r#"<office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Ö &amp; Co</dc:creator><text:p>One</text:p></office:annotation>
    <office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"><dc:creator>Lee</dc:creator><meta:creator-initials>XX</meta:creator-initials><text:p>Two</text:p></office:annotation></d:page>"#);
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for source in presentations(&data) {
        let dump = source.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = blank.batch(dump.items(), mode).unwrap();
            assert!(
                !replay
                    .file()
                    .get("/slide[1]/comment[1]")
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == "initials")
            );
            check(replay.file(), "/slide[1]/comment[2]", "initials", "XX");
        }
    }
}
