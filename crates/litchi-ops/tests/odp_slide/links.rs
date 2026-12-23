//! A shape may have a wrapper, a listener, or both after an Impress save.
use super::{FLAT, check, presentations, xml};
use litchi_ops::{Key, NewNode, props};

const SHAPE: &str = "/slide[1]/shape[1]";
const LINK: &str = "/slide[1]/shape[1]/hyperlink";
const EVENTS: &str = "http://www.w3.org/2001/xml-events";

#[test]
fn listener_binds_its_event_name_for_both_link_surfaces() {
    for (declaration, prefix) in [
        ("".to_owned(), "dom"),
        (format!(r#"xmlns:ev="{EVENTS}""#), "ev"),
    ] {
        let source = FLAT
            .replace("office:version", &format!("{declaration} office:version"))
            .replace(
                r#"xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0""#,
                "",
            )
            .replace(r#"xmlns:xlink="http://www.w3.org/1999/xlink""#, "");
        for file in presentations(&source) {
            let url = "https://example.org/";
            for edited in [
                file.set(SHAPE, props! {Key::wire("link")=>url}).unwrap(),
                file.add(
                    SHAPE,
                    NewNode::wire("hyperlink").prop(Key::wire("url"), url),
                )
                .unwrap()
                .file,
            ] {
                let text = xml(&edited);
                assert!(text.contains(&format!(r#"xmlns:{prefix}="{EVENTS}""#)));
                assert!(text.contains(&format!(r#"script:event-name="{prefix}:click""#)));
                assert!(text.contains("xmlns:script=") && text.contains("xmlns:xlink="));
                check(&edited, SHAPE, "link", url);
                check(&edited, LINK, "link", url);
            }
        }
    }
}

#[test]
fn removing_both_click_targets_keeps_independent_object_edits() {
    let listener = r#"<office:event-listeners><p:event-listener script:event-name="dom:click" xmlns:dom="http://www.w3.org/2001/xml-events" p:action="show" xlink:type="simple" xlink:show="embed" xlink:actuate="onRequest" xlink:href="https://old/"/></office:event-listeners>"#;
    for content in ["", listener] {
        let source = FLAT
            .replace(
                r#"<d:frame p:class="title">"#,
                r#"<d:a xlink:type="simple" xlink:href="https://old/"> <d:frame>"#,
            )
            .replace(
                "</d:text-box></d:frame>\n",
                &format!("</d:text-box>{content}</d:frame> </d:a>\n"),
            );
        for file in presentations(&source) {
            check(&file, SHAPE, "link", "https://old/");
            let same = file
                .set(SHAPE, props! {Key::wire("link")=>"https://old/"})
                .unwrap();
            assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
            let replaced = file
                .set(SHAPE, props! {Key::wire("link")=>"https://new/"})
                .unwrap();
            assert!(!xml(&replaced).contains("https://old/"));
            check(&replaced, LINK, "link", "https://new/");
            let removed = file.remove(LINK).unwrap();
            assert!(!xml(&removed).contains("https://old/"));
            for reverse in [false, true] {
                let edit = file
                    .edit(|tx| {
                        for key in if reverse {
                            ["link", "fill"]
                        } else {
                            ["fill", "link"]
                        } {
                            tx.set(
                                SHAPE,
                                props! {Key::wire(key)=>if key=="link" {"none"} else {"ff0000"}},
                            )?;
                        }
                        Ok(())
                    })
                    .unwrap();
                assert_eq!(edit.diagnostics().commits(), 1);
                check(edit.file(), SHAPE, "fill", "#FF0000");
                assert!(edit.file().get(LINK).is_err());
                assert_eq!(
                    edit.patch()
                        .inverse()
                        .apply(edit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
                let combined = if reverse {
                    file.set(
                        SHAPE,
                        props! {Key::wire("link")=>"none",Key::wire("x")=>"3cm"},
                    )
                } else {
                    file.set(
                        SHAPE,
                        props! {Key::wire("x")=>"3cm",Key::wire("link")=>"none"},
                    )
                }
                .unwrap();
                check(&combined, SHAPE, "x", "3cm");
                assert!(!xml(&combined).contains("https://old/"));
            }
        }
    }
}

#[test]
fn native_action_and_same_named_file_have_distinct_link_values() {
    for (attrs, expected) in [
        (r#"p:action="hide""#, "hide"),
        (
            r#"p:action="show" xlink:type="simple" xlink:href="hide" xlink:show="embed" xlink:actuate="onRequest""#,
            "./hide",
        ),
    ] {
        let listener = format!(
            r#"<office:event-listeners><p:event-listener xmlns:dom="{EVENTS}" script:event-name="dom:click" {attrs}/></office:event-listeners>"#
        );
        let source = FLAT.replacen("</d:frame>", &format!("{listener}</d:frame>"), 1);
        for file in presentations(&source) {
            for path in [SHAPE, LINK] {
                check(&file, path, "link", expected);
                let same = file
                    .set(path, props! {Key::wire("link")=>expected})
                    .unwrap();
                assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
            }
            let file_link = file
                .set(SHAPE, props! {Key::wire("link")=>"./hide"})
                .unwrap();
            check(&file_link, SHAPE, "link", "./hide");
            assert!(!xml(&file_link).contains(r#"p:action="hide""#));
        }
    }
}
