//! Every edit order must leave text that Impress can display and re-export.
use super::{FIRST, prop, reopen, text_fixture};
use litchi_ops::{Code, File, Key, NewNode, props};

const LINK: &str = "/slide[1]/shape[1]/p[1]/r[1]/hyperlink";
const STYLE: &str = r#"<style:style style:name="T1" style:family="text"><style:text-properties fo:font-size="26pt" fo:font-weight="bold"/></style:style>"#;
const URL: &str = "https://example.org";
const TARGET: &str = "https://example.net/a?x=2&b=4";

fn deck(body: &str) -> File {
    text_fixture(STYLE, &format!("<text:p>{body}</text:p>"))
}

fn markup(file: &File) -> String {
    String::from_utf8(file.to_bytes().unwrap()).unwrap()
}

fn visible(file: &File, expected: &str, url: &str) {
    let copy = reopen(file);
    assert_eq!(
        copy.get(FIRST).unwrap().view().text().unwrap().as_deref(),
        Some(expected)
    );
    assert_eq!(prop(&copy, FIRST, "link").as_deref(), Some(url));
    let raw = markup(file);
    let mut count = 0;
    for link in raw.split("<text:a ").skip(1) {
        let contents = link
            .split_once('>')
            .unwrap()
            .1
            .split_once("</text:a>")
            .unwrap()
            .0;
        assert!(!contents.contains('<'), "{contents}");
        count += 1;
    }
    assert!(count > 0);
}

#[test]
fn links_split_around_whitespace_and_keep_one_logical_target() {
    for (markup, expected) in [
        (
            "<text:span>Read </text:span><text:span>docs</text:span>",
            "Read docs",
        ),
        ("Read<text:tab/>docs", "Read\tdocs"),
        ("Read<text:line-break/>docs", "Read\ndocs"),
        ("Read<text:s text:c=\"3\"/>docs", "Read   docs"),
    ] {
        let src = deck(&format!("<text:span>{markup}</text:span>"));
        let added = src
            .add(
                FIRST,
                NewNode::wire("hyperlink").prop(Key::wire("url"), URL),
            )
            .unwrap()
            .file;
        visible(&added, expected, URL);
        let changed = added.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap();
        visible(&changed, expected, TARGET);
        assert!(!self::markup(&changed).contains(URL));
        let styled = changed
            .set(FIRST, props! {Key::wire("bold")=>true})
            .unwrap();
        visible(&styled, expected, TARGET);
        let replaced = styled
            .set(FIRST, props! {Key::wire("text")=>"New\tpage   two\nend"})
            .unwrap();
        visible(&replaced, "New\tpage   two\nend", TARGET);
        assert_eq!(prop(&replaced, FIRST, "bold").as_deref(), Some("true"));
        let unlinked = replaced.remove(LINK).unwrap();
        assert!(!self::markup(&unlinked).contains("<text:a "));
    }
}

#[test]
fn directly_styled_links_accept_repeated_and_combined_formats() {
    for first in [true, false] {
        let mut f = deck(
            r#"<text:a text:style-name="T1" xlink:href="https://example.org">Read docs</text:a>"#,
        );
        if first {
            f = f.set(FIRST, props! {Key::wire("italic")=>true}).unwrap();
        }
        for (key, value) in [("size", "23pt"), ("bold", "false")] {
            f = f.set(FIRST, props! {Key::wire(key)=>value}).unwrap();
            assert_eq!(prop(&f, FIRST, key).as_deref(), Some(value));
            assert_eq!(
                f.set(FIRST, props! {Key::wire(key)=>value})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                f.to_bytes().unwrap()
            );
            visible(&f, "Read docs", URL);
        }
    }
}

#[test]
fn legacy_links_retain_span_ids_attributes_and_local_bindings() {
    for tag in [
        r#"text:span text:style-name="T1""#,
        r#"t:span t:style-name="T1""#,
    ] {
        let old = deck(&format!(
            r#"<text:a xlink:href="{URL}" xmlns:z="urn:ext" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><{tag} z:flag="Retain" xml:id="id123">Read docs</{}></text:a>"#,
            tag.split_once(' ').unwrap().0
        ));
        for edit in 0..4 {
            let f = match edit {
                0 => old.set(FIRST, props! {Key::wire("italic")=>true}),
                1 => old.set(FIRST, props! {Key::wire("text")=>"New"}),
                2 => old.set(LINK, props! {Key::wire("url")=>TARGET}),
                _ => old.remove(LINK),
            }
            .unwrap();
            let raw = markup(&f);
            assert_eq!(raw.matches("xml:id=\"id123\"").count(), 1);
            let open = raw
                .split_once("z:flag=\"Retain\"")
                .unwrap()
                .0
                .rsplit_once('<')
                .unwrap()
                .1;
            let complete = raw[raw.find(open).unwrap()..].split_once('>').unwrap().0;
            assert!(complete.contains(r#"xmlns:z="urn:ext""#), "{complete}");
            assert_eq!(prop(&f, FIRST, "bold").as_deref(), Some("true"));
            if edit != 3 {
                visible(
                    &f,
                    if edit == 1 { "New" } else { "Read docs" },
                    if edit == 2 { TARGET } else { URL },
                );
            }
        }
    }
}

#[test]
fn spaced_link_tags_are_normalized_for_publication() {
    let f = deck(r#"<text:a xlink:href="https://example.org" >Read docs</text:a>"#);
    visible(
        &f.set(FIRST, props! {Key::wire("text")=>"New"}).unwrap(),
        "New",
        URL,
    );
    visible(
        &f.set(FIRST, props! {Key::wire("italic")=>true}).unwrap(),
        "Read docs",
        URL,
    );
}
#[test]
fn find_after_link_formatting_keeps_style_and_target() {
    let f = deck(r#"<text:a xlink:href="https://example.org">Read docs</text:a>"#)
        .set(FIRST, props! {Key::wire("kern")=>1200})
        .unwrap();
    let mut item = litchi_ops::BatchItem::new("set");
    item.path = Some("/".into());
    item.props = Some(litchi_ops::Props::from_wire([
        ("find", "Read"),
        ("replace", "Use"),
    ]));
    let changed = f.apply(&item).unwrap();
    visible(changed.file(), "Use docs", URL);
    assert_eq!(prop(changed.file(), FIRST, "kern").as_deref(), Some("1200"));
}
#[test]
fn unsafe_link_children_name_the_refused_property() {
    for element in [
        "<text:page-number>1</text:page-number>",
        "<text:note/>",
        "<office:annotation/>",
        "<text:unknown/>",
    ] {
        let f = deck(&format!(
            r#"<text:a xlink:href="{URL}">Read{element}docs</text:a>"#
        ));
        for (path, key, val) in [
            (FIRST, "TeXt", "bad"),
            (FIRST, "ItAlIc", "true"),
            (LINK, "UrL", TARGET),
        ] {
            let err = f.set(path, props! {Key::wire(key)=>val}).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
        }
    }
}

#[test]
fn shortcut_formatting_cannot_bypass_link_admission() {
    let protected =
        deck(r#"<text:a xlink:href="https://example.org">Read<text:note/>docs</text:a>"#);
    for path in ["/slide[1]/shape[1]", "/slide[1]/shape[1]/p[1]"] {
        let err = protected
            .set(path, props! {Key::wire("ItAlIc")=>true})
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("ItAlIc"));
    }
}
