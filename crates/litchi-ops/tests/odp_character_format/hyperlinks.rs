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

#[test]
fn nested_link_edit_orders_keep_private_attributes_and_their_scope() {
    let nested = r#"<text:span text:style-name="T1"><text:a xmlns:u="urn:private" xlink:href="https://example.org"><text:span u:flag="keep" xml:id="marker">Read </text:span><text:span>docs</text:span></text:a></text:span>"#;
    let source = deck(nested);
    for order in [
        [0, 1, 2],
        [0, 2, 1],
        [1, 0, 2],
        [1, 2, 0],
        [2, 0, 1],
        [2, 1, 0],
    ] {
        let mut file = source.clone();
        let mut label = "Read docs";
        let mut url = URL;
        for step in order {
            file = match step {
                0 => file.set(FIRST, props! {Key::wire("italic")=>true}).unwrap(),
                1 => {
                    url = TARGET;
                    file.set(LINK, props! {Key::wire("url")=>url}).unwrap()
                },
                _ => {
                    label = "New\tdocs";
                    file.set(FIRST, props! {Key::wire("text")=>label}).unwrap()
                },
            };
            let raw = markup(&file);
            assert!(
                raw.contains(r#"u:flag="keep""#) && raw.contains(r#"xml:id="marker""#),
                "{order:?}"
            );
            assert!(
                raw.split_once("u:flag=")
                    .unwrap()
                    .0
                    .contains(r#"xmlns:u="urn:private""#)
            );
            visible(&file, label, url);
        }
        let no_link = file.remove(LINK).unwrap();
        assert!(markup(&no_link).contains(r#"xmlns:u="urn:private""#));
    }
}

#[test]
fn link_attribute_aliases_do_not_match_foreign_names() {
    let file = deck(
        r#"<text:a xmlns:z="urn:custom" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:x="http://www.w3.org/1999/xlink" z:style-name="keep" z:href="retain" t:style-name="T1" x:href="https://example.org">Read docs</text:a>"#,
    );
    let next = file.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap();
    let updated = next.set(FIRST, props! {Key::wire("italic")=>true}).unwrap();
    let raw = markup(&updated);
    assert!(raw.contains(r#"z:style-name="keep""#) && raw.contains(r#"z:href="retain""#));
    visible(&updated, "Read docs", TARGET);
    assert_eq!(prop(&updated, FIRST, "bold").as_deref(), Some("true"));
}

#[test]
fn removing_a_bare_link_keeps_plain_text() {
    for f in [
        deck(r#"<text:a xlink:href="https://example.org">Read &amp; learn</text:a>"#),
        deck(
            r#"<text:span><text:a xlink:href="https://example.org">Read &amp; learn</text:a></text:span>"#,
        ),
    ] {
        let unlinked = f.remove(LINK).unwrap();
        assert_eq!(
            unlinked
                .get(FIRST)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Read & learn")
        );
        assert_eq!(prop(&unlinked, FIRST, "link"), None);
    }
}

#[test]
fn format_all_styled_pieces_of_a_link_without_touching_a_neighbour() {
    let f = deck(
        r#"<text:a xlink:href="https://example.org">Read <text:span text:style-name="T1">docs</text:span></text:a><text:span text:style-name="T1">Neighbour</text:span>"#,
    );
    let changed = f
        .set(
            FIRST,
            props! {Key::wire("size")=>"23pt",Key::wire("bold")=>false},
        )
        .unwrap();
    assert_eq!(prop(&changed, FIRST, "size").as_deref(), Some("23pt"));
    assert_eq!(prop(&changed, FIRST, "bold").as_deref(), Some("false"));
    assert_eq!(
        prop(&changed, "/slide[1]/shape[1]/p[1]/r[2]", "size").as_deref(),
        Some("26pt")
    );
    visible(&changed, "Read docs", URL);
    assert_eq!(
        changed
            .set(
                FIRST,
                props! {Key::wire("bold")=>false,Key::wire("size")=>"23pt"}
            )
            .unwrap()
            .to_bytes()
            .unwrap(),
        changed.to_bytes().unwrap()
    );
}

#[test]
fn editing_a_link_preserves_untouched_nested_start_tags() {
    let nested = r#"<text:span xmlns:z="urn:private" z:flag='Retain'>Read</text:span>"#;
    let f = deck(&format!(
        r#"<text:a xlink:href="{URL}">{nested} docs</text:a>"#
    ));
    for changed in [
        f.set(FIRST, props! {Key::wire("italic")=>true}).unwrap(),
        f.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap(),
    ] {
        assert!(markup(&changed).contains("z:flag='Retain'"));
    }
}

#[test]
fn a_foreign_style_on_a_promoted_span_keeps_its_binding() {
    let f = deck(
        r#"<text:a xlink:href="https://example.org" xmlns:z="urn:link"><text:span xmlns:z="urn:span" z:style-name="foreign" text:style-name="T1">Read docs</text:span></text:a>"#,
    );
    let changed = f.set(FIRST, props! {Key::wire("italic")=>true}).unwrap();
    let xml = markup(&changed);
    assert!(xml.contains(r#"xmlns:z="urn:span""#));
    assert!(xml.contains(r#"z:style-name="foreign""#));
    assert_eq!(prop(&changed, FIRST, "italic").as_deref(), Some("true"));
}

#[test]
fn whitespace_between_spans_is_not_a_whitespace_only_link() {
    for body in [
        "<text:span>Read docs</text:span> ",
        "<text:span>Read</text:span> <text:span>docs</text:span>",
    ] {
        let f = deck(&format!(r#"<text:a xlink:href="{URL}">{body}</text:a>"#));
        visible(
            &f.set(FIRST, props! {Key::wire("italic")=>true}).unwrap(),
            "Read docs",
            URL,
        );
        visible(
            &f.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap(),
            "Read docs",
            TARGET,
        );
        let unlinked = f.remove(LINK).unwrap();
        assert_eq!(
            unlinked
                .get(FIRST)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Read docs")
        );
    }
}

#[test]
fn replacement_of_a_mixed_link_and_plain_text_names_the_property() {
    let f = deck(
        r#"<text:span>before<text:a xlink:href="https://example.org">Read docs</text:a>after</text:span>"#,
    );
    let error = f
        .set(FIRST, props! {Key::wire("TeXt")=>"replacement"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("TeXt"));
}

fn replace(file: &File, old: &str, new: &str) -> File {
    let mut item = litchi_ops::BatchItem::new("set");
    item.path = Some("/".into());
    item.props = Some(litchi_ops::Props::from_wire([
        ("find", old),
        ("replace", new),
    ]));
    let commit = file.apply(&item).unwrap();
    assert_eq!(commit.value().matched(), Some(1));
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
    reopen(commit.file())
}

#[test]
fn find_keeps_impress_link_edge_spaces_and_piece_styles() {
    let a = |s: &str| format!(r#"<text:a xlink:href="{URL}">{s}</text:a>"#);
    let span = |name: &str, text: &str| {
        format!(r#"<text:span text:style-name="{name}">{text}</text:span>"#)
    };
    let styles = format!(
        r#"{STYLE}<style:style style:name="T2" style:family="text"><style:text-properties fo:font-style="italic" fo:font-size="16pt"/></style:style>"#
    );
    let p = "/slide[1]/shape[1]/p[1]";
    for body in [
        format!("{}{}", span("T1", &a("Read ")), span("T2", &a("docs"))),
        format!(
            "<text:span>{}<text:s/>{}</text:span>",
            span("T1", &a("Read")),
            span("T2", &a("docs"))
        ),
        a(&format!("{}{}", span("T1", "Read "), span("T2", "docs"))),
        format!("{}{}", span("T1", "Read "), span("T2", "docs")),
    ] {
        let original = text_fixture(&styles, &format!("<text:p>{body}</text:p>"));
        let first = replace(&original, "Read", "Show");
        assert_eq!(
            first.get(p).unwrap().view().text().unwrap().as_deref(),
            Some("Show docs"),
            "{body}"
        );
        let second = replace(&original, "docs", "guide");
        let xml = markup(&second);
        let paragraph = xml
            .split_once("<text:p>")
            .unwrap()
            .1
            .split_once("</text:p>")
            .unwrap()
            .0;
        assert!(
            paragraph
                .split_once("style-name=\"T2\"")
                .unwrap()
                .1
                .contains("guide"),
            "{paragraph}"
        );
        assert_eq!(
            second.get(p).unwrap().view().text().unwrap().as_deref(),
            Some("Read guide")
        );
    }
}

#[test]
fn split_links_keep_each_identity_tooltip_prefix_and_target() {
    let file = deck(
        r#"<text:span xmlns:j="urn:private"><text:a xml:id="one" j:id='A' xlink:href="https://example.org" office:title="First">Read</text:a><text:s/><text:a xmlns:l="http://www.w3.org/1999/xlink" xml:id="two" j:id='B' l:href="https://example.org" office:title="Second">docs</text:a></text:span>"#,
    );
    let next = file.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap();
    visible(&next, "Read docs", TARGET);
    let xml = markup(&next);
    assert!(!xml.contains(URL));
    for part in [
        r#"xml:id="one""#,
        r#"xml:id="two""#,
        "j:id='A'",
        "j:id='B'",
        r#"office:title="First""#,
        r#"office:title="Second""#,
        r#"l:href="https://example.net/a?x=2&amp;b=4""#,
    ] {
        assert_eq!(xml.matches(part).count(), 1, "{part}");
    }
    let saved = next
        .set(LINK, props! {Key::wire("tooltip")=>"First"})
        .unwrap();
    assert_eq!(markup(&saved).matches(r#"office:title="First""#).count(), 2);
    let again = saved
        .set(LINK, props! {Key::wire("tooltip")=>"First"})
        .unwrap();
    assert_eq!(again.to_bytes().unwrap(), saved.to_bytes().unwrap());
    let changed = replace(&saved, "docs", "guide");
    assert!(markup(&changed).contains(r#"xml:id="two""#));
    visible(&changed, "Read guide", TARGET);
}

#[test]
fn style_lookup_obeys_inherited_prefixes_and_ignores_extension_attributes() {
    let bindings =
        r#"xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:z="urn:custom""#;
    for body in [
        r#"<t:span t:style-name="T1" z:style-name="retain">Read docs</t:span>"#,
        r#"<text:span z:style-name="retain">Read </text:span><t:span t:style-name="T1">docs</t:span>"#,
    ] {
        let f = deck(&format!(
            r#"<text:a {bindings} xlink:href="{URL}">{body}</text:a>"#
        ));
        let next = f.set(FIRST, props! {Key::wire("size")=>"20pt"}).unwrap();
        let xml = markup(&next);
        assert!(xml.contains(r#"z:style-name="retain""#));
        assert!(!xml.contains(r#" t:style-name="T1""#));
        assert_eq!(prop(&next, FIRST, "size").as_deref(), Some("20pt"));
    }
}

#[test]
fn setting_tooltip_cannot_rebind_a_private_office_prefix() {
    let f = deck(
        r#"<text:a xlink:href="https://example.org" xmlns:office="urn:other" office:title="private">Read docs</text:a>"#,
    );
    let changed = f.set(LINK, props! {Key::wire("tooltip")=>"Visit"}).unwrap();
    assert_eq!(prop(&changed, LINK, "tooltip").as_deref(), Some("Visit"));
    let xml = markup(&changed);
    assert!(xml.contains(r#"xmlns:office="urn:other" office:title="private""#));
}

#[test]
fn find_spans_adjacent_impress_pieces_of_one_target() {
    for gap in [" ", "   "] {
        let middle = if gap.len() == 1 {
            ""
        } else {
            r#"<text:span><text:s text:c="3"/></text:span>"#
        };
        let first = if gap.len() == 1 { "Read " } else { "Read" };
        let body = format!(
            r#"<text:span text:style-name="T1"><text:a xlink:href="{URL}">{first}</text:a></text:span>{middle}<text:span><text:a xlink:href="{URL}">docs</text:a></text:span>"#
        );
        let result = replace(&deck(&body), &format!("Read{gap}docs"), "New");
        assert_eq!(
            result
                .get("/slide[1]/shape[1]/p[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("New")
        );
        visible(&result, "New", URL);
        assert_eq!(prop(&result, FIRST, "size").as_deref(), Some("26pt"));
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some("/".into());
        item.props = Some(litchi_ops::Props::from_wire([
            ("find", format!("Read{gap}docs")),
            ("replace", "New".to_string()),
        ]));
        let different = deck(&body.replacen(URL, "https://example.net", 1));
        assert_eq!(different.apply(&item).unwrap().value().matched(), Some(0));
    }
}

#[test]
fn retarget_and_replace_keep_styles_applied_to_each_anchor() {
    let src = deck(&format!(
        r#"<text:span><text:a xlink:href="{URL}" text:style-name="T1">Read</text:a><text:s/><text:a xlink:href="{URL}" text:style-name="T2">docs</text:a></text:span>"#
    ));
    for (file, word) in [
        (replace(&src, "docs", "guide"), "guide"),
        (
            src.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap(),
            "docs",
        ),
    ] {
        let xml = markup(&file);
        for (style, word) in [("T1", "Read"), ("T2", word)] {
            let prefix = format!(r#"<text:span text:style-name="{style}">"#);
            assert!(
                xml.split_once(&prefix)
                    .and_then(|(_, v)| v.split_once("</text:span>"))
                    .is_some_and(|(v, _)| v.contains(word)),
                "{xml}"
            );
        }
    }
}

#[test]
fn find_matches_projected_space_counts_and_consumes_whole_controls() {
    for control in [r#"<t:s z:c="7" t:c="2"/>"#, r#"<t:s t:c="2"></t:s>"#] {
        let body = format!(
            r#"<text:span xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:z="urn:private"><text:a xlink:href="{URL}">Read</text:a>{control}<text:a xlink:href="{URL}">docs</text:a></text:span>"#
        );
        let saved = replace(&deck(&body), "Read  docs", "New");
        visible(&saved, "New", URL);
    }
}

#[test]
fn moved_descendants_keep_anchor_bindings_after_leading_text() {
    use quick_xml::{NsReader, events::Event, name::ResolveResult};
    for before in ["Read ", "Read<text:s/>", "<![CDATA[Read ]]>"] {
        let f = deck(&format!(
            r#"<text:span><text:a xlink:href="{URL}" xmlns:loext="urn:ext">{before}<text:span loext:flag="retain">docs</text:span></text:a></text:span>"#
        ));
        for file in [
            f.set(FIRST, props! {Key::wire("italic")=>true}).unwrap(),
            f.set(LINK, props! {Key::wire("link")=>"none"}).unwrap(),
            f.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap(),
            replace(&f, "docs", "other"),
        ] {
            let xml = markup(&file);
            let mut reader = NsReader::from_str(&xml);
            let mut found = false;
            loop {
                match reader.read_event().unwrap() {
                    Event::Start(e) | Event::Empty(e)
                        if e.try_get_attribute("loext:flag").unwrap().is_some() =>
                    {
                        let (uri, _) = reader
                            .resolver()
                            .resolve_attribute(quick_xml::name::QName(b"loext:flag"));
                        assert!(
                            matches!(uri,ResolveResult::Bound(u) if u.as_ref()==b"urn:ext"),
                            "{xml}"
                        );
                        found = true;
                    },
                    Event::Eof => break,
                    _ => {},
                }
            }
            assert!(found);
        }
    }
}

fn displayed(file: &File) -> String {
    file.get("/slide[1]/shape[1]/p[1]")
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn find_uses_displayed_text_for_plain_styled_and_linked_whitespace() {
    for sep in ["  ", "\n", "\t \r\n", "&#32;  ", "&#xA;"] {
        let raw = format!("  Read{sep}docs   ");
        for body in [
            raw.clone(),
            format!("<text:span>{raw}</text:span>"),
            format!(r#"<text:a xlink:href="{URL}">{raw}</text:a>"#),
            format!("<![CDATA[{raw}]]>")
                .replace("&#32;", " ")
                .replace("&#xA;", "\n"),
        ] {
            let f = deck(&body);
            assert_eq!(displayed(&f), "Read docs", "{body:?}");
            assert_eq!(
                displayed(&replace(&f, "Read", "Show")),
                "Show docs",
                "{body:?}"
            );
            assert_eq!(
                displayed(&replace(&f, "Read docs", "New")),
                "New",
                "{body:?}"
            );
        }
    }
}

#[test]
fn consuming_a_visible_gap_also_consumes_its_collapsed_source() {
    for linked in [false, true] {
        let wrap = |word: &str| {
            if linked {
                format!(r#"<text:span><text:a xlink:href="{URL}">{word}</text:a></text:span>"#)
            } else {
                format!("<text:span>{word}</text:span>")
            }
        };
        for (left, gap, right) in [
            ("Read", " ", "docs"),
            ("Read", "\n   ", "docs"),
            ("Read", "<text:span>  </text:span>", "docs"),
            ("Read ", "", " docs"),
            ("Read ", "   ", " docs"),
            ("Read", "<text:s/>", "docs"),
        ] {
            let body = format!("{}{gap}{}!", wrap(left), wrap(right));
            let f = deck(&body);
            assert_eq!(displayed(&f), "Read docs!");
            for (old, new) in [
                ("Read docs", "New"),
                ("ad d", "X"),
                ("Read ", "See"),
                (" docs", ""),
                ("Read", "Show"),
            ] {
                let saved = replace(&f, old, new);
                assert_eq!(
                    displayed(&saved),
                    "Read docs!".replace(old, new),
                    "{body} {old:?}"
                );
            }
        }
    }
}

#[test]
fn moving_inline_text_never_expands_indentation_between_spans() {
    for gap in ["  ", "\n  ", "&#32;"] {
        let f = deck(&format!(
            r#"<text:a xlink:href="{URL}"><text:span>Read </text:span>{gap}<text:span> docs</text:span></text:a>!"#
        ));
        assert_eq!(displayed(&f), "Read docs!");
        for changed in [
            f.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap(),
            f.set(FIRST, props! {Key::wire("bold")=>true}).unwrap(),
            replace(&f, "docs", "docs"),
        ] {
            assert_eq!(displayed(&changed), "Read docs!");
        }
        assert_eq!(displayed(&replace(&f, "Read", "Show")), "Show docs!");
        assert_eq!(displayed(&replace(&f, "Read docs", "New")), "New!");
    }
}

#[test]
fn source_attribute_layout_survives_link_and_run_edits() {
    let private = "  xmlns:z = 'urn:other'\n z:extra = 'Keep &amp;  me'  ";
    for sep in ["  ", "\t", "\r\n "] {
        let anchor = format!(
            "<text:a xlink:href = '{URL}'{sep}xlink:type='simple'{private}>Read docs</text:a>"
        );
        for body in [
            anchor.clone(),
            format!("<text:span{private}>{anchor}</text:span>"),
            format!(
                "<text:a xlink:href='{URL}'><text:span{private}>Read docs</text:span></text:a>"
            ),
        ] {
            let file = deck(&body);
            for changed in [
                file.set(FIRST, props! {Key::wire("italic")=>true}).unwrap(),
                file.set(LINK, props! {Key::wire("link")=>TARGET}).unwrap(),
                file.set(FIRST, props! {Key::wire("text")=>"New"}).unwrap(),
                replace(&file, "Read", "Show"),
            ] {
                let xml = markup(&changed);
                assert!(xml.contains(private), "{xml}");
                if body.contains("xlink:type") {
                    assert!(xml.contains(&format!("{sep}xlink:type='simple'")));
                }
            }
        }
    }
}

#[test]
fn ordinary_span_keeps_its_lexemes_and_inherited_style_prefix() {
    let attrs = "  xmlns:z = 'urn:private'\t z:flag = 'unchanged'  z:style-name='keep'";
    for name in ["t", "text"] {
        let source = format!(
            r#"<text:span xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"{attrs}  {name}:style-name = 'T1' >Read docs</text:span>"#
        );
        let f = deck(&source);
        let changed = f.set(FIRST, props! {Key::wire("size")=>"19pt"}).unwrap();
        assert_eq!(
            prop(&reopen(&changed), FIRST, "size").as_deref(),
            Some("19pt")
        );
        let raw = markup(&changed);
        assert!(raw.contains(attrs), "{raw}");
        assert!(raw.contains(&format!("  {name}:style-name = '")));
        let edited = f
            .set(FIRST, props! {Key::wire("text")=>"One  two"})
            .unwrap();
        assert!(markup(&edited).contains(attrs));
        assert_eq!(displayed(&edited), "One  two");
    }
}

#[test]
fn moving_a_link_respects_shadowed_names_on_both_sides() {
    let ns = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    let mixed = format!(
        r#"<t:a xlink:href="{URL}" xmlns:t="{ns}" xmlns:text="urn:private">Read <t:span text:keep="private">docs</t:span></t:a>"#
    );
    for body in [
        mixed.clone(),
        format!("<text:span>{mixed}</text:span>"),
        format!(
            r#"<text:a xlink:href="{URL}"><text:span xmlns:xlink="urn:private" xlink:keep="private">Read docs</text:span></text:a>"#
        ),
        format!(
            r#"<text:a xlink:href="{URL}">Read <text:span xmlns:xlink="urn:private" xlink:keep="private">docs</text:span></text:a>"#
        ),
    ] {
        let file = deck(&body);
        for (changed, expected) in [
            (
                file.set(FIRST, props! {Key::wire("italic")=>true}).unwrap(),
                URL,
            ),
            (
                file.set(LINK, props! {Key::wire("url")=>TARGET}).unwrap(),
                TARGET,
            ),
            (replace(&file, "docs", "news"), URL),
        ] {
            let saved = reopen(&changed);
            assert_eq!(
                prop(&saved, FIRST, "link").as_deref(),
                Some(expected),
                "{}",
                markup(&saved)
            );
            assert!(markup(&saved).contains(r#":keep="private""#));
        }
    }
}

#[test]
fn new_space_controls_keep_the_text_namespace_under_a_shadowing_span() {
    let ns = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    let alias = format!(r#"xmlns:t="{ns}" xmlns:text="urn:private""#);
    let link = format!(
        r#"<t:a {alias} xlink:href="{URL}">Read <t:span text:keep="Y">docs</t:span></t:a>"#
    );
    for body in [
        link.clone(),
        format!("<text:span>{link}</text:span>"),
        format!(r#"<text:a xlink:href="{URL}">Read <t:span {alias}>docs</t:span></text:a>"#),
        format!(r#"<text:a xlink:href="{URL}"><t:span {alias}>Read docs</t:span></text:a>"#),
        format!(r#"<t:span {alias}>Read docs</t:span>"#),
    ] {
        let file = deck(&body);
        let saved = file
            .set(FIRST, props! {Key::wire("text")=>"Test  new"})
            .unwrap();
        assert_eq!(displayed(&reopen(&saved)), "Test  new", "{body}");
        let replacement = replace(&file, "docs", "new   words");
        assert_eq!(displayed(&replacement), "Read new   words", "{body}");
        let repeated = replacement
            .set(FIRST, props! {Key::wire("italic")=>true})
            .unwrap();
        assert_eq!(displayed(&reopen(&repeated)), "Read new   words", "{body}");
    }
}

#[test]
fn relocated_link_and_span_end_tags_retain_legal_spacing() {
    let close = "</text:a  >";
    let outer = "</text:span\n >";
    for body in [
        format!(r#"<text:span><text:a xlink:href="{URL}">Read docs{close}{outer}"#),
        format!(r#"<text:a xlink:href="{URL}"><text:span>Read docs{outer}{close}"#),
    ] {
        let changed = replace(&deck(&body), "Read", "Show");
        let xml = markup(&changed);
        assert!(xml.contains(close) && xml.contains(outer), "{xml}");
        assert_eq!(displayed(&changed), "Show docs");
    }
}

#[test]
fn edits_preserve_one_visible_gap_in_impress_and_in_the_paragraph() {
    let a = |text: &str| format!(r#"<text:a xlink:href="{URL}">{text}</text:a>"#);
    for body in [
        format!("{}{}", a("Read "), a(" docs")),
        format!(
            "<text:span>{}</text:span><text:span>{}</text:span>",
            a("Read "),
            a(" docs")
        ),
        "<text:span>Read </text:span><text:span> docs</text:span>".to_string(),
        a("<text:span>Read </text:span><text:span> docs</text:span>"),
    ] {
        let saved = replace(&deck(&body), "Read", "Show");
        assert_eq!(displayed(&saved), "Show docs");
        if body.contains("<text:a ") {
            assert!(!markup(&saved).contains("> docs"), "{}", markup(&saved));
        } else {
            assert!(markup(&saved).contains(&body.replace("Read", "Show")));
        }
    }
    let file = deck(&format!("{} {}!", a("Read"), a("docs")));
    assert_eq!(displayed(&replace(&file, "Read", "")), " docs!");
}

#[path = "projection.rs"]
mod projection;
