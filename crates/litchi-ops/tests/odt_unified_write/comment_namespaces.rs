//! Namespace declarations around Writer annotations and their end markers.
use super::{File, Placement, marks::check, regressions::document};
use litchi_ops::{BatchItem, BatchMode};
use quick_xml::{NsReader, events::Event, name::ResolveResult};

const P: &str = "/body/p[1]";
const Q: &str = "/body/p[2]";
const C: &str = "/body/p[1]/comment[1]";
const EXT: &str = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
const OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const DC: &str = "http://purl.org/dc/elements/1.1/";
const META: &str = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0";

fn xml(file: &File) -> String {
    String::from_utf8(file.to_bytes().unwrap()).unwrap()
}

// Resolve both element and attribute names independently of the body index.
// Allow new namespace declarations, but require the same expanded names.
fn names(file: &File) -> Vec<String> {
    let source = xml(file);
    let mut reader = NsReader::from_str(&source);
    let mut result = Vec::new();
    let mut depth = 0;
    loop {
        let event = reader.read_event().unwrap();
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let resolver = reader.resolver();
                let (ns, local) = resolver.resolve_element(tag.name());
                assert!(!matches!(ns, ResolveResult::Unknown(_)), "{tag:?}");
                let marker = matches!(local.as_ref(), b"annotation" | b"annotation-end");
                if marker {
                    assert!(matches!(&ns, ResolveResult::Bound(uri) if uri.0 == OFFICE.as_bytes()));
                }
                let inside = marker || depth > 0;
                if inside {
                    result.push(format!("{ns:?} {local:?}"));
                }
                let mut attrs = std::collections::HashSet::new();
                for attr in tag.attributes() {
                    let attr = attr.unwrap();
                    if attr.key.as_namespace_binding().is_some() {
                        continue;
                    }
                    let (ns, local) = resolver.resolve_attribute(attr.key);
                    assert!(!matches!(ns, ResolveResult::Unknown(_)), "{tag:?}");
                    let key = format!("{ns:?} {local:?}");
                    assert!(attrs.insert(key.clone()), "{key} in {tag:?}");
                    if inside {
                        result.push(key);
                    }
                }
                if inside && matches!(event, Event::Start(_)) {
                    depth += 1;
                }
            },
            Event::End(_) if depth > 0 => depth -= 1,
            Event::Eof => return result,
            _ => {},
        }
    }
}

fn scoped() -> File {
    document(
        "",
        &format!(
            r#"<text:p xmlns:j="{EXT}" xmlns:dc="{DC}" xmlns:meta="{META}" xmlns:x="urn:one" xmlns:unused="urn:none" xmlns="urn:default">a<office:annotation office:name="1" j:resolved="true"><dc:creator>Alice</dc:creator><meta:creator-initials>AB</meta:creator-initials><text:p x:info="Keep">note</text:p><extra/><x:local xmlns:x="urn:local"/></office:annotation>b</text:p><text:p xmlns:office="urn:shadow" xmlns:x="urn:other" xmlns:z="urn:end">c<office:annotation-end xmlns:office="{OFFICE}" office:name="1" z:flag="yes"/>d</text:p>"#
        ),
    )
}

#[test]
fn removing_either_endpoint_carries_only_needed_declarations() {
    let file = scoped();
    let original = names(&file);
    for path in [P, Q] {
        let mut item = BatchItem::new("remove");
        item.path = Some(path.into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let done = file.batch([&item], mode).unwrap();
            let changed = done.file();
            assert_eq!(names(changed), original);
            check(
                changed,
                C,
                &[
                    ("text", "note"),
                    ("done", "true"),
                    ("author", "Alice"),
                    ("initials", "AB"),
                    ("range", "false"),
                ],
            );
            let raw = xml(changed);
            assert_eq!(raw.matches("xmlns:unused").count(), usize::from(path == Q));
            assert!(raw.contains(r#"<x:local xmlns:x="urn:local"/>"#));
            assert_eq!(
                done.patch()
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

#[test]
fn reversed_and_moved_markers_retain_expanded_names() {
    let file = scoped();
    for changed in [
        file.swap(P, Q).unwrap(),
        file.move_to(P, Placement::after(Q).unwrap()).unwrap(),
        file.move_to(Q, Placement::Start).unwrap(),
    ] {
        assert_eq!(names(&changed), names(&file));
    }
}

#[test]
fn moved_point_and_unpaired_annotation_keep_local_bindings() {
    for end in ["", r#"<office:annotation-end office:name="1"/>"#] {
        let file = document(
            "",
            &format!(
                r#"<text:p xmlns:j="urn:other">x</text:p><text:p xmlns:j="{EXT}"><office:annotation office:name="1" j:resolved="true"><text:p>note</text:p></office:annotation>{end}</text:p>"#
            ),
        );
        let mut item = BatchItem::new("move");
        item.path = Some("/body/p[2]/comment[1]".into());
        item.to = Some(P.into());
        let changed = file.batch([&item], BatchMode::Atomic).unwrap();
        assert_eq!(names(changed.file()), names(&file));
        check(changed.file(), C, &[("done", "true")]);
    }
}

#[test]
fn moving_a_detached_reply_does_not_copy_the_removed_attributes_binding() {
    let file = document(
        "",
        &format!(
            r#"<text:p xmlns:j="{EXT}"><office:annotation office:name="1"><text:p>parent</text:p></office:annotation><office:annotation office:name="2" j:parent-name="1"><text:p>reply</text:p></office:annotation>x</text:p><text:p>y<office:annotation-end office:name="2"/></text:p>"#
        ),
    );
    let copy = file.remove(P).unwrap();
    check(&copy, C, &[("text", "reply"), ("range", "false")]);
    assert!(!xml(&copy).contains("xmlns:j"));
    assert!(!xml(&copy).contains("parent-name"));
    names(&copy);
}

const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const REPLY: &str = "/body/p[1]/comment[2]";

fn shadowed(prefix: &str) -> File {
    let tag = if prefix == "text" { "t:p" } else { "text:p" };
    let paragraph = format!(
        r#"<{tag} xmlns:t="{TEXT}" xmlns:{prefix}="urn:foreign">a</{tag}><text:p xmlns:office="urn:other">b</text:p>"#
    );
    let source = xml(&document("", &paragraph)).replace(
        "<office:document ",
        &format!(r#"<office:document xmlns:loext="{EXT}" xmlns:meta="{META}" xmlns:dc="{DC}" "#),
    );
    super::open_bytes(source.into_bytes()).unwrap()
}

fn original_and_reply(file: &File, mode: BatchMode) -> File {
    use super::marks::add;
    let items = [
        add(
            P,
            "comment",
            &[
                ("text", "parent"),
                ("initials", "AB"),
                ("author", "Alice"),
                ("date", "2025-02-20"),
                ("done", "true"),
                ("range", "true"),
                ("endParagraph", "2"),
            ],
        ),
        add(P, "comment", &[("text", "reply"), ("parentId", "1")]),
    ];
    let commit = file.batch(&items, mode).unwrap();
    super::open_bytes(commit.file().to_bytes().unwrap()).unwrap()
}

#[test]
fn added_markers_bind_all_names_in_their_own_paragraphs() {
    let expected = names(&original_and_reply(
        &document("", "<text:p>a</text:p><text:p>b</text:p>"),
        BatchMode::Atomic,
    ));
    for prefix in ["loext", "office", "dc", "meta", "text"] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changed = original_and_reply(&shadowed(prefix), mode);
            assert_eq!(names(&changed), expected, "{prefix}");
            check(
                &changed,
                C,
                &[
                    ("text", "parent"),
                    ("author", "Alice"),
                    ("initials", "AB"),
                    ("date", "2025-02-20"),
                    ("done", "true"),
                    ("id", "1"),
                    ("endParagraph", "2"),
                ],
            );
            check(&changed, REPLY, &[("text", "reply"), ("parentId", "1")]);
            let remaining = changed.remove(C).unwrap();
            names(&remaining);
            check(&remaining, C, &[("text", "reply")]);
            assert!(!xml(&remaining).contains("parent-name"));
        }
    }
}

#[test]
fn replacing_comment_text_and_fields_observes_the_parent_scope() {
    use super::marks::{add, apply, set};
    let values = [
        ("text", "new"),
        ("author", "Alice"),
        ("date", "2025-02-21"),
        ("initials", "AB"),
        ("done", "true"),
    ];
    let change = |base: &File| {
        let file = apply(base, &[add(P, "comment", &[("text", "before")])]);
        let copy = apply(&file, &[set(C, &values)]);
        check(&copy, C, &values);
        assert_eq!(xml(&copy), xml(&apply(&copy, &[set(C, &values)])));
        names(&copy)
    };
    let expected = change(&document("", "<text:p>p</text:p>"));
    for prefix in ["dc", "meta", "loext", "office", "text"] {
        assert_eq!(change(&shadowed(prefix)), expected, "{prefix}");
    }
}

#[test]
fn a_local_office_alias_pairs_named_and_unnamed_parents() {
    use super::marks::{add, apply};
    for name in [r#"o:name="1""#, ""] {
        let end = if name.is_empty() {
            ""
        } else {
            r#"<o:annotation-end o:name="1"/>"#
        };
        let file = document(
            "",
            &format!(
                r#"<text:p xmlns:office="urn:shadow" xmlns:o="{OFFICE}"><o:annotation {name}><text:p>note</text:p></o:annotation>{end}rest</text:p>"#
            ),
        );
        let added = apply(
            &file,
            &[add(P, "comment", &[("text", "reply"), ("parentId", "1")])],
        );
        let parsed = names(&added);
        assert_eq!(
            parsed
                .iter()
                .filter(|s| s.contains(OFFICE) && s.contains("\"name\""))
                .count(),
            4
        );
        check(&added, REPLY, &[("parentId", "1")]);
        let remaining = added.remove(C).unwrap();
        assert!(!xml(&remaining).contains("o:annotation-end"));
    }
}

#[test]
fn state_does_not_shadow_a_foreign_descendant() {
    use super::marks::{apply, set};
    let file = document(
        "",
        r#"<text:p xmlns:loext="urn:foreign"><office:annotation><text:p loext:value="untouched">note</text:p></office:annotation></text:p>"#,
    );
    let changed = apply(&file, &[set(C, &[("resolved", "true")])]);
    check(&changed, C, &[("done", "true")]);
    assert!(
        names(&changed)
            .iter()
            .any(|s| s.contains("urn:foreign") && s.contains("value"))
    );
}

#[test]
fn fields_edit_only_their_bound_header_element() {
    use super::marks::{apply, set};
    let file = document(
        "",
        &format!(
            r#"<text:p xmlns:dc="urn:foreign" xmlns:d="{DC}"><office:annotation><dc:creator>other</dc:creator><d:creator>Alice</d:creator><text:p>note</text:p></office:annotation></text:p>"#
        ),
    );
    check(&file, C, &[("author", "Alice")]);
    let changed = apply(&file, &[set(C, &[("author", "Bob")])]);
    check(&changed, C, &[("author", "Bob")]);
    assert!(xml(&changed).contains("<dc:creator>other</dc:creator><d:creator>Bob</d:creator>"));
    names(&changed);
}

#[test]
fn replacing_body_text_keeps_markers_from_nested_spans() {
    use super::marks::{apply, set};
    let file = document(
        "",
        &format!(
            r#"<text:p><text:span xmlns:j="{EXT}" xmlns:x="urn:foreign">a<office:annotation office:name="a" j:resolved="true"><text:p>note</text:p></office:annotation>b<office:annotation-end office:name="a" x:tag="keep"/></text:span></text:p>"#
        ),
    );
    let changed = apply(&file, &[set(P, &[("text", "AB")])]);
    assert_eq!(names(&changed), names(&file));
    check(&changed, C, &[("done", "true"), ("text", "note")]);
}

#[test]
fn aliased_metadata_does_not_leak_into_the_text() {
    use super::marks::{apply, set};
    let file = document(
        "",
        &format!(
            r#"<text:p xmlns:d="{DC}" xmlns:m="{META}" xmlns:o="{OFFICE}"><o:annotation><d:creator>Alice</d:creator><m:creator-initials>AB</m:creator-initials><text:p>note</text:p></o:annotation>body</text:p>"#
        ),
    );
    check(
        &file,
        C,
        &[("author", "Alice"), ("initials", "AB"), ("text", "note")],
    );
    check(&file, P, &[("text", "body")]);
    let changed = apply(&file, &[set(C, &[("author", "Bob"), ("text", "new")])]);
    check(
        &changed,
        C,
        &[("author", "Bob"), ("initials", "AB"), ("text", "new")],
    );
    assert_eq!(names(&changed), names(&file));
}
