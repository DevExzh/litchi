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
