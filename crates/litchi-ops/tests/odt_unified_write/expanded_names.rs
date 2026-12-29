//! Namespace identity of the source outside newly appended paragraphs.
use super::{
    marks::{add, check, set},
    open_bytes, prop,
    regressions::document,
};
use litchi_ops::BatchItem;
use quick_xml::{
    NsReader,
    events::Event,
    name::{LocalName, ResolveResult},
};
use std::{
    collections::BTreeMap,
    io::{Cursor, Read},
    path::Path,
};

fn parts(bytes: &[u8]) -> (String, Option<String>) {
    if !bytes.starts_with(b"PK") {
        return (String::from_utf8(bytes.to_vec()).unwrap(), None);
    }
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut read = |name: &str| {
        let mut xml = String::new();
        zip.by_name(name).ok()?.read_to_string(&mut xml).unwrap();
        Some(xml)
    };
    (read("content.xml").unwrap(), read("styles.xml"))
}

fn ordinary(bytes: &[u8], name: &str) {
    let (xml, styles) = parts(bytes);
    let tree = litchi_odt::body::Tree::build(&xml, styles.as_deref()).unwrap();
    assert!(
        !tree.view(&xml, styles.as_deref()).has_rebound_prefixes(),
        "{name}"
    );
}

fn expanded((ns, local): (ResolveResult<'_>, LocalName<'_>)) -> String {
    let uri = match ns {
        ResolveResult::Bound(ns) => ns.0,
        ResolveResult::Unbound => b"",
        ResolveResult::Unknown(prefix) => panic!("unbound {prefix:?}"),
    };
    format!(
        "{{{}}}{}",
        std::str::from_utf8(uri).unwrap(),
        std::str::from_utf8(local.as_ref()).unwrap()
    )
}

// Compare every element by expanded name and ordinal among siblings of
// that name. Inserting a style or paragraph cannot shift unrelated paths.
fn names(xml: &str) -> BTreeMap<String, Vec<String>> {
    let mut reader = NsReader::from_str(xml);
    let mut counts = BTreeMap::<String, usize>::new();
    let mut nodes = BTreeMap::new();
    let mut path = String::new();
    let mut parents = Vec::new();
    loop {
        let event = reader.read_event().unwrap();
        let tag = match &event {
            Event::Start(t) | Event::Empty(t) => t,
            Event::End(_) => {
                path.truncate(parents.pop().unwrap());
                continue;
            },
            Event::Eof => return nodes,
            _ => continue,
        };
        let prior = path.len();
        let resolver = reader.resolver();
        path.push('/');
        path.push_str(&expanded(resolver.resolve_element(tag.name())));
        let count = counts.entry(path.clone()).or_default();
        *count += 1;
        path.push_str(&format!("[{count}]"));
        let mut attrs = Vec::new();
        for attr in tag.attributes().with_checks(false) {
            let key = attr.unwrap().key;
            if key.as_namespace_binding().is_none() {
                attrs.push(expanded(resolver.resolve_attribute(key)));
            }
        }
        attrs.sort_unstable();
        nodes.insert(path.clone(), attrs);
        if matches!(event, Event::Empty(_)) {
            path.truncate(prior);
        } else {
            parents.push(prior);
        }
    }
}

fn exercise(bytes: Vec<u8>, name: &str) {
    ordinary(&bytes, name);
    let (xml, styles) = parts(&bytes);
    let nodes = names(&xml);
    let previous_styles = styles.as_deref().map(names);
    let mut file = open_bytes(bytes).unwrap();
    let mut apply = |item: BatchItem<'_>| {
        let done = file
            .apply(&item)
            .unwrap_or_else(|e| panic!("{name} {item:?}: {}", e.message()));
        let path = done.value().path.as_deref().map(ToString::to_string);
        let after = done.into_file();
        let bytes = after.to_bytes().unwrap();
        ordinary(&bytes, name);
        let (xml, styles) = parts(&bytes);
        let current = names(&xml);
        for (path, attrs) in &nodes {
            assert_eq!(current.get(path), Some(attrs), "{name} {path} {item:?}");
        }
        if let Some(old) = &previous_styles {
            assert_eq!(&names(styles.as_deref().unwrap()), old, "{name}");
        }
        file = open_bytes(bytes).unwrap();
        (file.clone(), path)
    };
    let mut append = || {
        apply(add("/body", "paragraph", &[("text", "test")]))
            .1
            .unwrap()
    };
    let p = append();
    let q = append();
    let end = q.strip_prefix("/body/p[").unwrap().trim_end_matches(']');
    let extra = [append(), append(), append()];
    // Start with a paragraph edit so minimal flat documents get a slot
    // for their first generated style before adding standalone breaks.
    let (before, _) = apply(set(&p, &[("breakBefore", "column")]));
    check(&before, &p, &[("breakBefore", "column")]);
    let (after, _) = apply(set(&q, &[("breakAfter", "page")]));
    check(&after, &q, &[("breakAfter", "page")]);
    for (alias, r) in ["br", "break", "pagebreak"].into_iter().zip(extra) {
        let (page, path) = apply(add(&r, alias, &[("type", "page")]));
        let path = path.unwrap();
        check(&page, &path, &[("breakType", "page")]);
        let (column, _) = apply(set(&path, &[("breakType", "column")]));
        check(&column, &path, &[("breakType", "column")]);
    }
    let (result, path) = apply(add(
        &p,
        "comment",
        &[
            ("text", "Note"),
            ("author", "A"),
            ("date", "2026-12-28"),
            ("initials", "AA"),
            ("done", "true"),
            ("range", "true"),
            ("endParagraph", end),
        ],
    ));
    let path = path.unwrap();
    check(&result, &path, &[("done", "true"), ("range", "true")]);
    let id = prop(&result, &path, "id").unwrap();
    let (linked, reply) = apply(add(
        &q,
        "comment",
        &[("text", "Response"), ("parentId", &id)],
    ));
    check(&linked, &reply.unwrap(), &[("parentId", &id)]);
    let (changed, _) = apply(set(
        &path,
        &[
            ("text", "Other"),
            ("author", "B"),
            ("date", "2026-01-01"),
            ("initials", "BB"),
            ("resolved", "false"),
        ],
    ));
    check(&changed, &path, &[("text", "Other"), ("done", "false")]);
    let mut remove = BatchItem::new("remove");
    remove.path = Some(path.into());
    apply(remove);
    // Removing a single endpoint preserves a point on the surviving side.
    apply(add(
        &p,
        "comment",
        &[("text", "point"), ("range", "true"), ("endParagraph", end)],
    ));
    let mut endpoint = BatchItem::new("remove");
    endpoint.path = Some(p.clone().into());
    apply(endpoint);
}

#[test]
fn local_math_and_producer_names_are_ordinary() {
    for markup in [
        r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><annotation>x</annotation></math>"#,
        r#"<x:box xmlns:x="urn:extra"><x:annotation x:flag="1">term</x:annotation></x:box>"#,
        r#"<text:span text:style-name="B" xmlns:x="urn:extra" x:condition="1">abc</text:span>"#,
        r#"<producer:style xmlns:producer="urn:extra" producer:break-before="page"/>"#,
        r#"<text:span xmlns:x="urn:a"><text:span xmlns:x="urn:b" text:style-name="B" x:condition="1">abc</text:span></text:span>"#,
        r#"<text:span xmlns:y="urn:a"><text:span xmlns:y="urn:b">word</text:span></text:span>"#,
        r#"<box xmlns="urn:box"><math xmlns="http://www.w3.org/1998/Math/MathML"><annotation>term</annotation></math></box>"#,
    ] {
        let file = document("", &format!("<text:p>{markup}</text:p>"));
        exercise(file.to_bytes().unwrap(), markup);
    }
}

#[test]
fn tracked_documents_retain_their_expanded_names() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let mut folders = vec![
        root.join("test-data"),
        root.join("crates/litchi-odf/fuzz/corpus/parse_odt"),
        root.join("crates/litchi/fuzz/corpus/convert_office"),
    ];
    let mut count = 0;
    while let Some(folder) = folders.pop() {
        for entry in std::fs::read_dir(folder).unwrap() {
            let entry = entry.unwrap();
            let path = entry.path();
            if entry.file_type().unwrap().is_dir() {
                folders.push(path);
                continue;
            }
            if !matches!(
                path.extension().and_then(|e| e.to_str()),
                Some("odt" | "fodt")
            ) {
                continue;
            }
            let name = path.to_str().unwrap();
            let bytes = std::fs::read(&path).unwrap();
            if name.ends_with("writer-minimal-nasty.odt")
                || name.ends_with("signed_with_x509certificate_chain.odt")
            {
                // The external-entity and signed inputs cannot publish edits.
                ordinary(&bytes, name);
                if let Ok(file) = open_bytes(bytes.clone()) {
                    assert!(
                        file.apply(add("/body/p[1]", "comment", &[("done", "true")]))
                            .is_err(),
                        "{name}"
                    );
                    assert!(file.to_bytes().is_ok_and(|b| b == bytes));
                }
                continue;
            }
            exercise(bytes, name);
            count += 1;
        }
    }
    assert!(count >= 70);
}

#[test]
fn writer_spellings_and_ordinary_aliases_use_the_same_rule() {
    let original = super::comment_namespaces::source(
        r#"<text:p x:flag="Keep"><x:annotation>private</x:annotation></text:p>"#,
    );
    let mut xml = String::from_utf8(original.to_bytes().unwrap()).unwrap();
    for (key, alias) in [
        ("text", "t"),
        ("dc", "creator"),
        ("meta", "m"),
        ("style", "s"),
        ("fo", "fmt"),
        ("loext", "ext"),
        ("office", "o"),
    ] {
        xml = xml
            .replace(&format!("xmlns:{key}="), &format!("xmlns:{alias}="))
            .replace(&format!("<{key}:"), &format!("<{alias}:"))
            .replace(&format!("</{key}:"), &format!("</{alias}:"))
            .replace(&format!(" {key}:"), &format!(" {alias}:"));
    }
    exercise(xml.into_bytes(), "custom prefixes");
}

#[test]
fn writer_prefixes_are_reserved_in_both_parts() {
    let (content, _) = parts(&document("", "<text:p>one</text:p>").to_bytes().unwrap());
    for prefix in [
        "office",
        "text",
        "dc",
        "meta",
        "loext",
        "officeooo",
        "style",
        "fo",
    ] {
        let binding = format!(r#"xmlns:{prefix}="urn:custom""#);
        for (root, local) in [(&*binding, ""), ("", &*binding)] {
            let styles = format!(
                r#"<o:document-styles xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" {root}><o:styles {local}/></o:document-styles>"#
            );
            let tree = litchi_odt::body::Tree::build(&content, Some(&styles)).unwrap();
            assert!(
                tree.view(&content, Some(&styles)).has_rebound_prefixes(),
                "{styles}"
            );
        }
    }
}
