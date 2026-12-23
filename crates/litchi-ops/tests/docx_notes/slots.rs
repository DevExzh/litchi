//! General and script-specific formatting can be specified in either order.

use super::{notes, open, package, part, props};
use litchi_ops::{
    BatchItem, BatchMode, ItemResult, NewNode,
    batch::{Options, Unsupported},
};

#[test]
fn general_and_specific_note_properties_compose() {
    let mut keys = [
        ("font", "General"),
        ("font.cs", "Script"),
        ("font.ea", "East"),
        ("bold", "true"),
        ("bold.cs", "true"),
        ("size", "9"),
        ("size.cs", "9"),
        ("italic", "true"),
        ("italic.cs", "false"),
    ];
    for kind in ["footnote", "endnote"] {
        let bytes = package(kind, &notes(kind, "<w:r><w:t>One</w:t></w:r>"), false);
        let file = open(false, bytes.clone());
        let path = format!("/{kind}s/{kind}[1]");
        for _ in 0..2 {
            let changed = file.set(path.as_str(), props(&keys)).unwrap();
            let expected = changed.to_bytes().unwrap();
            let xml = part(&expected, &format!("word/{kind}s.xml"));
            for pattern in [
                r#"w:ascii="General""#,
                r#"w:cs="Script""#,
                r#"w:eastAsia="East""#,
                "<w:b/>",
                "<w:bCs/>",
                r#"<w:sz w:val="18"/>"#,
                r#"<w:szCs w:val="18"/>"#,
                "<w:i/>",
                r#"<w:iCs w:val="0"/>"#,
            ] {
                assert!(xml.contains(pattern), "{pattern} in {xml}");
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let mut item = BatchItem::new("set");
                item.path = Some(path.as_str().into());
                item.props = Some(props(&keys));
                let commit = file
                    .batch_with(
                        [item],
                        &Options::new().mode(mode).unsupported(Unsupported::Warn),
                    )
                    .unwrap();
                assert!(
                    matches!(&commit.value()[0], ItemResult::Applied(a) if a.warnings.is_empty())
                );
                assert_eq!(commit.file().to_bytes().unwrap(), expected);
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    bytes
                );
            }
            keys.reverse();
            assert_eq!(
                changed
                    .set(path.as_str(), props(&keys))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                expected
            );
        }
    }
}

#[test]
fn specific_slots_override_general_values_on_add_and_set() {
    let file = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .add("/body", NewNode::wire("paragraph"))
        .unwrap()
        .file;
    let mut keys = [
        ("font", "General"),
        ("font.latin", "Latin"),
        ("bold.cs", "false"),
        ("bold", "true"),
        ("size", "9pt"),
        ("size.cs", "12pt"),
    ];
    for _ in 0..2 {
        let added = file
            .add(
                "/body/p[1]",
                NewNode::wire("footnote")
                    .with_props(props(&keys).with(litchi_ops::Key::wire("text"), "One"))
                    .unwrap(),
            )
            .unwrap();
        let bytes = added.file.to_bytes().unwrap();
        let xml = part(&bytes, "word/footnotes.xml");
        for pattern in [
            r#"w:ascii="Latin""#,
            r#"w:cs="General""#,
            r#"<w:szCs w:val="24"/>"#,
            r#"<w:bCs w:val="0"/>"#,
        ] {
            assert!(xml.contains(pattern), "{pattern} in {xml}");
        }
        keys.reverse();
        assert_eq!(
            added
                .file
                .set(&added.path, props(&keys))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}
