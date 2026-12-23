//! Page layout shortcuts share the final logical section with section paths.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::{File, NewNode, Props};

#[path = "docx_layout/warnings.rs"]
mod warnings;

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|entry| entry.key() == key)
        .map(|entry| entry.to_string())
}

#[test]
fn root_layout_and_other_parts_commit_and_undo_together() {
    let file = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("section")
                .with_props(Props::from_wire([("marginTop", "1cm")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let before = file.to_bytes().unwrap();
    let first = value(&file, "/section[1]", "marginTop");
    let props = Props::from_wire([
        ("title", "Two sections"),
        ("updateFields", "true"),
        ("docGrid.type", "lines"),
        ("docGrid.linePitch", "320"),
        ("docGrid.charSpace", "-1"),
        ("marginTop", "2cm"),
        ("columns.separator", "true"),
        ("orientation", "landscape"),
        ("pageWidth", "11in"),
        ("pageHeight", "8.5in"),
        ("sectPr", "present"),
    ]);
    let edit = file
        .edit(|tx| tx.set("/", props.clone()))
        .unwrap_or_else(|e| panic!("{e}"));
    let after = edit.file();
    assert_eq!(
        before,
        edit.patch()
            .inverse()
            .apply(after)
            .unwrap()
            .to_bytes()
            .unwrap()
    );
    let bytes = after.to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert_eq!(
        value(&reopened, "/", "title").as_deref(),
        Some("Two sections")
    );
    assert_eq!(
        value(&reopened, "/", "updateFields").as_deref(),
        Some("true")
    );
    assert_eq!(value(&reopened, "/section[1]", "marginTop"), first);
    assert_ne!(value(&reopened, "/section[2]", "marginTop"), first);
    for (key, expected) in [
        ("docGrid.linePitch", "320"),
        ("docGrid.type", "lines"),
        ("docGrid.charSpace", "-1"),
        ("orientation", "landscape"),
        ("columns.separator", "true"),
    ] {
        assert_eq!(
            value(&reopened, "/section[2]", key).as_deref(),
            Some(expected)
        );
    }
    assert_eq!(reopened.set("/", props).unwrap().to_bytes().unwrap(), bytes);
}

#[test]
fn root_layout_matches_section_in_both_key_orders() {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    let mut keys = [
        ("orientation", "landscape"),
        ("pageHeight", "8in"),
        ("marginLeft", "1cm"),
    ];
    let expected = file
        .set("/section[1]", Props::from_wire(keys))
        .unwrap()
        .to_bytes()
        .unwrap();
    for _ in 0..2 {
        let changed = file.set("/", Props::from_wire(keys)).unwrap();
        assert_eq!(changed.to_bytes().unwrap(), expected);
        keys.reverse();
    }
    let mut conflict = [
        ("orientation", "portrait"),
        ("pageWidth", "16in"),
        ("pageHeight", "8in"),
    ];
    for _ in 0..2 {
        assert!(file.set("/", Props::from_wire(conflict)).is_err());
        conflict.reverse();
    }
    for keys in [
        [("sectPr", "absent"), ("title", "test")],
        [("pageWidth", "1in"), ("PAGEWIDTH", "1in")],
        [("docGrid.linePitch", "0"), ("marginTop", "1cm")],
    ] {
        assert!(file.set("/", Props::from_wire(keys)).is_err());
    }
}

#[test]
fn dump_warns_once_for_layout_missing_from_the_replay_template() {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    assert!(file.dump().unwrap().warnings().is_empty());
    let changed = file
        .set(
            "/",
            Props::from_wire([("docGrid.linePitch", "330"), ("marginLeft", "1cm")]),
        )
        .unwrap();
    let dump = changed.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    assert!(
        dump.warnings()[0]
            .message()
            .contains("page layout of the final section")
    );
}
