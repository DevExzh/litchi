//! The layer table specifies effective native and LibreOffice values in
//! bold, italic, hidden and double-strike order. It includes repeated
//! relative operands within a style and across parent/child style changes.
use super::fixtures;
use litchi_ops::{Key, open_bytes, props};
use std::collections::HashMap;

const RUN: &str = "/body/p[1]/r[1]";
const KEYS: [&str; 4] = ["bold", "italic", "hidden", "dstrike"];

use super::operands::resolved as values;

#[test]
fn toggle_references_remain_fixed_within_a_style() {
    let mut expected: HashMap<_, _> = include_str!("toggles.cases")
        .lines()
        .map(|row| {
            let mut parts = row.split_whitespace();
            let name = parts.next().unwrap();
            let native = parts.next().unwrap();
            let office = parts.next().unwrap();
            let single = parts.next() == Some("single");
            (name, (native, office, single))
        })
        .collect();
    assert_eq!(expected.len(), 872);
    for row in include_str!("layers.cases").lines() {
        let (name, bytes) = fixtures::case(row);
        let Some((native, office, single)) = expected.remove(name) else {
            continue;
        };
        let file = open_bytes(bytes.clone()).unwrap();
        let original = values(&file);
        for (i, key) in KEYS.iter().enumerate() {
            assert_eq!(original[i], native.as_bytes()[i] == b'1', "{name} {key}");
            for value in [false, true] {
                let property = props! {Key::wire(*key)=>value};
                let edit = file.set(RUN, property.clone());
                // The two strike types share a single display slot in
                // Writer. An active single strike must never be lost.
                if single && *key == "dstrike" && (value || edit.is_err()) {
                    let refusal = edit.unwrap_err();
                    assert_eq!(refusal.property_wire(), Some("strike"), "{name}");
                    assert!(file.to_bytes().unwrap() == bytes);
                    continue;
                }
                let output = edit
                    .unwrap_or_else(|e| panic!("{name} {key}={value} {e}"))
                    .to_bytes()
                    .unwrap();
                assert_eq!(
                    output == bytes,
                    original[i] == value
                        && (office.as_bytes()[i] == b'1') == value
                        && super::operands::can_skip(&bytes, i, value),
                    "{name} {key}={value}"
                );
                let mut wanted = original;
                wanted[i] = value;
                let after = open_bytes(output.clone()).unwrap();
                super::operands::check_display(&after, key, value);
                assert_eq!(values(&after), wanted, "{name} {key}={value}");
                assert!(
                    after.set(RUN, property).unwrap().to_bytes().unwrap() == output,
                    "{name} {key}={value}"
                );
            }
        }
    }
    assert!(expected.is_empty());
}

#[test]
fn revision_history_underline_and_relative_sizes_keep_the_original_edit_range() {
    let mut count = 0;
    for row in include_str!("spans.cases").lines() {
        let (name, bytes) = fixtures::case(row);
        if ![
            "bold-",
            "italic-",
            "hidden-",
            "highlight-",
            "size-",
            "inc",
            "mul",
            "kul",
            "rev",
            "ref",
        ]
        .iter()
        .any(|prefix| name.starts_with(prefix))
        {
            continue;
        }
        let prefix_only = name.starts_with("highlight-")
            || name.starts_with("mul")
            || name.starts_with("inc") && !name.starts_with("inc-merge");
        let file = open_bytes(bytes).unwrap();
        let selected = file
            .get(RUN)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap()
            .into_owned();
        assert_eq!(selected.len(), if prefix_only { 2 } else { 80 }, "{name}");
        for key in ["italic", "bold"] {
            let property = props! {Key::wire(key)=>true};
            let output = file.set(RUN, property.clone()).unwrap().to_bytes().unwrap();
            let after = open_bytes(output.clone()).unwrap();
            let node = after.get(RUN).unwrap();
            assert_eq!(
                node.view().text().unwrap().unwrap(),
                selected,
                "{name} {key}"
            );
            assert!(values(&after)[usize::from(key == "italic")], "{name} {key}");
            assert!(after.set(RUN, property).unwrap().to_bytes().unwrap() == output);
        }
        count += 1;
    }
    assert_eq!(count, 69);
}

#[test]
fn matching_first_underline_is_not_a_match_for_the_full_range() {
    let row = include_str!("spans.cases")
        .lines()
        .find(|row| row.starts_with("kul\t"))
        .unwrap();
    let (_, bytes) = fixtures::case(row);
    let file = open_bytes(bytes.clone()).unwrap();
    let property = props! {Key::wire("underline")=>"dotDotDash"};
    let edited = file.set(RUN, property.clone()).unwrap().to_bytes().unwrap();
    assert!(edited != bytes);
    let reopened = open_bytes(edited.clone()).unwrap();
    assert!(reopened.set(RUN, property).unwrap().to_bytes().unwrap() == edited);
}
