//! Paragraph and character style toggles through the DOC reader and editor.
#![cfg(feature = "doc")]

use litchi_ops::{File, Key, open_bytes, props};
use std::path::PathBuf;

mod agreement;
#[path = "../support/doc_operands.rs"]
mod operands;
use operands::can_skip;
mod segmentation;

const RUN: &str = "/body/p[1]/r[1]";
const KEYS: [&str; 4] = ["bold", "italic", "hidden", "dstrike"];
const OPCODES: [u16; 4] = [0x0835, 0x0836, 0x083c, 0x2a53];
const PLAIN: &[u8] = &[0x33, 0x2a, 0];
const STYLE: &[u8] = &[0x30, 0x4a, 15, 0];

// The fixture's Normal and Heading 1 Char records have 24 and 34 bytes of
// CHPX. Keep both record sizes and every CFB stream boundary unchanged.
fn styled_run(style: Option<usize>, character: bool, modifiers: &[u8]) -> Vec<u8> {
    let mut bytes =
        include_bytes!("../../../../test-data/ole/doc/HeaderFooterUnicode.doc").to_vec();
    let (offset, len) = if character { (11824, 34) } else { (11424, 24) };
    assert_eq!(bytes[offset - 2..offset], [len as u8, 0]);
    let mut group = Vec::new();
    for (index, opcode) in OPCODES.iter().enumerate() {
        group.extend(opcode.to_le_bytes());
        group.push(u8::from(style == Some(index)));
    }
    group.extend([0x43, 0x4a, 22, 0, 0x6d, 0x48, 9, 4, 0x73, 0x48, 9, 4]);
    if character {
        group.extend([0x50, 0x4a, 0, 0]);
        // Use unrelated shadow and outline flags to fill this style record.
        group.extend([0x39, 8, 0, 0x38, 8, 0]);
    }
    bytes[offset..offset + len].copy_from_slice(&group);

    replace_run_group(&mut bytes, &[modifiers, &[0x43, 0x4a, 32, 0]].concat());
    bytes
}

fn replace_run_group(bytes: &mut [u8], modifiers: &[u8]) {
    // Redirect only the first run of the CHPX FKP into its unused middle.
    let page = &mut bytes[3584..4096];
    assert_eq!(page[511], 33);
    let slot = usize::from(page[136]) * 2;
    assert_eq!(page[slot], 6);
    let mut direct = page[slot + 1..slot + 7].to_vec();
    direct.extend(modifiers);
    let start = 170;
    assert!(
        page[136..169]
            .iter()
            .all(|&p| usize::from(p) * 2 > start + direct.len())
    );
    page[136] = (start / 2) as u8;
    page[start] = direct.len() as u8;
    page[start + 1..][..direct.len()].copy_from_slice(&direct);
}

fn values(file: &File) -> [bool; 4] {
    let node = file.get(RUN).unwrap();
    KEYS.map(|key| {
        node.view()
            .format()
            .unwrap()
            .find(|p| p.key() == key)
            .is_some_and(|p| p.to_string() == "true")
    })
}

// An explicit output directory lets the independent LibreOffice test
// inspect the very same inputs and results as the Rust assertions.
fn export(name: &str, expected: [bool; 4], bytes: &[u8]) {
    if let Some(dir) = std::env::var_os("LITCHI_DOC_TOGGLE_OUTPUT") {
        let flags = expected
            .map(|v| if v { '1' } else { '0' })
            .into_iter()
            .collect::<String>();
        std::fs::write(
            PathBuf::from(dir).join(format!("{name}-{flags}.doc")),
            bytes,
        )
        .unwrap();
    }
}

fn check(name: &str, bytes: Vec<u8>, expected: [bool; 4]) {
    let source = open_bytes(bytes.clone()).unwrap();
    assert_eq!(values(&source), expected, "{name}");
    export(name, expected, &bytes);
    for (index, key) in KEYS.iter().enumerate() {
        for value in [false, true] {
            let props = props! { Key::wire(*key) => value };
            let changed = source
                .set(RUN, props.clone())
                .unwrap_or_else(|e| panic!("{name} {key}={value}: {e}"));
            let data = changed.to_bytes().unwrap();
            assert_eq!(
                data == bytes,
                value == expected[index] && can_skip(&bytes, index),
                "{name} {key}={value}"
            );
            let reopened = open_bytes(data.clone()).unwrap();
            let mut after = expected;
            after[index] = value;
            assert_eq!(values(&reopened), after, "{name} {key}={value}");
            if after != expected {
                export(&format!("{name}-{key}"), after, &data);
                assert!(reopened.set(RUN, props).unwrap().to_bytes().unwrap() == data);
            }
        }
    }
}

#[test]
fn paragraph_style_matrix() {
    let resets: [&[u8]; 4] = [&[], PLAIN, &[0x33, 0x2a, 1], &[0x32, 0x2a, 0]];
    for style in [None, Some(0), Some(1), Some(2), Some(3)] {
        for (reset, prefix) in resets.iter().enumerate() {
            for modifier in [
                Some((0, 0x81)),
                Some((0, 0x80)),
                Some((1, 0x81)),
                Some((2, 0x81)),
                Some((3, 0x81)),
                Some((0, 1)),
                None,
            ] {
                let mut direct = prefix.to_vec();
                let mut expected = [0, 1, 2, 3].map(|i| style == Some(i));
                if let Some((index, operand)) = modifier {
                    direct.extend(OPCODES[index].to_le_bytes());
                    direct.push(operand);
                    expected[index] = match operand {
                        0x81 => !expected[index],
                        0x80 => expected[index],
                        _ => true,
                    };
                }
                check(
                    &format!("paragraph-{style:?}-{reset}-{modifier:?}"),
                    styled_run(style, false, &direct),
                    expected,
                );
            }
        }
    }
}

#[test]
fn relative_toggles_use_the_style_even_after_plain() {
    for (index, opcode) in OPCODES.iter().enumerate() {
        for (i, prefix) in [
            PLAIN.to_vec(),
            [STYLE, PLAIN].concat(),
            [PLAIN, STYLE].concat(),
        ]
        .iter()
        .enumerate()
        {
            for operand in [0x80, 0x81] {
                let mut group = prefix.clone();
                group.extend(opcode.to_le_bytes());
                group.push(operand);
                let mut expected = [false; 4];
                expected[index] = operand == 0x80;
                check(
                    &format!("toggle-{index}-{i}-{operand}"),
                    styled_run(Some(index), i != 0, &group),
                    expected,
                );
            }
        }
    }
}

#[test]
fn a_plain_reset_requires_an_explicit_off() {
    let bytes = styled_run(None, false, &[0x33, 0x2a, 0, 0x35, 8, 1]);
    let file = open_bytes(bytes.clone()).unwrap();
    for key in &KEYS[1..] {
        let out = file.set(RUN, props! {Key::wire(*key) => false}).unwrap();
        assert!(out.to_bytes().unwrap() != bytes, "{key}");
    }
}

#[test]
fn a_direct_assignment_does_not_redefine_the_toggle_baseline() {
    for (index, opcode) in OPCODES.iter().enumerate() {
        for operand in [0x80, 0x81] {
            let [lo, hi] = opcode.to_le_bytes();
            let bytes = styled_run(Some(index), false, &[lo, hi, 0, lo, hi, operand]);
            let file = open_bytes(bytes).unwrap();
            assert_eq!(values(&file)[index], operand == 0x80);
        }
    }
}

#[test]
fn unknown_toggle_requires_a_literal_even_when_the_fallback_matches() {
    let bytes = styled_run(None, false, &[0x35, 8, 0x82]);
    let file = open_bytes(bytes.clone()).unwrap();
    let props = props! {Key::wire("bold") => false};
    let out = file.set(RUN, props.clone()).unwrap().to_bytes().unwrap();
    assert!(out != bytes);
    let after = open_bytes(out.clone()).unwrap();
    assert!(!values(&after)[0]);
    assert!(after.set(RUN, props).unwrap().to_bytes().unwrap() == out);
}

#[test]
fn paragraph_edits_replace_relative_toggles_in_batches_and_transactions() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let paragraph = "/body/p[1]";
    let bytes = styled_run(Some(0), false, &[0x33, 0x2a, 0, 0x35, 8, 0x81]);
    let file = open_bytes(bytes.clone()).unwrap();
    let props = Props::new().with(Key::wire("bold"), true);
    let mut item = BatchItem::new("set");
    item.path = Some(paragraph.into());
    item.props = Some(props.clone());
    let batch = file.batch(&[item], BatchMode::Atomic).unwrap().into_file();
    let tx = file
        .edit(|edit| {
            edit.set(paragraph, props.clone())?;
            Ok(())
        })
        .unwrap()
        .into_file();
    for output in [batch, tx] {
        let bytes = output.to_bytes().unwrap();
        let reopened = open_bytes(bytes.clone()).unwrap();
        assert!(values(&reopened)[0]);
        assert!(
            reopened
                .set(paragraph, props.clone())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
    assert!(file.to_bytes().unwrap() == bytes);
}

#[test]
fn resets_with_a_character_style_make_disputed_values_explicit() {
    for (index, key) in KEYS.iter().enumerate() {
        for (kind, reset) in [PLAIN, &[0x32, 0x2a, 0][..]].iter().enumerate() {
            // A reader that retains the character style still sees this
            // attribute enabled. Force either requested result to be clear.
            let bytes = styled_run(Some(index), true, &[STYLE, *reset].concat());
            let source = open_bytes(bytes.clone()).unwrap();
            for value in [false, true] {
                let props = props! { Key::wire(*key) => value };
                let data = source.set(RUN, props.clone()).unwrap().to_bytes().unwrap();
                if !value {
                    assert!(bytes != data, "{kind} {key}");
                }
                let after = open_bytes(data.clone()).unwrap();
                let mut expected = [false; 4];
                expected[index] = value;
                assert_eq!(values(&after), expected);
                assert!(after.set(RUN, props).unwrap().to_bytes().unwrap() == data);
                export(&format!("reset-{kind}-{key}"), expected, &data);
            }
        }
    }
}

#[test]
fn a_direct_toggle_before_a_reset_is_reasserted_once() {
    for (index, opcode) in OPCODES.iter().enumerate() {
        for value in [false, true] {
            let [lo, hi] = opcode.to_le_bytes();
            let modifiers = [lo, hi, u8::from(value), 0x33, 0x2a, 0];
            let bytes = styled_run(value.then_some(index), false, &modifiers);
            let file = open_bytes(bytes.clone()).unwrap();
            let out = file
                .set(RUN, props! { Key::wire(KEYS[index]) => value })
                .unwrap();
            let written = out.to_bytes().unwrap();
            assert!(bytes != written, "{}={value}", KEYS[index]);
            let repeated = open_bytes(written.clone())
                .unwrap()
                .set(RUN, props! {Key::wire(KEYS[index])=>value})
                .unwrap();
            assert!(repeated.to_bytes().unwrap() == written);
        }
    }
}
