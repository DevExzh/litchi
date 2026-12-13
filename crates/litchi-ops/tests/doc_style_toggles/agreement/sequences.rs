//! A compact table of CHPX instructions. Each row supplies paragraph,
//! parent character style, child character style, direct modifiers, then
//! expected native and LibreOffice values in bold/italic/hidden/dstrike
//! order and the Markdown emphasis delimiter (a dash means none).
use super::{CHECKS, CHILD, KEYS, PLAIN, RUN, STYLE, document, toggle, values};
use litchi_core::Position;
use litchi_doc::body_text::{CharacterProperty, TextTarget};
use litchi_doc::formatting::{Assignment, RunValue};
use litchi_ops::{Key, open_bytes, props};

fn modifiers(input: &str) -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut codes = input.bytes();
    while let Some(code) = codes.next() {
        match code {
            b'-' => (),
            b'P' => bytes.extend(STYLE),
            b'C' => bytes.extend(CHILD),
            b'H' => bytes.extend([0x30, 0x4a, 17, 0]),
            b'D' => bytes.extend([0x30, 0x4a, 10, 0]),
            b'!' => bytes.extend(PLAIN),
            b'~' => bytes.extend([0x32, 0x2a, 0]),
            b'[' => bytes.extend([7, 0x48, 2, 0]),
            b'|' => bytes.extend([0x83, 0x2a, 1]),
            b']' => bytes.extend([0x89, 0xca, 7, 1, 0, 0, 0, 0, 0, 0]),
            _ => {
                let operand = match codes.next().unwrap() {
                    b'0' => 0,
                    b'1' => 1,
                    b'=' => 0x80,
                    b'^' => 0x81,
                    _ => panic!("bad toggle in {input}"),
                };
                if code == b's' {
                    bytes.extend([0x37, 8, operand]);
                } else {
                    let index = b"bihd".iter().position(|&v| v == code).unwrap();
                    bytes.extend(toggle(index, operand));
                }
            },
        }
    }
    bytes
}

fn flags(s: &str) -> [bool; 4] {
    let bytes: [u8; 4] = s.as_bytes().try_into().unwrap();
    bytes.map(|v| v == b'1')
}

fn matrix(data: &str, count: usize) {
    assert_eq!(data.lines().count(), count);
    for (number, row) in data.lines().enumerate() {
        let [para, parent, child, direct, native, office, _delimiter]: [&str; 7] = row
            .split_whitespace()
            .collect::<Vec<_>>()
            .try_into()
            .unwrap();
        let bytes = document(
            &modifiers(para),
            &modifiers(parent),
            &modifiers(child),
            &modifiers(direct),
        );
        let input = open_bytes(bytes.clone()).unwrap();
        let package = litchi_doc::Package::from_bytes(&bytes).unwrap();
        let target = TextTarget::BodySpan {
            paragraph: Position::new(0),
            start: 0,
            end: 1,
        };
        let native = flags(native);
        let office = flags(office);
        assert_eq!(values(&input), native, "{number} {row}");
        for (i, key) in KEYS.iter().enumerate() {
            for value in [false, true] {
                let prop = props! {Key::wire(*key)=>value};
                let result = input.set(RUN, prop.clone()).unwrap().to_bytes().unwrap();
                assert_eq!(
                    bytes == result,
                    native[i] == value
                        && office[i] == value
                        && super::super::can_skip(&bytes, i, value),
                    "{number} {row} {key}={value}"
                );
                let assignment = match i {
                    0 => Assignment::Toggle(target, CharacterProperty::Bold, value),
                    1 => Assignment::Toggle(target, CharacterProperty::Italic, value),
                    2 => Assignment::Run(target, RunValue::Hidden(value)),
                    _ => Assignment::Run(target, RunValue::DoubleStrike(value)),
                };
                let commit = package
                    .edit_with_formatting(Default::default(), &[assignment])
                    .unwrap()
                    .commit()
                    .unwrap();
                assert_eq!(
                    commit.diagnostics().changed(),
                    bytes != result,
                    "native {number} {row} {key}={value}"
                );
                assert_eq!(
                    commit.into_package().to_bytes().unwrap() == bytes,
                    bytes == result
                );
                let mut expected = native;
                expected[i] = value;
                let reopened = open_bytes(result.clone()).unwrap();
                super::super::operands::check_display(&reopened, key, value);
                assert_eq!(values(&reopened), expected, "{number} {row} {key}={value}");
                let doc = litchi_doc::Package::from_bytes(&result).unwrap().document();
                let paragraphs = doc.paragraphs().unwrap();
                let run = paragraphs[0].iter_runs().next().unwrap();
                assert!(
                    doc.formatting_spans(run)
                        .unwrap()
                        .iter()
                        .all(|span| span.has_toggle_value(CHECKS[i], value)),
                    "{number} {row} {key}={value}"
                );
                assert!(
                    reopened.set(RUN, prop).unwrap().to_bytes().unwrap() == result,
                    "{number} {row} {key}={value}"
                );
            }
        }
    }
}

#[test]
fn single_strike_does_not_redefine_the_double_strike_reference() {
    matrix(include_str!("strike.cases"), 192);
}

#[test]
fn resets_require_a_subsequent_literal() {
    matrix(include_str!("reset.cases"), 200);
}

#[test]
fn ordered_style_and_revision_operands() {
    matrix(include_str!("ordered.cases"), 480);
}

#[test]
#[cfg(feature = "markdown")]
fn markdown_uses_the_original_inline_emphasis() {
    use litchi_ops::markdown::ToMarkdown;
    for data in [
        include_str!("strike.cases"),
        include_str!("reset.cases"),
        include_str!("ordered.cases"),
    ] {
        for row in data.lines() {
            let [para, parent, child, direct, _, _, delimiter]: [&str; 7] = row
                .split_whitespace()
                .collect::<Vec<_>>()
                .try_into()
                .unwrap();
            let bytes = document(
                &modifiers(para),
                &modifiers(parent),
                &modifiers(child),
                &modifiers(direct),
            );
            let file = open_bytes(bytes).unwrap();
            let text = file
                .get(RUN)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap()
                .into_owned();
            assert_eq!(
                text,
                "This is a fairly simple word document, over two pages, with headers and footers."
            );
            let markup = if delimiter == "-" { "" } else { delimiter };
            let markdown = file.to_markdown().unwrap();
            assert_eq!(
                markdown.lines().next().unwrap(),
                format!("{markup}{text}{markup}"),
                "{row}"
            );
        }
    }
}
