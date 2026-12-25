//! Formulas of conditional formats and validations take values, not ranges.
use super::{NewNode, reopen, stream, workbook};
use litchi_ops::Key;

/// The formula tokens of the workbook's first `CF` record.
fn condition(bytes: &[u8]) -> Vec<u8> {
    let (mut at, mut found) = (0, None);
    while let Some(header) = bytes.get(at..at + 4) {
        let kind = u16::from_le_bytes([header[0], header[1]]);
        let length = usize::from(u16::from_le_bytes([header[2], header[3]]));
        if kind == 0x01b1 {
            found.get_or_insert(&bytes[at + 4..at + 4 + length]);
        }
        at += 4 + length;
    }
    let record = found.expect("a CF record");
    let length = usize::from(u16::from_le_bytes([record[2], record[3]]));
    record[record.len() - length..].to_vec()
}

#[test]
fn an_expression_rule_compares_values() {
    let rule = NewNode::wire("conditionalFormatting")
        .prop(Key::wire("type"), "expression")
        .prop(Key::wire("formula"), "C2>B2")
        .prop(Key::wire("ref"), "C2:C4")
        .prop(Key::wire("fill"), "FFFF00");
    let file = reopen(&workbook().add("/Sheet1", rule).unwrap().file, false);
    // Relative references of the value class, as Excel writes them for the
    // same rule. Excel does not apply a rule with the reference class.
    let expected = [
        0x4c, 0, 0, 0, 0xc0, // C2
        0x4c, 0, 0, 0xff, 0xc0, // B2
        0x0d, // >
    ];
    assert_eq!(condition(&stream(&file)), expected);
}
