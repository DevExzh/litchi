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

/// Excel calculates a validation as the formula of a cell and not, like a
/// conditional format, as an array formula.
///
/// `SUM(IF($A$1:$A$5>2,$B$1:$B$5))=120`: one value of A1:A5 at a time.
const CUSTOM: &[u8] = &[
    0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 2, 0, 0x0d, 0x19, 0x02, 13, 0, // A1:A5>2
    0x25, 0, 0, 4, 0, 1, 0, 1, 0, 0x19, 0x08, 3, 0, // B1:B5
    0x22, 2, 1, 0, 0x42, 1, 4, 0, 0x1e, 120, 0, 0x0b,
];
/// `MATCH(3,$A$1:$A$5*1,0)`
const BOUND: &[u8] = &[
    0x1e, 3, 0, 0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x05, 0x1e, 0, 0, 0x42, 3, 64, 0,
];
/// `IF(SUM($A$1:$A$5*1)>3,$B$1:$B$5,$A$1:$A$5)`: a reference in the end.
const LIST: &[u8] = &[
    0x45, 0, 0, 4, 0, 0, 0, 0, 0, 0x1e, 1, 0, 0x05, 0x42, 1, 4, 0, 0x1e, 3, 0, 0x0d, 0x19, 0x02,
    13, 0, 0x25, 0, 0, 4, 0, 1, 0, 1, 0, 0x19, 0x08, 16, 0, // B1:B5
    0x25, 0, 0, 4, 0, 0, 0, 0, 0, 0x19, 0x08, 3, 0, 0x22, 3, 1, 0,
];

fn validation<'a>(kind: &'a str, first: &'a str, second: Option<&'a str>) -> NewNode<'a> {
    let node = NewNode::wire("validation")
        .prop(Key::wire("type"), kind)
        .prop(Key::wire("ref"), "D1")
        .prop(Key::wire("formula1"), first);
    match second {
        Some(second) => node
            .prop(Key::wire("operator"), "between")
            .prop(Key::wire("formula2"), second),
        None => node,
    }
}

/// How often the formula stream of the workbook holds `tokens`.
fn count(file: &litchi_ops::File, tokens: &[u8]) -> usize {
    stream(&reopen(file, false))
        .windows(tokens.len())
        .filter(|window| *window == tokens)
        .count()
}

#[test]
fn validations_calculate_like_cells() {
    let custom = "=SUM(IF($A$1:$A$5>2,$B$1:$B$5))=120";
    let bound = "=MATCH(3,$A$1:$A$5*1,0)";
    let list = "=IF(SUM($A$1:$A$5*1)>3,$B$1:$B$5,$A$1:$A$5)";
    let add = |node| workbook().add("/Sheet1", node).unwrap().file;
    assert_eq!(count(&add(validation("custom", custom, None)), CUSTOM), 1);
    assert_eq!(count(&add(validation("list", list, None)), LIST), 1);
    for kind in ["whole", "decimal", "date", "time", "textLength"] {
        let file = add(validation(kind, bound, Some(bound)));
        assert_eq!(count(&file, BOUND), 2, "{kind}");
    }
    let path = "/Sheet1/validation[1]";
    for (kind, before, after, tokens) in [
        ("custom", "=$A$1>1", custom, CUSTOM),
        ("list", "=$A$1:$A$2", list, LIST),
        ("whole", "1", bound, BOUND),
    ] {
        let file = add(validation(kind, before, None).prop(Key::wire("operator"), "equal"));
        let changed = file
            .set(path, litchi_ops::props! {Key::wire("formula1") => after})
            .unwrap();
        assert_eq!(count(&changed, tokens), 1, "{kind}");
    }
}
