//! Regression coverage for the BIFF8 data-validation owner.

use super::codec::{parse_dv, parse_dval};
use super::model::{ErrorStyle, Formula, Kind, Operator};
use crate::Result;

fn string(data: &mut Vec<u8>, value: &str) {
    data.extend_from_slice(&(value.len() as u16).to_le_bytes());
    data.push(0);
    data.extend_from_slice(value.as_bytes());
}

fn formula(data: &mut Vec<u8>, tokens: &[u8]) {
    data.extend_from_slice(&(tokens.len() as u16).to_le_bytes());
    data.extend_from_slice(&0u16.to_le_bytes());
    data.extend_from_slice(tokens);
}

fn valid_dv() -> Vec<u8> {
    let options = 1u32 | (1 << 4) | (1 << 8) | (1 << 18) | (1 << 19);
    let mut data = options.to_le_bytes().to_vec();
    string(&mut data, "Input");
    string(&mut data, "Error");
    string(&mut data, "Enter a value");
    string(&mut data, "Invalid");
    formula(&mut data, &[0x1E, 1, 0]);
    formula(&mut data, &[0x1E, 10, 0]);
    data.extend_from_slice(&1u16.to_le_bytes());
    for value in [2u16, 4, 3, 5] {
        data.extend_from_slice(&value.to_le_bytes());
    }
    data
}

fn assert_rejected_without_panicking<T>(parse: impl FnOnce() -> Result<T>) {
    match std::panic::catch_unwind(std::panic::AssertUnwindSafe(parse)) {
        Ok(result) => assert!(result.is_err()),
        Err(_) => panic!("malformed data-validation input must not panic"),
    }
}

#[test]
fn parses_dval_and_dv_with_raw_formulas() {
    let mut dval = Vec::new();
    dval.extend_from_slice(&1u16.to_le_bytes());
    dval.extend_from_slice(&10u32.to_le_bytes());
    dval.extend_from_slice(&20u32.to_le_bytes());
    dval.extend_from_slice(&(-1i32).to_le_bytes());
    dval.extend_from_slice(&1u32.to_le_bytes());
    let settings = parse_dval(&dval).unwrap();
    assert!(settings.window_closed());
    assert_eq!(settings.declared_rule_count(), 1);

    let rule = parse_dv(&valid_dv(), None).unwrap();
    assert_eq!(rule.kind(), Kind::Whole);
    assert_eq!(rule.error_style(), ErrorStyle::Warning);
    assert_eq!(rule.formula1().unwrap().tokens(), &[0x1E, 1, 0]);
    assert_eq!(rule.formula1().unwrap().rendered(), Some("=1"));
    assert_eq!(rule.formula2().unwrap().tokens(), &[0x1E, 10, 0]);
    assert_eq!(rule.ranges()[0].first_row(), 2);
    assert_eq!(rule.ranges()[0].last_column(), 5);
}

#[test]
fn rejects_reserved_bits_and_malformed_rule_shape() {
    let mut dval = [0u8; 18];
    dval[0] = 2;
    assert!(parse_dval(&dval).is_err());
    let mut dv = valid_dv();
    dv[3] = 0x80;
    assert!(parse_dv(&dv, None).is_err());
    let mut dv = valid_dv();
    let end = dv.len();
    dv[end - 8..end - 6].copy_from_slice(&5u16.to_le_bytes());
    dv[end - 6..end - 4].copy_from_slice(&4u16.to_le_bytes());
    assert!(parse_dv(&dv, None).is_err());
}

#[test]
fn rejects_truncated_dval_payloads_without_panicking() {
    for length in 0..18 {
        let data = vec![0u8; length];
        assert_rejected_without_panicking(|| parse_dval(&data));
    }
}

#[test]
fn rejects_truncated_dv_fields_without_panicking() {
    let data = valid_dv();
    for length in 0..data.len() {
        let truncated = &data[..length];
        assert_rejected_without_panicking(|| parse_dv(truncated, None));
    }
}

#[test]
fn enforces_formula_cardinality_and_range_limit() {
    // An any-value rule's formulas are left out.
    let mut dv = valid_dv();
    dv[0] = 0;
    let rule = parse_dv(&dv, None).unwrap();
    assert!(rule.formula1().is_none() && rule.formula2().is_none());
    let mut data = 3u32.to_le_bytes().to_vec();
    for _ in 0..4 {
        string(&mut data, "\0");
    }
    formula(&mut data, &[0x17, 1, 0, b'A']);
    formula(&mut data, &[]);
    data.extend_from_slice(&0u16.to_le_bytes());
    assert!(parse_dv(&data, None).is_err());
}

#[test]
fn ignores_undefined_operator_bits_for_list_validations() {
    let options = 3u32 | (15 << 20);
    let mut data = options.to_le_bytes().to_vec();
    for _ in 0..4 {
        string(&mut data, "\0");
    }
    formula(&mut data, &[0x17, 1, 0, b'A']);
    formula(&mut data, &[]);
    data.extend_from_slice(&1u16.to_le_bytes());
    for value in [0u16, 0, 0, 0] {
        data.extend_from_slice(&value.to_le_bytes());
    }
    let rule = parse_dv(&data, None).unwrap();
    assert_eq!(rule.kind(), Kind::List);
    assert_eq!(rule.operator(), Operator::Between);
}

fn custom_at(tokens: &[u8], row: u16, column: u16) -> Vec<u8> {
    let mut data = 7u32.to_le_bytes().to_vec();
    for _ in 0..4 {
        string(&mut data, "\0");
    }
    formula(&mut data, tokens);
    formula(&mut data, &[]);
    // Preserve source order: a later A1 range must not move the preview origin.
    data.extend_from_slice(&2u16.to_le_bytes());
    for value in [row, row, column, column, 0, 0, 0, 0] {
        data.extend_from_slice(&value.to_le_bytes());
    }
    data
}

#[test]
fn validation_preview_resolves_relative_axes_from_the_first_range() {
    for (tokens, expected) in [
        (vec![0x4c, 0xff, 0xff, 0xff, 0xc0], "=C5"),
        (vec![0x44, 0, 0, 0, 0xc0], "=D6"),
        (vec![0x4c, 1, 0, 0xff, 0x40], "=C$2"),
        (
            vec![0x4d, 0xff, 0xff, 0, 0, 0xff, 0xc0, 0, 0xc0, 0x42, 1, 4, 0],
            "=SUM(C5:D6)",
        ),
        (
            vec![0x45, 0, 0, 1, 0, 0, 0xc0, 1, 0xc0, 0x42, 1, 4, 0],
            "=SUM(D6:E7)",
        ),
    ] {
        let rule = parse_dv(&custom_at(&tokens, 5, 3), None).unwrap();
        assert_eq!(rule.formula1().unwrap().rendered(), Some(expected));
        assert_eq!(rule.formula1().unwrap().tokens(), tokens);
        assert_eq!(rule.ranges()[0].first_row(), 5);
        assert_eq!(rule.ranges()[1].first_row(), 0);
    }
}

#[test]
fn validation_preview_keeps_biff_wraparound_and_unresolved_name_tokens() {
    let tokens = [0x4c, 0xff, 0xff, 0xff, 0xc0];
    let rule = parse_dv(&custom_at(&tokens, 0, 0), None).unwrap();
    assert_eq!(rule.formula1().unwrap().rendered(), Some("=IV65536"));
    // A valid PtgNameV needs workbook context, which this detached parse lacks.
    let unresolved_name = [0x43, 1, 0, 0, 0];
    let rule = parse_dv(&custom_at(&unresolved_name, 1, 8), None).unwrap();
    assert_eq!(rule.formula1().unwrap().tokens(), unresolved_name);
    assert_eq!(rule.formula1().unwrap().rendered(), None);
}

#[test]
fn a_second_formula_the_operator_does_not_use_is_left_out() {
    let mut dv = valid_dv();
    // Whole number, less than or equal: one operand.
    dv[2] |= 7 << 4;
    let (rule, unused) = super::codec::parse_dv_reporting(&dv, None).unwrap();
    assert!(unused.second && !unused.any_value);
    assert_eq!(rule.operator(), Operator::LessOrEqual);
    assert!(rule.formula1().is_some() && rule.formula2().is_none());
    // A Between rule uses both.
    let (rule, unused) = super::codec::parse_dv_reporting(&valid_dv(), None).unwrap();
    assert_eq!(unused, super::codec::UnusedFormulas::default());
    assert!(rule.formula2().is_some());
    // An any-value rule uses neither.
    let mut dv = valid_dv();
    dv[0] &= !0x0f;
    let (rule, unused) = super::codec::parse_dv_reporting(&dv, None).unwrap();
    assert!(unused.any_value && !unused.second);
    assert_eq!(rule.kind(), Kind::Any);
    assert!(rule.formula1().is_none() && rule.formula2().is_none());
}

#[test]
fn operands_without_an_address_do_not_stop_a_move() {
    // `#REF!` and its area, in each token class, stay as they are; the
    // relative reference beside them keeps naming its cell.
    for class in [0x00, 0x20, 0x40] {
        for (base, length) in [(0x2A, 4), (0x2B, 8)] {
            let mut tokens = vec![base + class];
            tokens.resize(1 + length, 0);
            tokens.extend_from_slice(&[0x24, 5, 0, 3, 0xC0, 0x03]);
            let formula = Formula {
                tokens: tokens.clone(),
                rendered: None,
            };
            let at = 1 + length + 1;
            tokens[at] = 3;
            tokens[at + 2] = 2;
            assert_eq!(formula.tokens_at((0, 0), (2, 1)), Some(tokens));
        }
    }
    // Cached areas that failed carry a length only.
    let tokens = vec![0x28, 0, 0, 0, 0, 5, 0, 0x24, 5, 0, 3, 0];
    let formula = Formula {
        tokens: tokens.clone(),
        rendered: None,
    };
    assert_eq!(formula.tokens_at((0, 0), (2, 1)), Some(tokens));
}
