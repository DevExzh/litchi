use super::*;
use crate::raw::Encoder;

const LIMITS: Limits = Limits::DEFAULT;

/// `Table[column]` for the table 1, or with `last` a range of columns.
fn reference(first: u16, last: Option<u16>) -> Vec<u8> {
    let mut token = vec![0x18, 0x19, 0, 0, if last.is_some() { 2 } else { 1 }, 0];
    token.extend(1u32.to_le_bytes());
    token.extend(first.to_le_bytes());
    token.extend(last.unwrap_or(first).to_le_bytes());
    token
}

fn classic(tokens: &[u8]) -> Vec<u8> {
    let mut formula = (tokens.len() as u32).to_le_bytes().to_vec();
    formula.extend(tokens);
    formula.extend([0; 4]);
    formula
}

fn future(tokens: &[u8]) -> Vec<u8> {
    let mut formula = vec![2, 0, 0, 0];
    formula.extend((tokens.len() as u32).to_le_bytes());
    formula.extend([0; 4]);
    formula.extend(tokens);
    formula
}

fn stream(records: &[(Kind, Vec<u8>)]) -> Vec<u8> {
    let mut data = Vec::new();
    let mut writer = Encoder::new(&mut data, LIMITS);
    for (kind, payload) in records {
        writer.write_record(*kind, payload).unwrap();
    }
    data
}

/// One record of every kind that holds formulas.
fn places(tokens: &[u8]) -> Vec<(Kind, Vec<u8>)> {
    let ones = |count: usize| vec![1; count];
    let text = [1, 0, 0, 0, b'x', 0];
    let absent = [0xFF; 4];
    let one = 1u32.to_le_bytes();
    let formula = classic(tokens);
    let declared = (tokens.len() as u32).to_le_bytes();
    // One range list and one formula.
    let header = |flags: u8| {
        let mut data = vec![flags, 0, 0, 0];
        if flags & 2 != 0 {
            data.extend([one, one, one].concat());
            data.extend(ones(16));
        }
        data.extend(one);
        data.extend(future(tokens));
        data
    };
    vec![
        (kind::FMLA_NUM, [ones(18), formula.clone()].concat()),
        (kind::FMLA_BOOL, [ones(11), formula.clone()].concat()),
        (kind::FMLA_ERROR, [ones(11), formula.clone()].concat()),
        (
            kind::FMLA_STRING,
            [&ones(8), &text[..], &ones(2), &formula].concat(),
        ),
        (kind::ARR_FMLA, [ones(17), formula.clone()].concat()),
        (kind::SHR_FMLA, [ones(16), formula.clone()].concat()),
        (
            kind::NAME,
            [&ones(9), &text[..], &formula, &absent].concat(),
        ),
        (
            kind::D_VAL,
            [
                &ones(4),
                &one[..],
                &ones(16),
                &text,
                &absent,
                &text,
                &absent,
                &classic(&[0x1E, 1, 0]),
                &formula,
            ]
            .concat(),
        ),
        (
            kind::BEGIN_CF_RULE,
            [
                &ones(30),
                &declared[..],
                &[0; 4],
                &declared,
                &text,
                &formula,
                &formula,
            ]
            .concat(),
        ),
        (kind::CFVO, [&ones(20), &declared[..], &formula].concat()),
        (kind::LIST_CC_FMLA, [vec![0], formula.clone()].concat()),
        (kind::LIST_TR_FMLA, [vec![0], formula].concat()),
        (kind::D_VAL14, [header(6), ones(9)].concat()),
        (kind::BEGIN_CF_RULE14, [header(4), ones(9)].concat()),
        (kind::CFVO14, [header(4), ones(9)].concat()),
        (kind::BEGIN_SPARKLINE_GROUP, [header(4), ones(9)].concat()),
        (kind::SPARKLINE, header(6)),
    ]
}

#[test]
fn a_reference_follows_its_column_in_every_place() {
    // Column 0 leaves, 1 and 2 move to the left.
    let map = [None, Some(0), Some(1)];
    for (old, new) in [
        (reference(1, None), reference(0, None)),
        (reference(1, Some(2)), reference(0, Some(1))),
    ] {
        for (before, after) in places(&old).into_iter().zip(places(&new)) {
            let record = before.0;
            let (before, after) = (stream(&[before]), stream(&[after]));
            assert_eq!(
                follow(&before, 1, &map, LIMITS).unwrap(),
                Some(after),
                "{record:?}"
            );
            // Another table is left alone.
            assert_eq!(follow(&before, 2, &map, LIMITS).unwrap(), None);
        }
    }
    for record in places(&reference(0, None)) {
        assert!(follow(&stream(&[record]), 1, &map, LIMITS).is_err());
    }
}

#[test]
fn an_unreadable_formula_is_refused_in_every_place() {
    for record in places(&[0x7F]) {
        let error = follow(&stream(&[record]), 1, &[None, Some(0)], LIMITS).unwrap_err();
        assert!(error.to_string().contains("cannot be read"), "{error}");
    }
}

#[test]
fn values_that_look_like_a_reference_are_left_alone() {
    let pattern = reference(0, None);
    // A number with the first six bytes.
    // A relative reference of a shared formula needs no base cell.
    let mut tokens = vec![0x4C, 0xFF, 0xFF, 0x0F, 0, 0, 0xC0, 0x1F];
    tokens.extend(&pattern[..6]);
    tokens.extend([0xF0, 0x3F]);
    tokens.push(0x03);
    let mut records = places(&tokens);
    // The string 6424 left of a number in the second column.
    let mut left = vec![0; 8];
    left.extend(0x1918u32.to_le_bytes());
    let mut right = vec![1, 0, 0, 0];
    right.extend([0; 8]);
    records.extend([(kind::CELL_ISST, left), (kind::CELL_RK, right)]);
    let mut shared = vec![0; 18];
    shared.extend([5, 0, 0, 0, 1, 0, 0, 0, 0, 4, 0, 0, 0, 0, 0, 0, 0]);
    records.push((kind::FMLA_NUM, shared));
    assert_eq!(
        follow(&stream(&records), 1, &[None, Some(0)], LIMITS).unwrap(),
        None
    );
}

#[test]
fn a_text_names_a_table_only_before_a_bracket() {
    assert!(is_named(b"<c:f>SALES[Price]</c:f>", "Sales"));
    assert!(!is_named(b"<c:f>Sales!$A$1</c:f> Sales", "Sales"));
    assert!(!is_named(b"", "Sales"));
}
