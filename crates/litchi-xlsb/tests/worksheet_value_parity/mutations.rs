//! Mutate records in their enclosing BIFF12 collections. Native records keep
//! real table IDs, style indexes, relationship IDs and formula references.

use super::*;
use std::collections::BTreeSet;

const CF: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb");
const DV: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb");
const TABLE: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsb");
const SHARED: &[u8] = include_bytes!(
    "../../../../test-data/libreoffice-core/sc/qa/unit/data/xlsb/shared_formula.xlsb"
);
const ARRAY: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");

type Entries = Vec<(Kind, Vec<u8>)>;

fn part(input: &[u8], name: &str) -> Vec<u8> {
    ArchiveReader::new(input, ArchiveLimits::default())
        .unwrap()
        .read(name)
        .unwrap()
}

fn split(bytes: &[u8]) -> Entries {
    Records::new(bytes, Limits::DEFAULT)
        .map(|r| {
            let r = r.unwrap();
            (r.kind(), r.payload().to_vec())
        })
        .collect()
}

fn encoded(entries: &[(Kind, Vec<u8>)]) -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
    for (typ, data) in entries {
        writer.write_record(*typ, data).unwrap();
    }
    bytes
}

fn index(entries: &[(Kind, Vec<u8>)], typ: Kind) -> usize {
    entries.iter().position(|(t, _)| *t == typ).unwrap()
}

fn native(input: &[u8]) -> Entries {
    split(&part(input, SHEET))
}

fn after(extra: &[u8]) -> Entries {
    let mut rs = split(&with_body(&[row(2), rk(1, 23)].concat()));
    let start = index(&rs, kind::END_SHEET_DATA) + 1;
    rs.splice(start..start, split(extra));
    rs
}

#[track_caller]
fn check_entries(input: &[u8], rs: &[(Kind, Vec<u8>)]) -> Result<Vec<(u16, u32)>, PackageError> {
    compare(&repackage(input, &encoded(rs), false, false))
}

fn scenario(flags: u32) -> Entries {
    let mut header = vec![1];
    header.extend([0; 9]);
    header.extend(wide("Plan"));
    header.extend(wide(""));
    header.extend(wide("Analyst"));
    let mut value = [1, 2, flags, 0]
        .into_iter()
        .flat_map(u32::to_le_bytes)
        .collect::<Vec<_>>();
    value.extend([0; 2]);
    value.extend(wide("8"));
    vec![
        (kind::BEGIN_SCEN_MAN, vec![255; 8]),
        (Kind::new(502).unwrap(), header),
        (Kind::new(504).unwrap(), value),
        (Kind::new(503).unwrap(), vec![]),
        (kind::END_SCEN_MAN, vec![]),
    ]
}

fn extension_rules(typ: Kind, entries: Entries) -> Entries {
    let mut source = native(CF);
    let start = index(&source, kind::BEGIN_DATABAR14);
    let end = index(&source, kind::END_DATABAR14);
    let (header, last) = if typ == kind::BEGIN_ICON_SET14 {
        (vec![0, 0, 0, 0, 0, 0, 0, 0, 1, 0], kind::END_ICON_SET14)
    } else {
        (vec![], kind::END_COLOR_SCALE14)
    };
    let mut block = vec![(typ, header)];
    block.extend(entries);
    block.push((last, Vec::new()));
    source.splice(start..=end, block);
    source
}

fn inline_style_rule() -> Entries {
    use litchi_xlsb::conditional_formatting::{Formatting, Rule, RuleMetadata, RuleType};

    let mut rule = Rule::new(RuleType::Expression, 1);
    rule.dxf_id = Some(0);
    rule.formulas.push(TOKENS.to_vec());
    rule.extension14 = Some(RuleMetadata {
        priority: 1,
        unused: 0,
        guid: [1; 16],
        guid_present: true,
        linked_classic_priority: None,
    });
    let mut group = Formatting::new_extension14(vec!["A1".into()]);
    group.rules.push(rule);
    let header = group.serialize_extension14_header(Limits::DEFAULT).unwrap();
    let rule = group.rules[0]
        .serialize_extension14(Limits::DEFAULT)
        .unwrap();
    after(&encoded(&[
        (kind::BEGIN_COND_FORMATTING14, header),
        (kind::BEGIN_CF_RULE14, rule),
        (kind::BEGIN_DXFS, vec![0, 0, 0, 0, 1, 0, 0, 0]),
        (kind::DXF, vec![0; 10]),
        (kind::END_DXFS, vec![]),
        (kind::END_CF_RULE14, vec![]),
        (kind::END_COND_FORMATTING14, vec![]),
    ]))
}

fn synthetic() -> Vec<(&'static [u8], Entries)> {
    let mut inputs = Vec::new();
    let body = [
        row(0),
        cell(kind::CELL_ST, 0, &wide("inline")),
        cell(kind::CELL_R_STRING, 1, &[&[0][..], &wide("rich")].concat()),
        cell(kind::FMLA_BOOL, 2, &[&[1][..], FORMULA].concat()),
    ]
    .concat();
    inputs.push((SAMPLE, split(&with_body(&body))));
    for block in [
        vec![
            (kind::BEGIN_A_FILTER, vec![0; 16]),
            (kind::END_A_FILTER, vec![]),
        ],
        vec![
            (kind::BEGIN_MERGE_CELLS, 1u32.to_le_bytes().to_vec()),
            (kind::MERGE_CELL, vec![0; 16]),
            (kind::END_MERGE_CELLS, vec![]),
        ],
        vec![
            (kind::BEGIN_WEB_EXTENSIONS, vec![]),
            (kind::WEB_EXTENSION, vec![0; 8]),
            (kind::END_WEB_EXTENSIONS, vec![]),
        ],
        vec![
            (kind::BEGIN_D_VALS14, vec![0; 22]),
            (kind::END_D_VALS14, vec![]),
        ],
        vec![
            (
                kind::BEGIN_D_VALS14,
                [vec![0; 18], 1u32.to_le_bytes().to_vec()].concat(),
            ),
            (kind::D_VAL14, vec![1]),
            (kind::END_D_VALS14, vec![]),
        ],
        vec![(kind::SHEET_PROTECTION_ISO, vec![0; 82])],
        vec![
            (kind::BEGIN_SPARKLINE_GROUPS, vec![]),
            (kind::END_SPARKLINE_GROUPS, vec![]),
        ],
        scenario(0),
    ] {
        inputs.push((SAMPLE, after(&encoded(&block))));
    }
    let mut list = native(DV);
    list.insert(index(&list, kind::D_VAL), (kind::D_VAL_LIST, wide("a,b")));
    inputs.push((DV, list));
    let styled = inline_style_rule();
    check_entries(SAMPLE, &styled).unwrap();
    inputs.push((SAMPLE, styled));
    inputs.push((CF, extension_rules(kind::BEGIN_COLOR_SCALE14, vec![])));
    inputs.push((CF, extension_rules(kind::BEGIN_ICON_SET14, vec![])));
    inputs.push((
        CF,
        extension_rules(kind::BEGIN_ICON_SET14, vec![(kind::CF_ICON, vec![0])]),
    ));
    inputs
}

#[track_caller]
fn mutate(input: &[u8], entries: &[(Kind, Vec<u8>)], pos: usize) {
    let payload = &entries[pos].1;
    let mut insert = entries.to_vec();
    let anchor = index(entries, kind::BEGIN_SHEET_DATA);
    insert.insert(
        if pos <= anchor { anchor + 1 } else { anchor },
        entries[pos].clone(),
    );
    let _ = check_entries(input, &insert);
    let mut duplicate = entries.to_vec();
    duplicate.insert(pos, entries[pos].clone());
    let _ = check_entries(input, &duplicate);
    let mut short = entries.to_vec();
    if payload.is_empty() {
        // A zero-width marker has only its header to truncate.
        let mut bytes = encoded(&short[..=pos]);
        bytes.pop();
        let _ = compare(&repackage(input, &bytes, false, false));
    } else {
        short[pos].1.pop();
        let _ = check_entries(input, &short);
    }
    let mut extended = entries.to_vec();
    extended[pos].1.push(0x58);
    let _ = check_entries(input, &extended);
    let mut moved = entries.to_vec();
    let neighbor = if pos + 1 == entries.len() {
        pos - 1
    } else {
        pos + 1
    };
    moved.swap(pos, neighbor);
    let _ = check_entries(input, &moved);
}

// Fail the test if the worksheet parser starts matching another kind without
// a corresponding seed. Keep the numeric catalog in the wire module.
fn recognized() -> BTreeSet<Kind> {
    let mut kinds = BTreeSet::new();
    let catalog = include_str!("../../src/raw/kind.rs");
    for file in [
        include_str!("../../src/host/cells_reader/codec.rs"),
        include_str!("../../src/host/cells_reader/groups.rs"),
        include_str!("../../src/host/cells_reader/payload.rs"),
        include_str!("../../src/host/cells_reader/validation.rs"),
        include_str!("../../src/host/sheet_view.rs"),
        include_str!("../../src/data_validation/prelude.rs"),
    ] {
        for reference in file.split("kind::").skip(1) {
            let name = reference
                .split(|ch: char| !(ch.is_ascii_uppercase() || ch.is_ascii_digit() || ch == '_'))
                .next()
                .unwrap();
            let prefix = format!("pub const {name}: Kind = Kind(");
            let raw = catalog
                .lines()
                .find_map(|line| line.strip_prefix(&prefix))
                .unwrap_or_else(|| panic!("unknown kind {name}"))
                .trim_end_matches(");")
                .replace('_', "");
            let code = raw
                .strip_prefix("0x")
                .map_or_else(|| raw.parse(), |digits| u16::from_str_radix(digits, 16))
                .unwrap();
            kinds.insert(Kind::new(code).unwrap());
        }
    }
    kinds.extend([kind::BEGIN_SPARKLINE_GROUPS, kind::END_SPARKLINE_GROUPS]);
    kinds.extend(scenario(0).into_iter().map(|(typ, _)| typ));
    kinds
}

#[test]
fn insert_duplicate_truncate_extend_and_reorder_every_worksheet_kind() {
    let mut pending = recognized();
    let mut inputs = vec![
        (SAMPLE, native(SAMPLE)),
        (DV, native(DV)),
        (CF, native(CF)),
        (TABLE, native(TABLE)),
        (SHARED, native(SHARED)),
        (ARRAY, native(ARRAY)),
    ];
    inputs.extend(synthetic());
    for (input, entries) in inputs {
        for (pos, (typ, _)) in entries.iter().enumerate() {
            if pending.remove(typ) {
                mutate(input, &entries, pos);
            }
        }
    }
    assert!(
        pending.is_empty(),
        "missing worksheet mutations for {pending:?}"
    );
}

#[test]
fn table_formulas_in_conditional_formatting_and_validation() {
    // PtgList on the fourth column of table 1, followed by a one-argument SUM.
    let column = [0x18, 0x19, 0, 0, 1, 0, 1, 0, 0, 0, 3, 0, 0, 0];
    let sum = [&column[..], &[0x42, 1, 4, 0]].concat();
    let all = [0x18, 0x19, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0];
    for tokens in [&column[..], &sum, &all] {
        let mut entries = native(TABLE);
        let at = index(&entries, kind::BEGIN_CF_RULE);
        let field = &mut entries[at].1;
        field[30..34].copy_from_slice(&u32::try_from(tokens.len()).unwrap().to_le_bytes());
        field.truncate(46);
        field.extend_from_slice(&formula(tokens, &[])[2..]);
        check_entries(TABLE, &entries).unwrap();
    }
    for tokens in [[&sum[..], &[0x1e, 0, 0, 0x0d]].concat(), vec![0x1e, 1, 0]] {
        let mut entries = native(TABLE);
        let at = index(&entries, kind::BEGIN_COND_FORMATTING);
        let mut rule = [7u32, 1, 1, 4, 8, 8]
            .into_iter()
            .flat_map(u32::to_le_bytes)
            .collect::<Vec<_>>();
        rule.extend([255; 16]);
        rule.extend_from_slice(&formula(&tokens, &[])[2..]);
        rule.extend([0; 8]);
        entries.splice(
            at..at,
            [
                (
                    kind::BEGIN_D_VALS,
                    [vec![0; 14], 1u32.to_le_bytes().to_vec()].concat(),
                ),
                (kind::D_VAL, rule),
                (kind::END_D_VALS, vec![]),
            ],
        );
        check_entries(TABLE, &entries).unwrap();
    }
}

#[test]
fn scenario_collections_anywhere_in_the_worksheet() {
    let good = scenario(0);
    let start = good[0].clone();
    let end = good[4].clone();
    let empty = vec![start.clone(), end.clone()];
    let mut missing_cell = good.clone();
    missing_cell.remove(2);
    let mut missing_child_end = good.clone();
    missing_child_end.remove(3);
    for block in [&good, &empty] {
        check_entries(SAMPLE, &after(&encoded(block))).unwrap();
    }
    for block in [
        scenario(1),
        missing_cell,
        missing_child_end,
        vec![start.clone(), (kind::END_SCEN_MAN, vec![1])],
        vec![(kind::BEGIN_SCEN_MAN, vec![]), end.clone()],
        vec![start.clone()],
        vec![end.clone()],
        [empty.clone(), empty].concat(),
        vec![start.clone(), start.clone(), end.clone(), end.clone()],
    ] {
        assert!(check_entries(SAMPLE, &after(&encoded(&block))).is_err());
    }
    for (pos, entry) in [(11, end.clone()), (native(SAMPLE).len(), end), (8, start)] {
        let mut entries = native(SAMPLE);
        entries.insert(pos, entry);
        assert!(check_entries(SAMPLE, &entries).is_err());
    }
    // Retain a scenario across several input windows and hit the same
    // reserved-bit check even when the malformed cell follows a long record.
    for flags in [0, 1] {
        let mut block = scenario(flags);
        block.insert(2, (kind::CELL_META, vec![0; 70_000]));
        let data = encoded(&after(&encoded(&block)));
        for deflate in [false, true] {
            let result = compare(&package(&data, deflate, false));
            assert_eq!(result.is_ok(), flags == 0);
        }
    }
}

#[test]
fn duplicate_sheet_markers_and_nested_ends_follow_the_enclosing_collection() {
    let entries = native(SAMPLE);
    for pos in [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 22, 40, 41, 45] {
        let mut changed = entries.clone();
        changed.insert(pos, (kind::BEGIN_SHEET_DATA, vec![]));
        check_entries(SAMPLE, &changed).unwrap();
    }
    let start = index(&entries, kind::BEGIN_SHEET_DATA);
    let mut changed = entries;
    changed[start].1.push(1);
    check_entries(SAMPLE, &changed).unwrap();
    changed.remove(start);
    assert!(check_entries(SAMPLE, &changed).is_err());
    for (begin, payload, end) in [
        (kind::BEGIN_A_FILTER, vec![0; 16], kind::END_A_FILTER),
        (
            kind::BEGIN_MERGE_CELLS,
            1u32.to_le_bytes().to_vec(),
            kind::END_MERGE_CELLS,
        ),
    ] {
        let extra = encoded(&[(begin, payload), (kind::END_SHEET, vec![]), (end, vec![])]);
        check_entries(SAMPLE, &after(&extra)).unwrap();
    }
    for invalid in [
        vec![
            (kind::BEGIN_A_FILTER, vec![0; 16]),
            (kind::BEGIN_A_FILTER, vec![0; 16]),
            (kind::END_A_FILTER, vec![]),
        ],
        vec![
            (kind::BEGIN_A_FILTER, vec![0; 16]),
            (kind::END_A_FILTER, vec![1]),
        ],
        vec![
            (kind::BEGIN_SPARKLINE_GROUPS, vec![]),
            (kind::END_SPARKLINE_GROUPS, vec![]),
        ],
    ] {
        assert!(check_entries(SAMPLE, &after(&encoded(&invalid))).is_err());
    }
}

#[test]
fn malformed_formula_tokens_and_ancillary_bytes() {
    for (tokens, extra) in [
        (&[0x1e, 1, 0][..], &[0x99][..]),
        (&[0x1e, 1], &[]),
        (&[0x1e, 1, 0, 0x1e, 1, 0], &[]),
        (&[], b"abc"),
    ] {
        let value = cell(
            kind::FMLA_STRING,
            2,
            &[wide("cached"), formula(tokens, extra)].concat(),
        );
        assert!(matches!(
            check(&with_body(&[row(2), rk(1, 23), value].concat())),
            Err(PackageError::InvalidFormula(_))
        ));
    }
}

#[test]
fn related_comments_and_inline_records() {
    let name = "xl/comments1.bin";
    let comments = part(DV, name);
    let entries = split(&comments);
    let mut failures = 0;
    for at in 0..entries.len() {
        let mut changed = entries.clone();
        let data = &mut changed[at].1;
        if data.is_empty() {
            data.push(0x58);
        } else {
            data.pop();
        }
        let bytes = replace_part(DV, name, &encoded(&changed), false, false);
        if compare(&bytes).is_err() {
            failures += 1;
        }
    }
    assert!(failures > 0);
    let native_sheet = native(DV);
    let link = record(
        kind::H_LINK,
        &native_sheet[index(&native_sheet, kind::H_LINK)].1,
    );
    for extra in [
        comments.clone(),
        [
            record(kind::BEGIN_COMMENT, &[1]),
            record(kind::COMMENT_TEXT, &[1]),
            record(kind::END_COMMENT, &[]),
        ]
        .concat(),
        [link.clone(), comments, link].concat(),
        record(
            kind::H_LINK,
            &[
                vec![0; 16],
                wide(""),
                wide(&"A".repeat(32765)),
                wide(""),
                wide(""),
            ]
            .concat(),
        ),
    ] {
        check_entries(SAMPLE, &after(&extra)).unwrap();
    }
}

#[test]
fn validation_lists_and_conditional_extensions() {
    let entries = native(DV);
    let at = index(&entries, kind::D_VAL);
    let ac = entries[index(&entries, kind::AC_BEGIN)].clone();
    let list = (kind::D_VAL_LIST, wide("a,b"));
    for block in [
        vec![(kind::D_VAL_LIST, vec![1])],
        vec![list.clone()],
        vec![ac, list.clone(), (kind::AC_END, vec![])],
        vec![list.clone(), list],
    ] {
        let mut changed = entries.clone();
        changed.splice(at..at, block);
        let _ = check_entries(DV, &changed);
    }
    let cf = native(CF);
    let start = index(&cf, kind::BEGIN_DATABAR14) + 1;
    let end = index(&cf, kind::END_DATABAR14);
    for typ in [kind::BEGIN_COLOR_SCALE14, kind::BEGIN_ICON_SET14] {
        for inner in [
            vec![],
            cf[start..end].to_vec(),
            vec![(kind::COLOR14, vec![1])],
            vec![(kind::CF_ICON, vec![1])],
        ] {
            let _ = check_entries(CF, &extension_rules(typ, inner));
        }
    }
    let mut alternate = cf;
    let at = index(&alternate, kind::CF_RULE_EXT);
    alternate.splice(at..at, [(kind::AC_BEGIN, vec![]), (kind::AC_END, vec![])]);
    let _ = check_entries(CF, &alternate);
}

#[test]
fn truncate_each_native_view_and_feature_layout() {
    let known = recognized();
    for input in [DV, CF, TABLE] {
        let entries = native(input);
        let mut seen = BTreeSet::new();
        for (pos, (typ, _)) in entries.iter().enumerate() {
            if !known.contains(typ) || !seen.insert(*typ) {
                continue;
            }
            let mut changed = entries.clone();
            let bytes = &mut changed[pos].1;
            if bytes.is_empty() {
                bytes.push(0x58);
            } else {
                bytes.pop();
            }
            let _ = check_entries(input, &changed);
        }
    }
}

#[test]
fn cross_sheet_conditional_rule_uses_the_framed_token_length() {
    let mut records = inline_style_rule();
    let idx = index(&records, kind::BEGIN_CF_RULE14);
    let rule = &mut records[idx].1;
    // A1 > the second sheet's $B$2. Excel counts two more bytes
    // in the outer rule than it puts in the FRT formula.
    let tokens = [
        0x4c, 0, 0, 0, 0, 0, 0xc0, 0x5a, 0, 0, 1, 0, 0, 0, 1, 0, 0x0d,
    ];
    rule[12..16].copy_from_slice(&17u32.to_le_bytes());
    rule.splice(20..20 + TOKENS.len(), tokens);
    rule[67..71].copy_from_slice(&19u32.to_le_bytes());
    check_entries(TABLE, &records).unwrap();
    records[idx].1[12..16].copy_from_slice(&999u32.to_le_bytes());
    assert!(check_entries(TABLE, &records).is_err());
}

#[test]
fn cross_sheet_validation_accepts_its_identifier_before_the_rule() {
    let mut rule: Vec<_> = [6u32, 1, 2, 1, 0, 2, 1, 1, 1, 2, 9, 0]
        .into_iter()
        .flat_map(u32::to_le_bytes)
        .collect();
    rule.extend([0x5a, 0, 0, 0, 0, 0, 0, 0, 0]);
    rule.extend(0x0150_0101u32.to_le_bytes());
    rule.extend([0xff; 16]);
    let mut records = after(&encoded(&[
        (
            kind::BEGIN_D_VALS14,
            [vec![0; 18], 1u32.to_le_bytes().to_vec()].concat(),
        ),
        (kind::AC_BEGIN, vec![1, 0, 0, 16, 0, 128]),
        (kind::REVISION_PTR, vec![0; 16]),
        (kind::AC_END, vec![]),
        (kind::D_VAL14, rule),
        (kind::END_D_VALS14, vec![]),
    ]));
    check_entries(TABLE, &records).unwrap();
    records.remove(index(&records, kind::D_VAL14));
    assert!(check_entries(TABLE, &records).is_err());
}
