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
