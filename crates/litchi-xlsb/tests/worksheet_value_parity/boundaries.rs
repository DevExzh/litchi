//! Large worksheet records, empty rows and wire widths around Excel's limits.

use super::*;

fn header(row: u32, count: u32) -> Vec<u8> {
    let mut data = row.to_le_bytes().to_vec();
    data.extend([0; 9]);
    data.extend(count.to_le_bytes());
    data
}

fn empty_row(row: u32) -> Vec<u8> {
    record(kind::ROW_HDR, &header(row, 0))
}

fn cached(col: u32, mut text: Vec<u8>) -> Vec<u8> {
    text.extend(formula(&[0x1e, 23, 0], &[]));
    cell(kind::FMLA_STRING, col, &text)
}

#[test]
fn large_text_and_rich_runs_across_stored_and_deflated_windows() {
    let mut unpaired = wide(&"a".repeat(32746));
    let end = unpaired.len();
    unpaired[end - 2..].copy_from_slice(&0xd800u16.to_le_bytes());
    let base = [row(2), rk(1, 23)].concat();
    let mut cases = Vec::new();
    for text in [
        wide(&"z".repeat(32766)),
        wide(&("😀".repeat(16383) + "Z")),
        wide(&"X".repeat(32768)),
        wide(&"甲".repeat(50000)),
        unpaired,
        wide(&("a".repeat(32670) + "\0終")),
    ] {
        cases.push([base.clone(), cached(2, text), row(3), rk(4, 99)].concat());
    }
    let short = record(
        kind::FMLA_STRING,
        &[
            &[0; 8][..],
            &wide(&"A".repeat(32767)),
            &FORMULA[..FORMULA.len() - 1],
        ]
        .concat(),
    );
    cases.push([base.clone(), short].concat());
    cases.push(
        [
            cached(0, wide(&"漢".repeat(32765))),
            row(0),
            cached(0, wide(&"x".repeat(32767))),
        ]
        .concat(),
    );
    for (text, runs) in [
        ("あ😀bb".to_owned(), vec![(0u16, 0u16), (1, 3), (3, 1)]),
        ("abc".into(), vec![(1, 1), (0, 1)]),
        ("y".repeat(32767), vec![(0, 0), (32766, 4)]),
        ("ab".into(), vec![(0, 1), (9, 1)]),
        ("x".repeat(32767), (0..32767).map(|k| (k, 0)).collect()),
        ("A😀".into(), vec![(1, 0), (1, 1)]),
    ] {
        let mut rich = vec![1];
        rich.extend(wide(&text));
        rich.extend(u32::try_from(runs.len()).unwrap().to_le_bytes());
        for (first, font) in runs {
            rich.extend(first.to_le_bytes());
            rich.extend(font.to_le_bytes());
        }
        cases.push([base.clone(), cell(kind::CELL_R_STRING, 5, &rich), rk(9, 4)].concat());
    }
    let rich = [&[1][..], &wide("a"), &0x8000_0000u32.to_le_bytes(), &[0; 4]].concat();
    cases.push([base, cell(kind::CELL_R_STRING, 5, &rich)].concat());
    for data in cases {
        let sheet = with_body(&data);
        for deflated in [false, true] {
            let _ = compare(&package(&sheet, deflated, false));
        }
    }
}

#[test]
fn empty_sparse_and_extreme_rows() {
    let mut sparse = [rk(1, 33), row(0), rk(1, 44)].concat();
    for i in 1..4100 {
        sparse.extend(empty_row(i));
        if i % 997 == 0 {
            sparse.extend(rk(2, i32::try_from(i).unwrap()));
        }
    }
    sparse.extend(empty_row(1_048_575));
    sparse.extend(cell(kind::CELL_BLANK, 16_383, &[]));
    let empty = (0..4500).flat_map(empty_row).collect::<Vec<_>>();
    for data in [empty, sparse] {
        let sheet = with_body(&data);
        for deflated in [false, true] {
            compare(&package(&sheet, deflated, false)).unwrap();
        }
    }
    for i in [1_048_576, 1_048_577, 0x8000_0000, u32::MAX] {
        assert!(check(&with_body(&empty_row(i))).is_err());
        assert!(
            check(&with_body(
                &[row(2), rk(1, 23), empty_row(i), rk(16_383, 11)].concat()
            ))
            .is_err()
        );
    }
    for i in [0xffff, 0x1fff_fffd, 0x8000_0000, u32::MAX] {
        let mut data = header(0, i);
        data.extend([0, 0, 0, 0, 2, 0, 0, 0]);
        assert!(
            check(&with_body(
                &[record(kind::ROW_HDR, &data), rk(0, 1)].concat()
            ))
            .is_err()
        );
    }
    let mut oversized = header(0, 32768);
    oversized.extend([1, 0, 0, 0, 1, 0, 0, 0].repeat(32768));
    assert!(check(&with_body(&record(kind::ROW_HDR, &oversized))).is_err());
    for i in [16_382, 16_383, 16_384, 16_385, 0xffff_fffe] {
        let body = [
            rk(i, 9),
            row(0),
            cached(i, wide("last")),
            cell(kind::CELL_BLANK, i + 1, &[]),
            rk(3, 3),
        ]
        .concat();
        check(&with_body(&body)).unwrap();
        assert!(
            check(&with_body(
                &[row(2), rk(1, 23), cell(kind::CELL_REAL, i, &[1])].concat()
            ))
            .is_err()
        );
    }
}
