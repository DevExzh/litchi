//! Structural mutations at worksheet, row, and cell boundaries.

use super::*;

fn results() -> [(Kind, Vec<u8>); 4] {
    [
        (kind::FMLA_STRING, wide("λ🍏漢\0test")),
        (kind::FMLA_NUM, (-15.625f64).to_le_bytes().to_vec()),
        (kind::FMLA_BOOL, vec![0]),
        (kind::FMLA_ERROR, vec![0x17]),
    ]
}

fn cached(typ: Kind, col: u32, cache: &[u8]) -> Vec<u8> {
    cell(typ, col, &[cache, &formula(&[0x1e, 23, 0], &[])].concat())
}

#[test]
fn every_cell_kind_between_other_cells() {
    let mut cells = vec![
        cell(kind::CELL_BLANK, 7, &[]),
        rk(7, -25),
        cell(kind::CELL_ERROR, 7, &[0x0f]),
        cell(kind::CELL_BOOL, 7, &[1]),
        cell(kind::CELL_REAL, 7, &1.75f64.to_le_bytes()),
        cell(kind::CELL_ST, 7, &wide("柒🍏\0Z")),
        cell(kind::CELL_ISST, 7, &1u32.to_le_bytes()),
        cell(
            kind::CELL_R_STRING,
            7,
            &[&[1][..], &wide("rich🍏"), &[1, 0, 0, 0, 0, 0, 0, 0]].concat(),
        ),
    ];
    cells.extend(results().map(|(typ, cache)| cached(typ, 7, &cache)));
    let mut body = row(1);
    for (i, bytes) in cells.iter().enumerate() {
        let entry = Records::new(bytes, Limits::DEFAULT)
            .next()
            .unwrap()
            .unwrap();
        let typ = entry.kind();
        let field = entry.payload();
        let test = |data| {
            check(&with_body(
                &[row(1), rk(1, 11), record(typ, data), rk(8, 88)].concat(),
            ))
        };
        for end in [5, field.len() - 1] {
            assert!(test(&field[..end]).is_err(), "{typ:?}");
        }
        let extra = [field, &[0xbe, 0xef, 0xf2, 1]].concat();
        assert_eq!(test(&extra).unwrap(), [(typ.get(), 4)]);
        body.extend(cell(typ, u32::try_from(i).unwrap(), &field[8..]));
    }
    check(&with_body(&body)).unwrap();
}

#[test]
fn oversized_formula_streams_for_every_cache() {
    for (typ, cache) in results() {
        for count in [0xffff_fffeu32, 0xffff_fff8, u32::MAX] {
            for at in [2, 9] {
                let mut frame = FORMULA.to_vec();
                frame[at..at + 4].copy_from_slice(&count.to_le_bytes());
                if at == 2 {
                    frame.truncate(6);
                    frame.extend_from_slice(&[0; 4]);
                }
                let record = cell(typ, 1, &[&cache[..], &frame].concat());
                let error = check(&with_body(&[row(1), record].concat())).unwrap_err();
                if at == 2 {
                    assert!(matches!(error, PackageError::InvalidFormula(_)));
                } else {
                    assert!(matches!(
                        error,
                        PackageError::Wire(litchi_xlsb::raw::Error::PayloadLimit { .. })
                    ));
                }
            }
        }
    }
}

#[test]
fn row_span_counts_ranges_and_order() {
    let test = |spans: &[(u32, u32)], count: Option<u32>| {
        let mut data = first(&sheet(), kind::ROW_HDR).payload()[..13].to_vec();
        data[..4].copy_from_slice(&1u32.to_le_bytes());
        data.extend(
            count
                .unwrap_or_else(|| u32::try_from(spans.len()).unwrap())
                .to_le_bytes(),
        );
        for (a, b) in spans {
            data.extend(a.to_le_bytes());
            data.extend(b.to_le_bytes());
        }
        check(&with_body(
            &[record(kind::ROW_HDR, &data), rk(1, 12)].concat(),
        ))
    };
    let all = (0..16)
        .map(|i| (i * 1024, i * 1024 + 1023))
        .collect::<Vec<_>>();
    test(&[], None).unwrap();
    test(&all, None).unwrap();
    test(&[(16_383, 16_383)], None).unwrap();
    for spans in [
        vec![(0, 3), (4, 5)],
        vec![(1023, 1024)],
        vec![(1, 2049)],
        vec![(7, 1)],
        vec![(2048, 2050), (1024, 1024)],
        vec![(16_384, 16_384)],
        vec![(0, u32::MAX)],
        (0..17).map(|i| (i * 1024, i * 1024)).collect(),
    ] {
        assert!(test(&spans, None).is_err());
    }
    assert!(test(&[], Some(u32::MAX)).is_err());
    assert!(test(&[(0, 1)], Some(15)).is_err());
    assert!(test(&[(5, 8)], Some(0)).is_err());
}

#[test]
fn row_and_column_fields_and_repeated_coordinates() {
    let mut height = row(0);
    height = change(&height, kind::ROW_HDR, |d| {
        d[8..10].copy_from_slice(&[1, 0x20])
    });
    let style = change(&row(0), kind::ROW_HDR, |d| {
        d[4..8].fill(0xff);
        d[11] = 0x40;
    });
    let flags = change(&row(0), kind::ROW_HDR, |d| {
        d[10..13].copy_from_slice(&[0xfc, 0x80, 0xfe])
    });
    for body in [
        [height, rk(1, 5)].concat(),
        [style, rk(1, 5)].concat(),
        [
            change(&row(0), kind::ROW_HDR, |d| {
                d.pop();
            }),
            rk(1, 5),
        ]
        .concat(),
        [change(&row(0), kind::ROW_HDR, |d| d.push(0)), rk(1, 5)].concat(),
        [row(4), rk(2, 2), row(1), rk(1, 5)].concat(),
        [row(2), rk(1, 1), row(2), rk(3, 3)].concat(),
        [row(1), cell(kind::CELL_REAL, 3, &[1]), rk(3, 3)].concat(),
        [
            row(1),
            record(kind::CELL_BLANK, &[3, 0, 0, 0, 255, 255, 255, 0]),
        ]
        .concat(),
    ] {
        assert!(check(&with_body(&body)).is_err());
    }
    for body in [
        [flags, rk(1, 5)].concat(),
        [row(1_048_575), rk(16_383, -1)].concat(),
        [row(0), rk(10, 3), rk(2, 11), rk(0, 5)].concat(),
        [row(1), rk(16_383, 4), rk(16_384, 42), rk(0, 5)].concat(),
        [row(0), rk(u32::MAX, 11), rk(2, 12)].concat(),
        [row(1), rk(3, 33), rk(1, 11), rk(3, 300), rk(3, 303)].concat(),
        [row(1), rk(3, 33), rk(1, 11), cell(kind::CELL_BLANK, 3, &[])].concat(),
        [
            row(1),
            rk(2, 11),
            cached(kind::FMLA_STRING, 2, &results()[0].1),
        ]
        .concat(),
        [
            row(1),
            cell(kind::CELL_ISST, 4, &[255; 4]),
            cell(kind::CELL_ISST, 4, &[0; 4]),
        ]
        .concat(),
        [
            row(1),
            record(kind::CELL_BLANK, &[3, 0, 0, 0, 0, 0, 0, 255]),
        ]
        .concat(),
    ] {
        check(&with_body(&body)).unwrap();
    }
}

#[test]
fn mixed_caches_and_cross_chunk_duplicates() {
    let mut data = row(1);
    let mut col = 0;
    let mut add = |typ, value: &[u8]| {
        data.extend(cached(typ, col, value));
        col += 1;
    };
    for text in ["", "🍎漢\0"] {
        add(kind::FMLA_STRING, &wide(text));
    }
    for bit in [0, 1, 255] {
        add(kind::FMLA_BOOL, &[bit]);
    }
    for x in [
        -0.0,
        f64::from_bits(0x7ff8_0000_0000_aa55),
        1.0,
        f64::INFINITY,
    ] {
        add(kind::FMLA_NUM, &x.to_le_bytes());
    }
    for code in [0, 7, 15, 23, 29, 36, 42, 43, 253] {
        add(kind::FMLA_ERROR, &[code]);
    }
    check(&with_body(&data)).unwrap();
    for body in [
        [
            row(2),
            cell(kind::CELL_ST, 2, &wide(&"x".repeat(32765))),
            cached(kind::FMLA_STRING, 2, &results()[0].1),
        ]
        .concat(),
        [
            row(2),
            cell(kind::CELL_ST, 0, &wide(&"x".repeat(32672))),
            row(3),
            cached(kind::FMLA_ERROR, 0, &[0x17]),
        ]
        .concat(),
    ] {
        for deflate in [false, true] {
            compare(&package(&with_body(&body), deflate, false)).unwrap();
        }
    }
}

#[test]
fn grid_preamble_and_feature_collections_are_checked() {
    let data = sheet();
    for typ in [kind::WS_DIM, kind::BEGIN_WS_VIEW, kind::SEL] {
        assert!(check(&change(&data, typ, Vec::clear)).is_err(), "{typ:?}");
    }
    let start = first(&data, kind::BEGIN_SHEET_DATA).offset();
    for invalid in [
        record(kind::COL_INFO, &[]),
        [
            record(kind::BEGIN_WS_VIEWS, &[]),
            record(kind::END_WS_VIEWS, &[]),
        ]
        .concat(),
        [record(kind::BEGIN_WS_VIEWS, &[]), record(kind::PANE, &[])].concat(),
    ] {
        let mut sheet = data.clone();
        sheet.splice(start..start, invalid);
        assert!(check(&sheet).is_err());
    }
    let data = with_body(&[row(0), rk(0, 42)].concat());
    let after =
        first(&data, kind::END_SHEET_DATA).offset() + record(kind::END_SHEET_DATA, &[]).len();
    let insert = |extra: Vec<u8>| {
        let mut sheet = data.clone();
        sheet.splice(after..after, extra);
        check(&sheet)
    };
    for typ in [
        kind::BEGIN_A_FILTER,
        kind::SHEET_PROTECTION,
        kind::SHEET_PROTECTION_ISO,
        kind::BEGIN_D_VALS,
        kind::BEGIN_D_VALS14,
        kind::BEGIN_COND_FORMATTING,
        kind::BEGIN_COND_FORMATTING14,
        kind::BEGIN_WEB_EXTENSIONS,
    ] {
        assert!(insert(record(typ, &[0])).is_err(), "{typ:?}");
    }
    assert!(matches!(
        insert(record(kind::SHEET_PROTECTION, &[])),
        Err(PackageError::InvalidLength {
            expected: 66,
            found: 0
        })
    ));
    for extra in [
        rk(0, 33),
        record(kind::ROW_HDR, &[1]),
        record(kind::CELL_ERROR, &[255]),
        record(kind::FMLA_STRING, &[1]),
        [
            record(kind::BEGIN_SHEET_DATA, &[]),
            row(0),
            rk(0, 5),
            record(kind::END_SHEET_DATA, &[]),
        ]
        .concat(),
        record(kind::END_SHEET_DATA, &[]),
        record(kind::MERGE_CELL, &[]),
        record(kind::H_LINK, &[]),
    ] {
        insert(extra).unwrap();
    }
    // A missing end marker in a merge or web-extension collection is a hard error.
    for typ in [kind::BEGIN_MERGE_CELLS, kind::BEGIN_WEB_EXTENSIONS] {
        assert!(insert(record(typ, &[])).is_err());
    }
    for extra in [vec![0x80], vec![4, 255, 255, 255, 255, 255]] {
        assert!(check(&[&data[..after], &extra].concat()).is_err());
    }
}
