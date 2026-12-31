//! Group definitions and the PtgExp cells that must surround them.

use super::*;

const SHARED: &[u8] = include_bytes!(
    "../../../../test-data/libreoffice-core/sc/qa/unit/data/xlsb/shared_formula.xlsb"
);
const ARRAY: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");

#[test]
fn existing_definitions_validate_both_streams_and_exact_length() {
    for (source, typ, prefix) in [(SHARED, kind::SHR_FMLA, 16), (ARRAY, kind::ARR_FMLA, 17)] {
        let data = ArchiveReader::new(source, ArchiveLimits::default())
            .unwrap()
            .read(SHEET)
            .unwrap();
        let frame = first(&data, typ).payload();
        let cce = u32::from_le_bytes(frame[prefix..prefix + 4].try_into().unwrap());
        let cb = prefix + 4 + usize::try_from(cce).unwrap();
        let replace = |bytes: &[u8]| {
            let changed = change(&data, typ, |d| *d = bytes.to_vec());
            repackage(source, &changed, true, false)
        };
        compare(&replace(frame)).unwrap();
        for end in [prefix - 1, prefix, cb - 1, cb, frame.len() - 1] {
            assert!(matches!(
                compare(&replace(&frame[..end])),
                Err(PackageError::InvalidLength { .. })
            ));
        }
        let mut extended = frame.to_vec();
        extended.push(0x20);
        assert!(matches!(
            compare(&replace(&extended)),
            Err(PackageError::InvalidFormula(_))
        ));
        for (at, length) in [(prefix, u32::MAX), (cb, 0xffff_fffe), (cb, 10)] {
            let mut bad = frame.to_vec();
            bad[at..at + 4].copy_from_slice(&length.to_le_bytes());
            let error = compare(&replace(&bad)).unwrap_err();
            if at == prefix {
                assert!(matches!(error, PackageError::InvalidFormula(_)));
            } else if length == 10 {
                assert!(matches!(error, PackageError::InvalidLength { .. }));
            } else {
                assert!(matches!(
                    error,
                    PackageError::Wire(litchi_xlsb::raw::Error::PayloadLimit { .. })
                ));
            }
        }
        for at in [prefix, cb] {
            let mut bad = frame.to_vec();
            bad[at..at + 4].copy_from_slice(&4097u32.to_le_bytes());
            assert!(matches!(
                compare_with_limits(&replace(&bad), Limits::new(4096, 4096)),
                Err(PackageError::Wire(litchi_xlsb::raw::Error::PayloadLimit {
                    length: 4097,
                    limit: 4096,
                    ..
                }))
            ));
        }
    }
}

fn placeholder(column: u32, target: u32) -> Vec<u8> {
    let frame = formula(&[1, 1, 0, 0, 0], &target.to_le_bytes());
    cell(kind::FMLA_BOOL, column, &[&[1][..], &frame].concat())
}

fn definition(typ: Kind, first: u32, tokens: &[u8]) -> Vec<u8> {
    let mut frame = [1, 1, first, 3]
        .into_iter()
        .flat_map(u32::to_le_bytes)
        .collect::<Vec<_>>();
    if typ == kind::ARR_FMLA {
        frame.push(0);
    }
    frame.extend_from_slice(&formula(tokens, &[])[2..]);
    record(typ, &frame)
}

#[test]
fn definitions_require_the_immediately_preceding_anchor_and_cover_each_member() {
    let anchor = placeholder(2, 2);
    let normal = cell(kind::FMLA_BOOL, 1, &[&[0][..], FORMULA].concat());
    for typ in [kind::SHR_FMLA, kind::ARR_FMLA] {
        let group = definition(typ, 2, TOKENS);
        let test = |records: &[&[u8]]| check(&with_body(&[row(1), records.concat()].concat()));
        test(&[&anchor, &group, &placeholder(3, 2)]).unwrap();
        let wider = definition(typ, 1, TOKENS);
        if typ == kind::SHR_FMLA {
            test(&[&normal, &anchor, &wider, &placeholder(3, 2)]).unwrap();
            assert!(matches!(
                test(&[&anchor, &wider, &placeholder(3, 1)]),
                Err(PackageError::InvalidFormula(_))
            ));
        } else {
            assert!(matches!(
                test(&[&anchor, &wider]),
                Err(PackageError::InvalidFormula(_))
            ));
        }
        for records in [
            vec![&rk(1, 2), &record(typ, &[])],
            vec![&group],
            vec![&normal, &group],
            vec![&anchor, &record(kind::CELL_META, &[0; 4]), &group],
            vec![&anchor, &group, &group],
            vec![&anchor, &group, &placeholder(4, 2)],
            vec![&placeholder(2, 1), &group],
            vec![&anchor, &definition(typ, 3, TOKENS)],
            vec![&anchor, &definition(typ, 2, &[1])],
        ] {
            let pieces = records.iter().map(|r| r.as_slice()).collect::<Vec<_>>();
            assert!(matches!(
                test(&pieces),
                Err(PackageError::InvalidFormula(_))
            ));
        }
        assert!(matches!(
            test(&[&normal, &record(typ, &[0])]),
            Err(PackageError::InvalidLength { .. })
        ));
        for extra in [&[][..], &[7]] {
            let empty = change(&group, typ, |d| {
                d.truncate(if typ == kind::SHR_FMLA { 16 } else { 17 });
                d.extend_from_slice(&formula(&[], extra)[2..]);
            });
            assert!(matches!(
                test(&[&anchor, &empty]),
                Err(PackageError::InvalidFormula(_))
            ));
        }
        let bad_range = change(&group, typ, |d| d[4..8].fill(0));
        assert!(matches!(
            test(&[&anchor, &bad_range]),
            Err(PackageError::InvalidCellReference(_))
        ));
        if typ == kind::ARR_FMLA {
            // Excel sets the unused bits beside the calculation bit.
            let unused_flags = change(&group, typ, |d| d[16] = 2);
            test(&[&anchor, &unused_flags]).unwrap();
        }
    }
}

#[test]
fn placeholder_and_expression_framing() {
    for invalid in [
        placeholder(2, 2),
        cell(
            kind::FMLA_ERROR,
            2,
            &[&[7][..], &formula(&[1], &[])].concat(),
        ),
        cell(
            kind::FMLA_STRING,
            1,
            &[wide("foo"), formula(&[], &[])].concat(),
        ),
    ] {
        assert!(matches!(
            check(&with_body(&[row(1), invalid].concat())),
            Err(PackageError::InvalidFormula(_))
        ));
    }
    // An unsupported token can still carry a usable cached result.
    let opaque = cell(
        kind::FMLA_STRING,
        3,
        &[wide("opaque"), formula(&[0x7f], &[])].concat(),
    );
    check(&with_body(&[row(1), opaque].concat())).unwrap();
}

#[test]
fn formula_lookahead_survives_a_chunk_boundary() {
    for typ in [kind::SHR_FMLA, kind::ARR_FMLA] {
        let anchor = placeholder(2, 2);
        let group = definition(typ, 2, TOKENS);
        let start = first(&sheet(), kind::ROW_HDR).offset();
        // One kind byte plus three length bytes precede this padding.
        let padding = 65536 - start - row(1).len() - anchor.len() - 4;
        for crossing in [0, 1, group.len() - 1] {
            let pad = record(kind::CELL_META, &vec![0; padding - crossing]);
            let body = [
                row(1),
                pad,
                anchor.clone(),
                group.clone(),
                placeholder(3, 2),
            ]
            .concat();
            let data = with_body(&body);
            assert_eq!(first(&data, typ).offset(), 65536 - crossing);
            for deflate in [false, true] {
                compare(&package(&data, deflate, false)).unwrap();
                let bad = change(&data, typ, |d| d.push(1));
                assert!(matches!(
                    compare(&package(&bad, deflate, false)),
                    Err(PackageError::InvalidFormula(_))
                ));
            }
        }
    }
}
