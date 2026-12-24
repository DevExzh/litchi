use super::{EncodeError, EncodeLimit, EncodeOptions, encode_merge_formula};

const OWNER: [u32; 4] = [1, 2, 3, 4];

fn encode() -> (Vec<u8>, super::EncodeReport) {
    encode_merge_formula(OWNER, 2, 9, 3, 8, EncodeOptions::default()).unwrap()
}

#[test]
fn emits_constant_size_native_formula() {
    let (output, report) = encode();
    // Golden bytes from the native Numbers TSCE/TSP writer for the same
    // owner and inclusive rectangle. This catches field ordering and the
    // preserve-rectangle flag independently of the generated oracle.
    assert_eq!(
        output.as_slice(),
        [
            0x0a, 0x36, 0x0a, 0x2b, 0x08, 0x43, 0xe2, 0x01, 0x0a, 0x0a, 0x08, 0x10, 0x01, 0x18,
            0x02, 0x20, 0x03, 0x28, 0x04, 0x8a, 0x02, 0x08, 0x08, 0x01, 0x10, 0x01, 0x18, 0x01,
            0x20, 0x01, 0xc2, 0x02, 0x0e, 0x1a, 0x04, 0x08, 0x03, 0x10, 0x08, 0x22, 0x04, 0x08,
            0x02, 0x10, 0x09, 0x28, 0x01, 0x0a, 0x07, 0x08, 0x10, 0x10, 0xa8, 0x01, 0x18, 0x01,
        ]
    );
    assert_eq!(report.output_bytes(), output.len());
    assert_eq!(report.fields(), 26);
    assert_eq!(report.allocations(), 10);
    assert_eq!(report.work_bytes(), 836);

    let (huge, huge_report) = encode_merge_formula(
        OWNER,
        u32::MAX - 3,
        u32::MAX,
        0,
        u32::MAX,
        EncodeOptions::default(),
    )
    .unwrap();
    assert!(huge.len() < 128);
    assert_eq!(huge_report.fields(), report.fields());
    assert!(huge_report.work_bytes() > report.work_bytes());
}

#[test]
fn single_axis_tracts_omit_the_end_and_charge_only_stored_fields() {
    for (r, c, fields) in [(4, 2, 24), (4, 8, 25), (9, 2, 25), (9, 8, 26)] {
        let (data, report) =
            encode_merge_formula(OWNER, 4, r, 2, c, EncodeOptions::default()).unwrap();
        assert_eq!(report.fields(), fields);
        let exact = EncodeOptions::new(data.len(), fields, report.work_bytes());
        let (again, measured) = encode_merge_formula(OWNER, 4, r, 2, c, exact).unwrap();
        assert_eq!(again, data);
        assert_eq!(measured, report);
        assert!(matches!(
            encode_merge_formula(OWNER, 4, r, 2, c, exact.with_max_fields(fields - 1)),
            Err(EncodeError::Limit(EncodeLimit::Fields { observed, .. })) if observed == fields
        ));
        assert!(matches!(
            encode_merge_formula(
                OWNER,
                4,
                r,
                2,
                c,
                exact.with_max_work_bytes(report.work_bytes() - 1)
            ),
            Err(EncodeError::Limit(EncodeLimit::WorkBytes { .. }))
        ));
    }
}

#[test]
fn rejects_inverted_ranges_before_allocation() {
    let result = encode_merge_formula(OWNER, 4, 3, 0, 0, EncodeOptions::default());
    assert!(matches!(result, Err(EncodeError::InvalidRange)));
}

#[test]
fn reports_each_finite_limit_exactly() {
    let (_, report) = encode();
    let output = encode_merge_formula(
        OWNER,
        2,
        9,
        3,
        8,
        EncodeOptions::default().with_max_output_bytes(report.output_bytes() - 1),
    );
    assert!(matches!(
        output,
        Err(EncodeError::Limit(EncodeLimit::OutputBytes { .. }))
    ));

    let fields = encode_merge_formula(
        OWNER,
        2,
        9,
        3,
        8,
        EncodeOptions::default().with_max_fields(25),
    );
    assert!(matches!(
        fields,
        Err(EncodeError::Limit(EncodeLimit::Fields { .. }))
    ));

    let work = encode_merge_formula(
        OWNER,
        2,
        9,
        3,
        8,
        EncodeOptions::default().with_max_work_bytes(report.work_bytes() - 1),
    );
    assert!(matches!(
        work,
        Err(EncodeError::Limit(EncodeLimit::WorkBytes { .. }))
    ));
}
