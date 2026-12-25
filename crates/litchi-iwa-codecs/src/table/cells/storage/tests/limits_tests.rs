use super::*;

#[test]
fn canonical_selected_failures_and_external_references_fail_closed() {
    let mut duplicate = row(1);
    v(&mut duplicate, 1, 2);
    assert!(decode_tile_row_info(&duplicate, options(&duplicate)).is_err());
    let overlong = [0x88, 0x00, 0x00];
    assert!(decode_tile_row_info(&overlong, options(&overlong)).is_err());
    let mut bad_bool = Vec::new();
    v(&mut bad_bool, 2, 1);
    v(&mut bad_bool, 3, 2);
    assert!(decode_tile_storage(&bad_bool, options(&bad_bool)).is_err());
    let mut headers = Vec::new();
    v(&mut headers, 1, 1);
    b(&mut headers, 2, &external_reference(9));
    assert!(decode_header_storage(&headers, options(&headers)).is_err());
    let invalid_utf8 = [0x0a, 0x01, 0xff, 0x20, 0x00, 0x30, 0x00, 0x38, 0x00];
    assert!(decode_table_model(&invalid_utf8, options(&invalid_utf8)).is_err());
}

#[test]
fn exact_limits_are_inclusive_and_max_minus_one_is_typed() {
    let source = tile(3);
    let (_, report) = decode_tile_with_report(&source, options(&source)).unwrap();
    let exact = DecodeOptions::new(
        source.len(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.references(),
        report.text_bytes(),
    );
    assert!(decode_tile(&source, exact).is_ok());
    let fields = decode_tile(
        &source,
        DecodeOptions::new(
            source.len(),
            report.fields() - 1,
            usize::MAX,
            64,
            usize::MAX,
            usize::MAX,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    let work = decode_tile(
        &source,
        DecodeOptions::new(
            source.len(),
            usize::MAX,
            report.work_bytes() - 1,
            64,
            usize::MAX,
            usize::MAX,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        work.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    let bytes = decode_tile(
        &source,
        DecodeOptions::new(
            source.len() - 1,
            usize::MAX,
            usize::MAX,
            64,
            usize::MAX,
            usize::MAX,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        bytes.resource_limit(),
        Some(DecodeLimit::Bytes { .. })
    ));
}

#[test]
fn text_and_reference_limits_are_exact() {
    let mut entry = Vec::new();
    v(&mut entry, 1, 1);
    v(&mut entry, 2, 1);
    b(&mut entry, 3, b"abcd");
    b(&mut entry, 4, &reference(2));
    let (_, report) = decode_table_data_list_entry_with_report(&entry, options(&entry)).unwrap();
    assert_eq!((report.text_bytes(), report.references()), (4, 1));
    let text =
        decode_table_data_list_entry(&entry, DecodeOptions::new(entry.len(), 100, 1000, 64, 1, 3))
            .unwrap_err();
    assert!(matches!(
        text.resource_limit(),
        Some(DecodeLimit::Text { .. })
    ));
    let refs =
        decode_table_data_list_entry(&entry, DecodeOptions::new(entry.len(), 100, 1000, 64, 0, 4))
            .unwrap_err();
    assert!(matches!(
        refs.resource_limit(),
        Some(DecodeLimit::References { .. })
    ));
}

#[test]
fn wide_4096_to_8192_routes_scale_linearly_and_max_minus_one_preempts() {
    let small_source = tile(4096);
    let large_source = tile(8192);
    let (_, small) = decode_tile_with_report(&small_source, options(&small_source)).unwrap();
    let (_, large) = decode_tile_with_report(&large_source, options(&large_source)).unwrap();
    assert_eq!(large.fields() - 4, 2 * (small.fields() - 4));
    assert!(large.work_bytes() <= small.work_bytes() * 23 / 10 + 32);
    let error = decode_tile(
        &large_source,
        DecodeOptions::new(large_source.len(), large.fields() - 1, usize::MAX, 64, 0, 0),
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let mut references = Vec::new();
    v(&mut references, 1, 1);
    for id in 1..=8192u64 {
        b(&mut references, 2, &reference(id));
    }
    let error = decode_header_storage(
        &references,
        DecodeOptions::new(references.len(), usize::MAX, usize::MAX, 64, 8191, 0),
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::References {
            observed: 8192,
            maximum: 8191
        })
    ));
}
