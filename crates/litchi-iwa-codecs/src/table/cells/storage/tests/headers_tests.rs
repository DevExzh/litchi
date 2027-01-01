use super::*;

#[test]
fn raw_header_records_and_size_rewrite_preserve_unknowns_and_order() {
    let mut third = header_record(3, 40.0f32.to_bits());
    v(&mut third, 99, 990);
    let first = header_record(1, 20.0f32.to_bits());
    let mut source = header_bucket(&[third.clone(), first.clone()]);
    v(&mut source, 100, 1);

    let mut raw = RawHeaders::default();
    decode_header_storage_bucket_with_visitor(&source, rewrite_options(), &mut raw).unwrap();
    assert_eq!(raw.records[0].0, third);
    assert_eq!(raw.records[0].1.index(), 3);
    assert_eq!(raw.records[1].0, first);

    let edits = [
        HeaderSizeEdit::set(3, 98.0f32.to_bits()),
        HeaderSizeEdit::set(2, 44.0f32.to_bits()),
    ];
    let plan = plan_header_storage_bucket_sizes(&source, 4, &edits, rewrite_options()).unwrap();
    let requirements = plan.requirements();
    let (rewritten, report) =
        execute_header_storage_bucket_size_plan(plan, rewrite_options()).unwrap();
    assert_eq!(
        (report.updated(), report.inserted(), report.removed()),
        (1, 1, 0)
    );
    assert_eq!(requirements.output_bytes(), rewritten.len());
    assert_eq!(
        requirements.result_upper_bound().fields(),
        report.result().fields()
    );
    assert_eq!(
        requirements.result_upper_bound().work_bytes(),
        report.result().work_bytes()
    );
    let mut after = RawHeaders::default();
    decode_header_storage_bucket_with_visitor(&rewritten, rewrite_options(), &mut after).unwrap();
    assert_eq!(
        after
            .records
            .iter()
            .map(|record| record.1.index())
            .collect::<Vec<_>>(),
        [2, 3, 1]
    );
    assert_eq!(after.records[1].1.size_bits(), 98.0f32.to_bits());
    assert!(after.records[1].0.ends_with(&third[third.len() - 3..]));
    assert_eq!(after.records[2].0, first);
    assert!(
        rewritten
            .windows(3)
            .any(|window| window == [0xa0, 0x06, 0x01])
    );
}

#[test]
fn header_bucket_preserves_unknown_overlong_scalars_and_groups() {
    let mut record = header_record(1, 10.0f32.to_bits());
    // Unknown scalar values may use a non-minimal varint.  The key and
    // length framing remain canonical, while the complete source field
    // must survive a selected size rewrite byte-for-byte.
    key(&mut record, 99, 0);
    record.extend_from_slice(&[0x80, 0x00]);
    let mut group = Vec::new();
    unknown_group(&mut group, 100, 101, 0x9000);
    record.extend_from_slice(&group);
    let mut source = header_bucket(&[record]);
    key(&mut source, 102, 0);
    source.extend_from_slice(&[0x81, 0x00]);

    decode_header_storage_bucket(&source, rewrite_options()).unwrap();
    let (rewritten, _) = rewrite_header_storage_bucket_sizes(
        &source,
        2,
        &[HeaderSizeEdit::set(1, 20.0f32.to_bits())],
        rewrite_options(),
    )
    .unwrap();
    assert!(rewritten.windows(2).any(|window| window == [0x98, 0x06]));
    assert!(rewritten.windows(2).any(|window| window == [0x80, 0x00]));
    assert!(rewritten.windows(2).any(|window| window == [0x81, 0x00]));
    assert!(rewritten.windows(group.len()).any(|window| window == group));
}

#[test]
fn clear_removes_only_canonical_minimal_and_otherwise_patches_positive_zero() {
    let canonical = header_record(0, 25.0f32.to_bits());
    let mut unknown = header_record(1, 30.0f32.to_bits());
    b(&mut unknown, 5, &reference(9));
    v(&mut unknown, 99, 7);
    let source = header_bucket(&[canonical, unknown.clone()]);
    let edits = [HeaderSizeEdit::remove(0), HeaderSizeEdit::remove(1)];
    let (rewritten, report) =
        rewrite_header_storage_bucket_sizes(&source, 2, &edits, rewrite_options()).unwrap();
    assert_eq!(
        (report.updated(), report.inserted(), report.removed()),
        (1, 0, 1)
    );
    let mut after = RawHeaders::default();
    decode_header_storage_bucket_with_visitor(&rewritten, rewrite_options(), &mut after).unwrap();
    assert_eq!(after.records.len(), 1);
    assert_eq!(after.records[0].1.index(), 1);
    assert_eq!(after.records[0].1.size_bits(), 0.0f32.to_bits());
    assert_eq!(after.records[0].1.cell_style().unwrap().identifier(), 9);
    assert!(after.records[0].0.ends_with(&unknown[unknown.len() - 2..]));
}

#[test]
fn removal_result_upper_bound_matches_candidate_work_and_fields() {
    let source = header_bucket(&[
        header_record(0, 25.0f32.to_bits()),
        header_record(1, 30.0f32.to_bits()),
    ]);
    let edit = HeaderSizeEdit::remove(0);
    let plan = plan_header_storage_bucket_sizes(&source, 2, &[edit], rewrite_options())
        .expect("canonical removal should plan");
    let requirements = plan.requirements();
    let (candidate, report) =
        execute_header_storage_bucket_size_plan(plan, rewrite_options()).unwrap();
    assert_eq!(requirements.output_bytes(), candidate.len());
    assert_eq!(
        requirements.result_upper_bound().fields(),
        report.result().fields()
    );
    assert_eq!(
        requirements.result_upper_bound().work_bytes(),
        report.result().work_bytes()
    );
}

#[test]
fn size_rewrite_rejects_duplicate_and_out_of_range_source_or_edits() {
    let record = header_record(1, 10.0f32.to_bits());
    let duplicate = header_bucket(&[record.clone(), record]);
    assert!(
        rewrite_header_storage_bucket_sizes(
            &duplicate,
            2,
            &[HeaderSizeEdit::set(1, 20.0f32.to_bits())],
            rewrite_options(),
        )
        .is_err()
    );

    let out_of_range = header_bucket(&[header_record(2, 10.0f32.to_bits())]);
    assert!(
        rewrite_header_storage_bucket_sizes(&out_of_range, 2, &[], rewrite_options(),).is_err()
    );

    let source = header_bucket(&[header_record(0, 10.0f32.to_bits())]);
    assert!(
        rewrite_header_storage_bucket_sizes(
            &source,
            2,
            &[HeaderSizeEdit::set(1, 1), HeaderSizeEdit::remove(1)],
            rewrite_options(),
        )
        .is_err()
    );
    assert!(
        rewrite_header_storage_bucket_sizes(
            &source,
            2,
            &[HeaderSizeEdit::set(2, 1)],
            rewrite_options(),
        )
        .is_err()
    );
}

#[test]
fn rewrite_preflight_rejects_exhausted_edit_budget_before_staging() {
    let source = header_bucket(&[]);
    let before = source.clone();
    let edits = [HeaderSizeEdit::set(0, 10.0f32.to_bits())];
    let error = plan_header_storage_bucket_sizes(
        &source,
        1,
        &edits,
        DecodeOptions::new(128, 1, 4096, 64, 0, 0),
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: 6,
            maximum: 1
        })
    ));
    assert_eq!(source, before);
    assert_eq!(edits[0].index(), 0);
}

#[test]
fn rewrite_in_place_update_accepts_exact_source_field_budget_and_preserves_unknowns() {
    let mut record = header_record(1, 10.0f32.to_bits());
    b(&mut record, 99, b"opaque");
    let mut source = header_bucket(&[record.clone()]);
    v(&mut source, 100, 77);
    let before = source.clone();
    let (_, source_report) =
        decode_header_storage_bucket_with_report(&source, rewrite_options()).unwrap();
    let exact_fields = DecodeOptions::new(
        source.len(),
        source_report.fields(),
        usize::MAX,
        source_report.max_depth(),
        source_report.references(),
        source_report.text_bytes(),
    );

    let (rewritten, report) = rewrite_header_storage_bucket_sizes(
        &source,
        2,
        &[HeaderSizeEdit::set(1, 20.0f32.to_bits())],
        exact_fields,
    )
    .expect("an in-place update should not consume additional fields");

    assert_eq!(source, before);
    assert_eq!(report.source().fields(), source_report.fields());
    assert_eq!(report.result().fields(), source_report.fields());
    assert_eq!(
        (report.updated(), report.inserted(), report.removed()),
        (1, 0, 0)
    );
    assert!(rewritten.ends_with(&[0xa0, 0x06, 77]));

    let mut after = RawHeaders::default();
    decode_header_storage_bucket_with_visitor(&rewritten, rewrite_options(), &mut after).unwrap();
    assert_eq!(after.records.len(), 1);
    assert_eq!(after.records[0].1.size_bits(), 20.0f32.to_bits());
    assert!(after.records[0].0.ends_with(b"opaque"));
    assert_eq!(after.records[0].0.len(), record.len());
}

#[test]
fn size_rewrite_scales_linearly_and_refuses_output_max_minus_one() {
    let make_bucket = |count: u32| {
        let mut bucket = Vec::new();
        v(&mut bucket, 1, 7);
        for index in 0..count {
            b(&mut bucket, 2, &header_record(index, 10.0f32.to_bits()));
        }
        bucket
    };
    let small = make_bucket(4096);
    let large = make_bucket(8192);
    let scalable = |source: &[u8]| {
        DecodeOptions::new(
            source.len().saturating_add(64),
            usize::MAX,
            usize::MAX,
            64,
            0,
            0,
        )
    };
    let (_, small_report) =
        rewrite_header_storage_bucket_sizes(&small, 4096, &[], scalable(&small)).unwrap();
    let (_, large_report) =
        rewrite_header_storage_bucket_sizes(&large, 8192, &[], scalable(&large)).unwrap();
    assert!(
        large_report.rewrite_work_bytes()
            <= small_report.rewrite_work_bytes().saturating_mul(23) / 10 + 64
    );

    let source = header_bucket(&[]);
    let generous = DecodeOptions::new(128, 128, 4096, 64, 0, 0);
    let plan = plan_header_storage_bucket_sizes(
        &source,
        1,
        &[HeaderSizeEdit::set(0, 10.0f32.to_bits())],
        generous,
    )
    .unwrap();
    let requirements = plan.requirements();
    let exact = requirements.output_bytes();
    assert_eq!(requirements.result_upper_bound().source_bytes(), exact);
    let error = execute_header_storage_bucket_size_plan(
        plan,
        DecodeOptions::new(exact - 1, 128, 4096, 64, 0, 0),
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Bytes { observed, maximum })
            if observed == exact && maximum == exact - 1
    ));
}

#[test]
fn new_sizes_interleave_with_existing_headers() {
    let size = 18.0f32.to_bits();
    let source = header_bucket(&[header_record(1, size), header_record(3, size)]);
    let edits = [4, 0, 2].map(|index| HeaderSizeEdit::set(index, size));
    let (rewritten, _) =
        rewrite_header_storage_bucket_sizes(&source, 5, &edits, rewrite_options()).unwrap();
    let expected = [0, 1, 2, 3, 4].map(|index| header_record(index, size));
    assert_eq!(rewritten, header_bucket(&expected));
}
