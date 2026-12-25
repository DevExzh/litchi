use super::*;

#[test]
fn list_exact_limits_are_inclusive_and_each_max_minus_one_is_typed() {
    let source = list_oracle().encode_to_vec();
    let (_, report) = decode_table_data_list_with_report(&source, options(&source)).unwrap();
    let exact = DecodeOptions::new(
        source.len(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.references(),
        report.text_bytes(),
    );
    let (_, exact_report) = decode_table_data_list_with_report(&source, exact).unwrap();
    assert_eq!(exact_report, report);

    let error = decode_table_data_list(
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
        error.resource_limit(),
        Some(DecodeLimit::Bytes { .. })
    ));
    let error = decode_table_data_list(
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
        error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    let error = decode_table_data_list(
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
        error.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    let error = decode_table_data_list(
        &source,
        DecodeOptions::new(
            source.len(),
            usize::MAX,
            usize::MAX,
            64,
            report.references() - 1,
            usize::MAX,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::References { .. })
    ));
    let error = decode_table_data_list(
        &source,
        DecodeOptions::new(
            source.len(),
            usize::MAX,
            usize::MAX,
            64,
            usize::MAX,
            report.text_bytes() - 1,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Text { .. })
    ));
    let error = decode_table_data_list(
        &source,
        DecodeOptions::new(
            source.len(),
            usize::MAX,
            usize::MAX,
            report.max_depth() - 1,
            usize::MAX,
            usize::MAX,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));
}

#[test]
fn list_callbacks_are_observable_before_a_later_entry_error_and_source_stays_immutable() {
    let first = list_entry_oracle(61, false).encode_to_vec();
    let mut malformed_later = entry_minimal();
    v(&mut malformed_later, 1, 62);
    let mut source = list_minimal();
    b(&mut source, 3, &first);
    b(&mut source, 3, &malformed_later);
    let before = source.clone();

    // StorageVisitor is intentionally streaming: a callback for the first
    // entry can run before strict validation discovers a later duplicate.
    // The codec cannot roll that callback back; callers must stage effects.
    let mut visitor = ListCollector::for_source(&source);
    assert!(decode_table_data_list_with_visitor(&source, options(&source), &mut visitor).is_err());
    assert_eq!(visitor.entries.len(), 1);
    assert_eq!(visitor.entries[0].key, 61);
    assert_eq!(source, before);
}

#[derive(Default)]
struct AllocationRefusingListVisitor {
    entries: usize,
}

impl StorageVisitor for AllocationRefusingListVisitor {
    fn visit_list_entry(
        &mut self,
        _entry: TableDataListEntrySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        self.entries += 1;
        Err(DecodeError::allocation(2))
    }
}

#[test]
fn list_visitor_forwards_staging_allocation_failure_without_mutating_source() {
    let source = list_oracle().encode_to_vec();
    let before = source.clone();
    let mut visitor = AllocationRefusingListVisitor::default();
    let error =
        decode_table_data_list_with_visitor(&source, options(&source), &mut visitor).unwrap_err();

    assert_eq!(visitor.entries, 1);
    assert_eq!(error.allocation_requested(), Some(2));
    assert_eq!(source, before);
}

#[derive(Default)]
struct RichTextReferenceCollector {
    payload_ids: Vec<u64>,
    segment_ids: Vec<u64>,
}

impl StorageVisitor for RichTextReferenceCollector {
    fn visit_list_entry(
        &mut self,
        entry: TableDataListEntrySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        if let Some(reference) = entry.rich_text_payload() {
            self.payload_ids.push(reference.identifier());
        }
        Ok(())
    }

    fn visit_list_segment(&mut self, reference: ReferenceRecord<'_>) -> Result<(), DecodeError> {
        self.segment_ids.push(reference.reference().identifier());
        Ok(())
    }
}

#[test]
fn rich_text_reference_visitors_expose_root_and_segment_entries_and_ranges() {
    let mut root = Vec::new();
    v(
        &mut root,
        1,
        u64::try_from(tst::table_data_list::ListType::RichTextPayload as i32).unwrap(),
    );
    v(&mut root, 2, 50);
    b(&mut root, 3, &rich_text_entry(10, 77));
    b(&mut root, 3, &rich_text_entry(11, 99));
    b(&mut root, 4, &reference(901));

    let mut root_visitor = RichTextReferenceCollector::default();
    let (root_snapshot, root_report) =
        decode_table_data_list_with_visitor(&root, options(&root), &mut root_visitor).unwrap();
    assert_eq!(
        root_snapshot.list_type(),
        tst::table_data_list::ListType::RichTextPayload as i32
    );
    assert_eq!(root_visitor.payload_ids, [77, 99]);
    assert_eq!(root_visitor.segment_ids, [901]);
    assert_eq!(root_report.references(), 3);

    let mut segment = Vec::new();
    v(
        &mut segment,
        1,
        u64::try_from(tst::table_data_list::ListType::RichTextPayload as i32).unwrap(),
    );
    b(&mut segment, 2, &{
        let mut range = Vec::new();
        v(&mut range, 1, 10);
        v(&mut range, 2, 2);
        range
    });
    b(&mut segment, 3, &rich_text_entry(10, 77));
    b(&mut segment, 3, &rich_text_entry(11, 123));

    let mut segment_visitor = RichTextReferenceCollector::default();
    let (segment_snapshot, segment_report) = decode_table_data_list_segment_with_visitor(
        &segment,
        options(&segment),
        &mut segment_visitor,
    )
    .unwrap();
    assert_eq!(
        segment_snapshot.list_type(),
        tst::table_data_list::ListType::RichTextPayload as i32
    );
    assert_eq!(
        (
            segment_snapshot.key_range_location(),
            segment_snapshot.key_range_length()
        ),
        (10, 2)
    );
    assert_eq!(segment_visitor.payload_ids, [77, 123]);
    assert!(segment_visitor.segment_ids.is_empty());
    assert_eq!(segment_report.references(), 2);
}

#[test]
fn list_visitor_accepts_exact_aggregate_limits_and_rejects_each_tightened_limit() {
    let source = list_oracle().encode_to_vec();
    let (_, report) = decode_table_data_list_with_report(&source, options(&source)).unwrap();
    let exact = DecodeOptions::new(
        source.len(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.references(),
        report.text_bytes(),
    );
    let mut visitor = ListCollector::for_source(&source);
    let (_, visitor_report) =
        decode_table_data_list_with_visitor(&source, exact, &mut visitor).unwrap();
    assert_eq!(visitor_report, report);

    let tightened = [
        DecodeOptions::new(
            source.len() - 1,
            usize::MAX,
            usize::MAX,
            64,
            usize::MAX,
            usize::MAX,
        ),
        DecodeOptions::new(
            source.len(),
            report.fields() - 1,
            usize::MAX,
            64,
            usize::MAX,
            usize::MAX,
        ),
        DecodeOptions::new(
            source.len(),
            usize::MAX,
            report.work_bytes() - 1,
            64,
            usize::MAX,
            usize::MAX,
        ),
        DecodeOptions::new(
            source.len(),
            usize::MAX,
            usize::MAX,
            report.max_depth() - 1,
            usize::MAX,
            usize::MAX,
        ),
        DecodeOptions::new(
            source.len(),
            usize::MAX,
            usize::MAX,
            64,
            report.references() - 1,
            usize::MAX,
        ),
        DecodeOptions::new(
            source.len(),
            usize::MAX,
            usize::MAX,
            64,
            usize::MAX,
            report.text_bytes() - 1,
        ),
    ];
    let expected = [
        DecodeLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        },
        DecodeLimit::Fields {
            observed: report.fields(),
            maximum: report.fields() - 1,
        },
        DecodeLimit::Work {
            observed: report.work_bytes(),
            maximum: report.work_bytes() - 1,
        },
        DecodeLimit::Nesting {
            observed: report.max_depth(),
            maximum: report.max_depth() - 1,
        },
        DecodeLimit::References {
            observed: report.references(),
            maximum: report.references() - 1,
        },
        DecodeLimit::Text {
            observed: report.text_bytes(),
            maximum: report.text_bytes() - 1,
        },
    ];
    for (options, expected) in tightened.into_iter().zip(expected) {
        let error = decode_table_data_list_with_visitor(&source, options, &mut ()).unwrap_err();
        assert_eq!(error.resource_limit(), Some(expected));
    }
}
