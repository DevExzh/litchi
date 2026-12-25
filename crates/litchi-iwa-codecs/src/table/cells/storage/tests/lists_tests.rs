use super::*;

#[test]
fn list_root_entry_and_segment_match_native_presence_order_borrowing_and_reports() {
    let expected = list_oracle();
    let source = expected.encode_to_vec();
    let before = source.clone();
    let native = tst::TableDataList::decode_from_slice(source.as_slice()).unwrap();
    let expected_entries = native
        .entries
        .iter()
        .map(native_entry_fact)
        .collect::<Vec<_>>();
    let expected_segments = native
        .segments
        .iter()
        .map(|reference| SegmentFact {
            raw: reference.encode_to_vec(),
            reference: native_reference_fact(reference),
        })
        .collect::<Vec<_>>();

    let mut visitor = ListCollector::for_source(&source);
    let (visited, visitor_report) =
        decode_table_data_list_with_visitor(&source, options(&source), &mut visitor).unwrap();
    let (scalar, scalar_report) =
        decode_table_data_list_with_report(&source, options(&source)).unwrap();

    assert_eq!(source, before);
    assert_eq!(visited, scalar);
    assert_eq!(visitor_report, scalar_report);
    assert_eq!(visited.list_type(), native.list_type);
    assert_eq!(visited.next_list_id(), native.next_list_id);
    assert_eq!(visited.is_new_for_bnc(), native.is_new_for_bnc);
    assert_eq!(visitor.entries, expected_entries);
    assert_eq!(visitor.segments, expected_segments);
    assert_eq!(visitor.entries[0].key, 19);
    assert_eq!(visitor.entries[1].key, 3);
    assert_eq!(visitor.segments[0].reference.identifier, 201);
    assert_eq!(visitor.segments[1].reference.identifier, 202);
    assert!(visitor.borrowed_payloads.len() >= 8);

    let absent_source = list_minimal();
    let absent_native = tst::TableDataList::decode_from_slice(absent_source.as_slice()).unwrap();
    let absent = decode_table_data_list(&absent_source, options(&absent_source)).unwrap();
    assert_eq!(absent.is_new_for_bnc(), None);
    assert_eq!(absent_native.is_new_for_bnc, None);
}

#[test]
fn root_comment_entry_removal_preserves_unselected_source_bytes_and_reports() {
    let mut source = Vec::new();
    v(&mut source, 1, 10);
    v(&mut source, 2, 9);
    let first = comment_entry(7, 1, 114);
    let retained = rich_text_entry(8, 700);
    b(&mut source, 3, &first);
    unknown_fields(&mut source, 91);
    b(&mut source, 3, &retained);
    let removal = TableDataListEntryRemoval::new(7, 1, 114);

    let (output, report) =
        remove_table_data_list_entry_with_report(&source, removal, options(&source)).unwrap();

    let mut expected = Vec::new();
    v(&mut expected, 1, 10);
    v(&mut expected, 2, 9);
    unknown_fields(&mut expected, 91);
    b(&mut expected, 3, &retained);
    assert_eq!(output, expected);
    assert_eq!(report.source().source_bytes(), source.len());
    assert_eq!(report.output_bytes(), output.len());
    assert_eq!(report.result().source_bytes(), output.len());
    assert_eq!(
        report.rewrite_work_bytes(),
        report.source().work_bytes()
            + report.selection().work_bytes()
            + source.len()
            + output.len()
            + report.result().work_bytes()
            + report.verification().work_bytes()
    );
}

#[test]
fn root_comment_entry_removal_rejects_mismatch_duplicate_and_mixed_payloads() {
    let removal = TableDataListEntryRemoval::new(7, 1, 114);
    let mut valid = list_minimal();
    b(&mut valid, 3, &comment_entry(7, 1, 114));
    for invalid_removal in [
        TableDataListEntryRemoval::new(8, 1, 114),
        TableDataListEntryRemoval::new(7, 2, 114),
        TableDataListEntryRemoval::new(7, 1, 115),
    ] {
        assert!(remove_table_data_list_entry(&valid, invalid_removal, options(&valid)).is_err());
    }

    let mut duplicate = valid.clone();
    b(&mut duplicate, 3, &comment_entry(7, 1, 114));
    assert!(remove_table_data_list_entry(&duplicate, removal, options(&duplicate)).is_err());

    let mut mixed_entry = comment_entry(7, 1, 114);
    b(&mut mixed_entry, 9, &reference(700));
    let mut mixed = list_minimal();
    b(&mut mixed, 3, &mixed_entry);
    assert!(remove_table_data_list_entry(&mixed, removal, options(&mixed)).is_err());

    let mut unknown_entry = comment_entry(7, 1, 114);
    v(&mut unknown_entry, 90, 1);
    let mut unknown = Vec::new();
    v(&mut unknown, 1, 10);
    v(&mut unknown, 2, 8);
    b(&mut unknown, 3, &unknown_entry);
    assert!(remove_table_data_list_entry(&unknown, removal, options(&unknown)).is_err());

    let mut extended_reference = reference(114);
    v(&mut extended_reference, 90, 1);
    let mut extended_entry = Vec::new();
    v(&mut extended_entry, 1, 7);
    v(&mut extended_entry, 2, 1);
    b(&mut extended_entry, 10, &extended_reference);
    let mut extended = Vec::new();
    v(&mut extended, 1, 10);
    v(&mut extended, 2, 8);
    b(&mut extended, 3, &extended_entry);
    assert!(remove_table_data_list_entry(&extended, removal, options(&extended)).is_err());
}

#[test]
fn root_comment_entry_removal_enforces_comment_list_and_preallocation_limits() {
    let removal = TableDataListEntryRemoval::new(7, 1, 114);
    let mut wrong_type = list_minimal();
    b(&mut wrong_type, 3, &comment_entry(7, 1, 114));
    assert!(remove_table_data_list_entry(&wrong_type, removal, options(&wrong_type)).is_err());

    let mut source = Vec::new();
    v(&mut source, 1, 10);
    v(&mut source, 2, 8);
    b(&mut source, 3, &comment_entry(7, 1, 114));
    let broad = options(&source);
    let (_, report) = remove_table_data_list_entry_with_report(&source, removal, broad).unwrap();
    let exact = DecodeOptions::new(
        source.len(),
        broad.max_fields,
        report.rewrite_work_bytes(),
        broad.recursion_limit,
        broad.max_references,
        broad.max_text_bytes,
    );
    let (_, replay) = remove_table_data_list_entry_with_report(&source, removal, exact).unwrap();
    assert_eq!(replay.rewrite_work_bytes(), report.rewrite_work_bytes());
    let constrained = DecodeOptions::new(
        source.len(),
        broad.max_fields,
        report.rewrite_work_bytes() - 1,
        broad.recursion_limit,
        broad.max_references,
        broad.max_text_bytes,
    );
    assert!(matches!(
        remove_table_data_list_entry(&source, removal, constrained)
            .unwrap_err()
            .resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
}

#[test]
fn list_type_routes_match_native_and_skip_repeated_payloads() {
    let mut root = list_oracle().encode_to_vec();
    // The dispatch projection must not descend into repeated entry
    // payloads; the full list decoder remains responsible for this
    // malformed child once the candidate is selected.
    b(&mut root, 3, &[0x80]);
    unknown_fields(&mut root, 90);
    let before = root.clone();
    let (root_probe, root_report) =
        decode_table_data_list_type_with_report(&root, options(&root)).unwrap();
    assert_eq!(root, before);
    assert_eq!(
        root_probe.list_type(),
        tst::table_data_list::ListType::Format as i32
    );
    assert!(root_report.fields() > 0);
    assert!(root_report.work_bytes() >= root.len().saturating_mul(2));
    assert!(decode_table_data_list(&root, options(&root)).is_err());

    let mut segment = segment_oracle().encode_to_vec();
    b(&mut segment, 3, &[0x80]);
    unknown_fields(&mut segment, 120);
    let before = segment.clone();
    let (segment_probe, segment_report) =
        decode_table_data_list_segment_type_with_report(&segment, options(&segment)).unwrap();
    assert_eq!(segment, before);
    assert_eq!(
        segment_probe.list_type(),
        tst::table_data_list::ListType::Formula as i32
    );
    assert!(segment_report.fields() > 0);
    assert!(segment_report.work_bytes() >= segment.len().saturating_mul(2));
    assert!(decode_table_data_list_segment(&segment, options(&segment)).is_err());
}

#[test]
fn list_type_routes_reject_missing_scalars_duplicate_knowns_and_noncanonical_wire() {
    let mut missing_root_scalar = Vec::new();
    v(&mut missing_root_scalar, 1, 1);
    assert!(
        decode_table_data_list_type_with_report(
            &missing_root_scalar,
            options(&missing_root_scalar)
        )
        .is_err()
    );

    let mut duplicate_root_type = list_minimal();
    v(&mut duplicate_root_type, 1, 2);
    assert!(
        decode_table_data_list_type_with_report(
            &duplicate_root_type,
            options(&duplicate_root_type)
        )
        .is_err()
    );

    let mut noncanonical_root_type = Vec::new();
    key(&mut noncanonical_root_type, 1, 0);
    noncanonical_root_type.extend_from_slice(&[0x81, 0x00]);
    v(&mut noncanonical_root_type, 2, 2);
    assert!(
        decode_table_data_list_type_with_report(
            &noncanonical_root_type,
            options(&noncanonical_root_type)
        )
        .is_err()
    );

    let mut missing_segment_range = Vec::new();
    v(&mut missing_segment_range, 1, 1);
    assert!(
        decode_table_data_list_segment_type_with_report(
            &missing_segment_range,
            options(&missing_segment_range)
        )
        .is_err()
    );

    let mut duplicate_segment_type = segment_minimal();
    v(&mut duplicate_segment_type, 1, 2);
    assert!(
        decode_table_data_list_segment_type_with_report(
            &duplicate_segment_type,
            options(&duplicate_segment_type)
        )
        .is_err()
    );
}

#[test]
fn list_type_routes_reject_wrong_wire_for_known_repeated_payloads() {
    for field_number in [3, 4] {
        let mut malformed_root = list_minimal();
        v(&mut malformed_root, field_number, 1);
        assert!(
            decode_table_data_list_type_with_report(&malformed_root, options(&malformed_root))
                .is_err(),
            "root repeated field {field_number} accepted a varint wire type"
        );
    }

    let mut malformed_segment = segment_minimal();
    v(&mut malformed_segment, 3, 1);
    assert!(
        decode_table_data_list_segment_type_with_report(
            &malformed_segment,
            options(&malformed_segment)
        )
        .is_err(),
        "segment repeated field 3 accepted a varint wire type"
    );
}

#[test]
fn list_entry_all_fields_match_native_wire_payloads_and_presence() {
    let expected = list_entry_oracle(29, true);
    let source = expected.encode_to_vec();
    let before = source.clone();
    let native = tst::table_data_list::ListEntry::decode_from_slice(source.as_slice()).unwrap();
    let strict = decode_table_data_list_entry(&source, options(&source)).unwrap();

    assert_eq!(source, before);
    assert_eq!(strict_entry_fact(strict), native_entry_fact(&native));
    assert_eq!(strict.key(), native.key);
    assert_eq!(strict.ref_count(), native.refcount);
    assert_eq!(strict.string_value(), native.string.as_deref());
    assert_eq!(
        strict.reference().map(strict_reference_fact),
        native.reference.as_ref().map(native_reference_fact)
    );
    assert_eq!(
        strict.rich_text_payload().map(strict_reference_fact),
        native.rich_text_payload.as_ref().map(native_reference_fact)
    );
    assert_eq!(
        strict.comment_storage().map(strict_reference_fact),
        native.comment_storage.as_ref().map(native_reference_fact)
    );
    assert!(strict.formula().is_some() && native.formula.is_some());
    assert!(strict.format().is_some() && native.format.is_some());
    assert!(strict.custom_format().is_some() && native.custom_format.is_some());
    assert!(strict.import_warning_set().is_some() && native.import_warning_set.is_some());
    assert!(strict.cell_spec().is_some() && native.cell_spec.is_some());

    let sparse = list_entry_oracle(30, false).encode_to_vec();
    let sparse_native =
        tst::table_data_list::ListEntry::decode_from_slice(sparse.as_slice()).unwrap();
    let sparse_strict = decode_table_data_list_entry(&sparse, options(&sparse)).unwrap();
    assert_eq!(
        strict_entry_fact(sparse_strict),
        native_entry_fact(&sparse_native)
    );
    assert_eq!(sparse_strict.string_value(), None);
    assert_eq!(sparse_strict.reference(), None);
    assert_eq!(sparse_strict.formula(), None);
    assert_eq!(sparse_strict.format(), None);
    assert_eq!(sparse_strict.custom_format(), None);
    assert_eq!(sparse_strict.rich_text_payload(), None);
    assert_eq!(sparse_strict.comment_storage(), None);
    assert_eq!(sparse_strict.import_warning_set(), None);
    assert_eq!(sparse_strict.cell_spec(), None);
}

#[test]
fn list_segment_matches_native_range_entry_order_borrowing_and_reports() {
    let expected = segment_oracle();
    let source = expected.encode_to_vec();
    let before = source.clone();
    let native = tst::TableDataListSegment::decode_from_slice(source.as_slice()).unwrap();
    let mut visitor = ListCollector::for_source(&source);
    let (visited, visitor_report) =
        decode_table_data_list_segment_with_visitor(&source, options(&source), &mut visitor)
            .unwrap();
    let (scalar, scalar_report) =
        decode_table_data_list_segment_with_report(&source, options(&source)).unwrap();

    assert_eq!(source, before);
    assert_eq!(visited, scalar);
    assert_eq!(visitor_report, scalar_report);
    assert_eq!(visited.list_type(), native.list_type);
    assert_eq!(visited.key_range_location(), native.key_range.location);
    assert_eq!(visited.key_range_length(), native.key_range.length);
    assert_eq!(
        visitor.entries,
        native
            .entries
            .iter()
            .map(native_entry_fact)
            .collect::<Vec<_>>()
    );
    assert_eq!(visitor.entries[0].key, 41);
    assert_eq!(visitor.entries[1].key, 2);
    let range_bytes = native.key_range.encode_to_vec();
    assert_eq!(visited.key_range(), range_bytes.as_slice());
    assert!(visitor.borrowed_payloads.len() >= 6);
}

#[test]
fn list_reference_snapshot_debug_redacts_native_identifier() {
    let mut source = entry_minimal();
    b(&mut source, 4, &reference(0xfeed_face));
    let entry = decode_table_data_list_entry(&source, options(&source)).unwrap();
    let reference = entry.reference().unwrap();

    assert_eq!(reference.identifier(), 0xfeed_face);
    assert_eq!(
        format!("{reference:?}"),
        "ReferenceSnapshot { identifier: \"<redacted>\", deprecated_type: None, deprecated_is_external: None }"
    );
}

#[test]
fn list_routes_accept_unknown_scalar_bytes_fixed_and_matched_groups_without_mutation() {
    let expected = list_oracle();
    let mut root = expected.encode_to_vec();
    unknown_fields(&mut root, 90);
    let root_before = root.clone();
    let mut root_visitor = ListCollector::for_source(&root);
    let root_native = tst::TableDataList::decode_from_slice(root.as_slice()).unwrap();
    let (root_snapshot, root_report) =
        decode_table_data_list_with_visitor(&root, options(&root), &mut root_visitor).unwrap();
    assert_eq!(root, root_before);
    assert_eq!(root_snapshot.list_type(), root_native.list_type);
    assert_eq!(root_snapshot.next_list_id(), root_native.next_list_id);
    assert_eq!(root_snapshot.is_new_for_bnc(), root_native.is_new_for_bnc);
    assert_eq!(root_visitor.entries.len(), root_native.entries.len());
    assert_eq!(root_visitor.segments.len(), root_native.segments.len());
    assert!(root_report.fields() > 0);

    let mut entry = list_entry_oracle(31, true).encode_to_vec();
    unknown_fields(&mut entry, 120);
    let entry_before = entry.clone();
    let entry_native =
        tst::table_data_list::ListEntry::decode_from_slice(entry.as_slice()).unwrap();
    let entry_strict = decode_table_data_list_entry(&entry, options(&entry)).unwrap();
    assert_eq!(entry, entry_before);
    assert_eq!(
        strict_entry_fact(entry_strict),
        native_entry_fact(&entry_native)
    );

    let mut segment = segment_oracle().encode_to_vec();
    unknown_fields(&mut segment, 150);
    let segment_before = segment.clone();
    let segment_native = tst::TableDataListSegment::decode_from_slice(segment.as_slice()).unwrap();
    let segment_strict = decode_table_data_list_segment(&segment, options(&segment)).unwrap();
    assert_eq!(segment, segment_before);
    assert_eq!(segment_strict.list_type(), segment_native.list_type);
    assert_eq!(
        segment_strict.key_range_location(),
        segment_native.key_range.location
    );
    assert_eq!(
        segment_strict.key_range_length(),
        segment_native.key_range.length
    );
}
