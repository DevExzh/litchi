use super::*;

#[test]
fn canonical_direct_leaf_is_strict_and_replays_exact_requirements() {
    let write = CommentStorageLeafWrite::new(
        "new reply",
        DateSnapshot::from_bits(0x3ff0_0000_0000_0000),
        73,
        UuidSnapshot::from_parts(901, 902),
    );
    let options = DecodeOptions::new(4096, 64, 32_768, 8, 8, 4096);
    let prepared = prepare_comment_storage_leaf_write(write, options).unwrap();
    let prepare_report = prepared.prepare_report();
    assert_eq!(prepare_report.fields(), 8);
    assert_eq!(prepare_report.references(), 1);
    assert_eq!(prepare_report.replies(), 0);
    assert_eq!(prepare_report.text_bytes(), write.text().len());
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).unwrap();
    let report = output.report();
    assert_eq!(report.result(), prepare_report);
    assert_eq!(report.output_bytes(), requirements.output_bytes);
    assert_eq!(report.fields(), requirements.fields);
    assert_eq!(report.work_bytes(), requirements.work_bytes);
    assert!(report.changed());
    let snapshot = decode_comment_storage_archive(output.bytes(), options).unwrap();
    assert_eq!(snapshot.text(), Some("new reply"));
    assert_eq!(
        snapshot.creation_date().map(DateSnapshot::seconds_bits),
        Some(write.creation_date_seconds_bits())
    );
    assert_eq!(
        snapshot.author().map(ReferenceSnapshot::identifier),
        Some(write.author_identifier())
    );
    assert_eq!(snapshot.storage_uuid(), Some(write.storage_uuid()));
    assert!(
        decode_comment_storage_archive(output.bytes(), options)
            .unwrap()
            .author()
            .is_some_and(|author| {
                author.deprecated_type().is_none() && author.deprecated_is_external().is_none()
            })
    );
}

#[test]
fn canonical_leaf_matches_native_with_and_without_author() {
    let date = DateSnapshot::from_bits(0x3ff0_0000_0000_0000);
    let uuid = UuidSnapshot::from_parts(901, 902);
    let options = DecodeOptions::new(4096, 64, 32_768, 8, 8, 4096);
    let writes = [
        CommentStorageLeafWrite::new("with author", date, 73, uuid),
        CommentStorageLeafWrite::without_author("without author", date, uuid),
    ];
    for write in writes {
        let output = canonical_comment_storage_leaf(write, options).unwrap();
        let native = tsd::CommentStorageArchive::decode_from_slice(output.bytes()).unwrap();
        assert_eq!(native.text.as_deref(), Some(write.text()));
        assert_eq!(
            native.creation_date.as_ref().map(|value| value.seconds),
            Some(date.seconds())
        );
        assert_eq!(
            native.author.as_ref().map(|value| value.identifier),
            write.has_author().then_some(write.author_identifier())
        );
        assert!(native.replies.is_empty());
        assert_eq!(
            native
                .storage_uuid
                .as_ref()
                .map(|value| (value.lower, value.upper)),
            Some((uuid.lower(), uuid.upper()))
        );
        let snapshot = decode_comment_storage_archive(output.bytes(), options).unwrap();
        assert_eq!(
            snapshot.author().map(ReferenceSnapshot::identifier),
            write.has_author().then_some(write.author_identifier())
        );
    }
}

#[test]
fn authorless_leaf_reports_inclusive_reference_and_field_budgets() {
    let write = CommentStorageLeafWrite::without_author(
        "without author",
        DateSnapshot::from_bits(1),
        UuidSnapshot::from_parts(1, 2),
    );
    let options = DecodeOptions::new(4096, 64, 32_768, 8, 8, 4096);
    let prepared = prepare_comment_storage_leaf_write(write, options).unwrap();
    let report = prepared.prepare_report();
    assert_eq!(report.references(), 0);
    assert_eq!(report.reference_bytes(), 0);
    assert_eq!(report.fields(), 6);
    let requirements = prepared.execution_requirements();
    assert_eq!(requirements.references, 0);
    assert_eq!(requirements.fields, report.fields());
    let output = prepared.execute(requirements.exact()).unwrap();
    assert!(
        decode_comment_storage_archive(output.bytes(), options)
            .unwrap()
            .author()
            .is_none()
    );

    let below_references = DecodeOptions::new(
        options.max_message_bytes,
        options.max_fields,
        options.max_work_bytes,
        options.recursion_limit,
        0,
        options.max_text_bytes,
    );
    prepare_comment_storage_leaf_write(write, below_references).unwrap();
    let below_fields = DecodeOptions::new(
        options.max_message_bytes,
        report.fields() - 1,
        options.max_work_bytes,
        options.recursion_limit,
        options.max_references,
        options.max_text_bytes,
    );
    let error = prepare_comment_storage_leaf_write(write, below_fields).unwrap_err();
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: report.fields(),
            maximum: report.fields() - 1,
        })
    );
}

#[test]
fn canonical_direct_leaf_rejects_zero_author_uuid_and_tight_limits() {
    let options = DecodeOptions::new(4096, 64, 32_768, 8, 8, 4096);
    let zero_author = CommentStorageLeafWrite::new(
        "reply",
        DateSnapshot::from_bits(1),
        0,
        UuidSnapshot::from_parts(1, 2),
    );
    assert!(prepare_comment_storage_leaf_write(zero_author, options).is_err());
    let zero_uuid = CommentStorageLeafWrite::new(
        "reply",
        DateSnapshot::from_bits(1),
        1,
        UuidSnapshot::from_parts(0, 0),
    );
    assert!(prepare_comment_storage_leaf_write(zero_uuid, options).is_err());

    let write = CommentStorageLeafWrite::new(
        "reply",
        DateSnapshot::from_bits(1),
        1,
        UuidSnapshot::from_parts(1, 2),
    );
    let prepared = prepare_comment_storage_leaf_write(write, options).unwrap();
    let requirements = prepared.execution_requirements();
    let below_fields = DecodeOptions::new(
        options.max_message_bytes,
        requirements.fields - 1,
        options.max_work_bytes,
        options.recursion_limit,
        options.max_references,
        options.max_text_bytes,
    );
    let fields = prepare_comment_storage_leaf_write(write, below_fields).unwrap_err();
    assert_eq!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: requirements.fields - 1,
        })
    );
    let below_work = DecodeOptions::new(
        options.max_message_bytes,
        options.max_fields,
        requirements.work_bytes - 1,
        options.recursion_limit,
        options.max_references,
        options.max_text_bytes,
    );
    let work = prepare_comment_storage_leaf_write(write, below_work).unwrap_err();
    assert!(matches!(
        work.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    let output = prepared
        .execute(
            requirements
                .exact()
                .with_output_bytes(requirements.output_bytes - 1),
        )
        .unwrap_err();
    assert_eq!(
        output.resource_limit(),
        Some(DecodeLimit::OutputBytes {
            observed: requirements.output_bytes,
            maximum: requirements.output_bytes - 1,
        })
    );
}

#[test]
fn direct_leaf_text_rewrite_is_noop_checked_and_raw_preserving() {
    let source = direct_leaf_fixture();
    let options = DecodeOptions::new(4096, 128, 32_768, 8, 8, 4096);
    let noop = rewrite_comment_storage_leaf_text(
        &source,
        CommentStorageLeafTextRewrite::new("comment", "comment"),
        options,
    )
    .unwrap();
    assert_eq!(noop.bytes(), source.as_slice());
    assert!(!noop.report().changed());

    let prepared = prepare_comment_storage_leaf_text_rewrite(
        &source,
        CommentStorageLeafTextRewrite::new("comment", "replacement"),
        options,
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.report().source(), prepared.prepare_report());
    assert!(output.report().changed());
    assert_eq!(
        decode_comment_storage_archive(output.bytes(), options)
            .unwrap()
            .text(),
        Some("replacement")
    );

    let stale = prepare_comment_storage_leaf_text_rewrite(
        &source,
        CommentStorageLeafTextRewrite::new("stale", "replacement"),
        options,
    )
    .unwrap_err();
    assert!(stale.resource_limit().is_none());
    let fingerprint = comment_storage_source_fingerprint(&source);
    let fingerprint_output = rewrite_comment_storage_leaf_text(
        &source,
        CommentStorageLeafTextRewrite::with_fingerprint(fingerprint, "replacement"),
        options,
    )
    .unwrap();
    assert_eq!(fingerprint_output.bytes(), output.bytes());
}

#[test]
fn direct_leaf_text_rewrite_preserves_unknown_overlong_and_group_bytes() {
    let mut prefix = vec![0x98, 0x86, 0x00, 0x01];
    key(&mut prefix, 99, 3);
    field_varint(&mut prefix, 100, 8);
    key(&mut prefix, 99, 4);
    let mut source = prefix.clone();
    source.extend_from_slice(&direct_leaf_fixture());
    let mut suffix = vec![0xa0, 0x06, 0x81, 0x00];
    source.append(&mut suffix);
    let options = DecodeOptions::new(4096, 128, 32_768, 8, 8, 4096);
    let prepared = prepare_comment_storage_leaf_text_rewrite(
        &source,
        CommentStorageLeafTextRewrite::new("comment", "changed"),
        options,
    )
    .unwrap();
    let output = prepared
        .execute(prepared.execution_requirements().exact())
        .unwrap();
    assert!(output.bytes().starts_with(&prefix));
    assert!(output.bytes().ends_with(&[0xa0, 0x06, 0x81, 0x00]));
    assert_eq!(
        decode_comment_storage_archive(output.bytes(), options)
            .unwrap()
            .text(),
        Some("changed")
    );
}

#[test]
fn direct_leaf_text_rewrite_rejects_reply_bearing_or_deprecated_author() {
    let source = fixture();
    let options = DecodeOptions::new(4096, 128, 32_768, 8, 8, 4096);
    assert!(
        prepare_comment_storage_leaf_text_rewrite(
            &source,
            CommentStorageLeafTextRewrite::new("comment", "changed"),
            options,
        )
        .is_err()
    );
}
