use super::*;
use buffa::Message as _;
use litchi_iwa_protos::tsd;

fn varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = u8::try_from(value & 0x7f).unwrap();
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}

fn key(output: &mut Vec<u8>, number: u32, wire_type: u8) {
    varint(output, (u64::from(number) << 3) | u64::from(wire_type));
}

fn field_varint(output: &mut Vec<u8>, number: u32, value: u64) {
    key(output, number, 0);
    varint(output, value);
}

fn field_bytes(output: &mut Vec<u8>, number: u32, value: &[u8]) {
    key(output, number, 2);
    varint(output, u64::try_from(value.len()).unwrap());
    output.extend_from_slice(value);
}

fn date(bits: u64) -> Vec<u8> {
    let mut output = Vec::new();
    key(&mut output, DATE_SECONDS_FIELD, 1);
    output.extend_from_slice(&bits.to_le_bytes());
    output
}

fn reference(
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, REFERENCE_IDENTIFIER_FIELD, identifier);
    if let Some(value) = deprecated_type {
        field_varint(
            &mut output,
            REFERENCE_DEPRECATED_TYPE_FIELD,
            u64::from_ne_bytes(i64::from(value).to_ne_bytes()),
        );
    }
    if let Some(value) = deprecated_is_external {
        field_varint(
            &mut output,
            REFERENCE_DEPRECATED_EXTERNAL_FIELD,
            u64::from(value),
        );
    }
    output
}

fn uuid(lower: u64, upper: u64) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, UUID_LOWER_FIELD, lower);
    field_varint(&mut output, UUID_UPPER_FIELD, upper);
    output
}

fn fixture() -> Vec<u8> {
    let mut output = Vec::new();
    field_bytes(&mut output, TEXT_FIELD, b"comment");
    field_bytes(
        &mut output,
        CREATION_DATE_FIELD,
        &date(0x8000_0000_0000_0000),
    );
    field_bytes(
        &mut output,
        AUTHOR_FIELD,
        &reference(11, Some(-7), Some(true)),
    );
    field_bytes(&mut output, REPLIES_FIELD, &reference(7, None, None));
    field_bytes(
        &mut output,
        REPLIES_FIELD,
        &reference(8, Some(4), Some(false)),
    );
    field_bytes(
        &mut output,
        STORAGE_UUID_FIELD,
        &uuid(0x0102_0304_0506_0708, 0x1112_1314_1516_1718),
    );
    output
}

fn direct_leaf_fixture() -> Vec<u8> {
    let write = CommentStorageLeafWrite::new(
        "comment",
        DateSnapshot::from_bits(0x8000_0000_0000_0000),
        11,
        UuidSnapshot::from_parts(0x0102_0304_0506_0708, 0x1112_1314_1516_1718),
    );
    let mut output = Vec::new();
    emit_comment_storage_leaf(&mut output, write).unwrap();
    output
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        128,
        source.len().saturating_mul(32).max(1),
        8,
        32,
        4096,
    )
}

#[derive(Default)]
struct Replies {
    identifiers: Vec<u64>,
    raw: Vec<Vec<u8>>,
}

impl CommentStorageVisitor for Replies {
    fn visit_reply(&mut self, reply: ReferenceRecord<'_>) -> Result<(), DecodeError> {
        self.identifiers.push(reply.identifier());
        self.raw.push(reply.raw().to_vec());
        Ok(())
    }
}

#[test]
fn borrowed_projection_streams_replies_and_preserves_scalar_bits() {
    let source = fixture();
    let before = source.clone();
    let mut replies = Replies::default();
    let (snapshot, report) =
        decode_comment_storage_archive_with_visitor(&source, options(&source), &mut replies)
            .unwrap();

    assert_eq!(source, before);
    assert_eq!(snapshot.text(), Some("comment"));
    assert_eq!(
        snapshot.creation_date().map(DateSnapshot::seconds_bits),
        Some(0x8000_0000_0000_0000)
    );
    assert_eq!(
        snapshot.author().map(ReferenceSnapshot::identifier),
        Some(11)
    );
    assert_eq!(
        snapshot
            .author()
            .and_then(ReferenceSnapshot::deprecated_type),
        Some(-7)
    );
    assert_eq!(
        snapshot
            .author()
            .and_then(ReferenceSnapshot::deprecated_is_external),
        Some(true)
    );
    assert_eq!(
        snapshot
            .storage_uuid()
            .map(|uuid| (uuid.lower(), uuid.upper())),
        Some((0x0102_0304_0506_0708, 0x1112_1314_1516_1718))
    );
    assert_eq!(replies.identifiers, [7, 8]);
    assert_eq!(replies.raw.len(), 2);
    assert_eq!(report.references(), 3);
    assert_eq!(report.replies(), 2);
    assert_eq!(report.reply_references(), 2);
    assert_eq!(report.text_bytes(), 7);
    assert!(report.fields() >= 13);
    assert!(report.work_bytes() >= source.len() * 2);
    assert_eq!(replies.raw[0].as_slice(), &[8, 7]);
}

#[test]
fn standalone_reference_charges_one_budget_unit_without_root_double_charge() {
    let source = reference(17, None, None);
    let rejected = decode_reference(
        &source,
        DecodeOptions::new(source.len(), 128, usize::MAX, 8, 0, 4096),
    )
    .unwrap_err();
    assert_eq!(
        rejected.resource_limit(),
        Some(DecodeLimit::References {
            observed: 1,
            maximum: 0,
        })
    );

    let accepted = decode_reference(
        &source,
        DecodeOptions::new(source.len(), 128, usize::MAX, 8, 1, 4096),
    )
    .unwrap();
    assert_eq!(accepted.identifier(), 17);

    let archive = fixture();
    let (_, report) =
        decode_comment_storage_archive_with_report(&archive, options(&archive)).unwrap();
    assert_eq!(report.references(), 3);
}

#[test]
fn accepts_unknown_fields_and_well_formed_groups_without_retaining_them() {
    let mut source = fixture();
    let mut unknown = Vec::new();
    field_varint(&mut unknown, 99, 123);
    key(&mut unknown, 100, 3);
    field_varint(&mut unknown, 101, 8);
    key(&mut unknown, 100, 4);
    source.splice(0..0, unknown);
    assert!(decode_comment_storage_archive(&source, options(&source)).is_ok());
}

#[test]
fn source_text_and_reply_payloads_borrow_input() {
    let source = fixture();
    struct PointerVisitor {
        reply_pointer: Option<*const u8>,
    }
    impl CommentStorageVisitor for PointerVisitor {
        fn visit_reply(&mut self, reply: ReferenceRecord<'_>) -> Result<(), DecodeError> {
            self.reply_pointer = Some(reply.raw().as_ptr());
            Ok(())
        }
    }
    let mut visitor = PointerVisitor {
        reply_pointer: None,
    };
    let (snapshot, _) =
        decode_comment_storage_archive_with_visitor(&source, options(&source), &mut visitor)
            .unwrap();
    let text = snapshot.text().unwrap();
    assert!(source.as_ptr_range().contains(&text.as_ptr()));
    assert!(
        source
            .as_ptr_range()
            .contains(&visitor.reply_pointer.unwrap())
    );
}

#[test]
fn callback_error_is_returned_after_prior_replies() {
    struct Failing {
        seen: Vec<u64>,
    }
    impl CommentStorageVisitor for Failing {
        fn visit_reply(&mut self, reply: ReferenceRecord<'_>) -> Result<(), DecodeError> {
            self.seen.push(reply.identifier());
            if self.seen.len() == 2 {
                return Err(DecodeError::invalid());
            }
            Ok(())
        }
    }
    let source = fixture();
    let mut visitor = Failing { seen: Vec::new() };
    assert!(
        decode_comment_storage_archive_with_visitor(&source, options(&source), &mut visitor)
            .is_err()
    );
    assert_eq!(visitor.seen, [7, 8]);
}

#[test]
fn canonical_wire_and_schema_failures_are_rejected() {
    let source = fixture();
    let mut duplicate = source.clone();
    field_bytes(&mut duplicate, TEXT_FIELD, b"again");
    assert_eq!(
        decode_comment_storage_archive(&duplicate, options(&duplicate))
            .unwrap_err()
            .duplicate_singular_field(),
        Some("TSD.CommentStorageArchive.text")
    );

    let mut invalid_utf8 = Vec::new();
    field_bytes(&mut invalid_utf8, TEXT_FIELD, &[0xff]);
    assert_eq!(
        decode_comment_storage_archive(&invalid_utf8, options(&invalid_utf8))
            .unwrap_err()
            .invalid_utf8_field(),
        Some("TSD.CommentStorageArchive.text")
    );

    let mut missing_date = Vec::new();
    field_bytes(&mut missing_date, CREATION_DATE_FIELD, &[]);
    assert_eq!(
        decode_comment_storage_archive(&missing_date, options(&missing_date))
            .unwrap_err()
            .missing_required_field(),
        Some("TSP.Date.seconds")
    );

    let mut missing_reference = Vec::new();
    field_bytes(&mut missing_reference, AUTHOR_FIELD, &[]);
    assert_eq!(
        decode_comment_storage_archive(&missing_reference, options(&missing_reference))
            .unwrap_err()
            .missing_required_field(),
        Some("TSP.Reference.identifier")
    );

    let mut bad_bool = Vec::new();
    field_bytes(&mut bad_bool, AUTHOR_FIELD, &reference(1, None, Some(true)));
    let last = bad_bool.len() - 1;
    bad_bool[last] = 2;
    assert!(decode_comment_storage_archive(&bad_bool, options(&bad_bool)).is_err());

    let noncanonical_key = [0x88, 0x80, 0x00, 0x01];
    assert!(decode_comment_storage_archive(&noncanonical_key, options(&noncanonical_key)).is_err());
    let noncanonical_value = [0x08, 0x81, 0x00];
    assert!(
        decode_comment_storage_archive(&noncanonical_value, options(&noncanonical_value)).is_err()
    );
    let noncanonical_known_length = [0x0a, 0x81, 0x00, b'a'];
    assert_eq!(
        decode_comment_storage_archive(
            &noncanonical_known_length,
            options(&noncanonical_known_length),
        )
        .unwrap_err()
        .noncanonical_reason(),
        Some("TSD.CommentStorageArchive.text")
    );
    let truncated = [0x0a, 0x04, b'a'];
    assert!(decode_comment_storage_archive(&truncated, options(&truncated)).is_err());
}

#[test]
fn malformed_groups_and_wrong_wire_types_are_rejected() {
    let wrong_text_wire = [0x08, 0x01];
    assert!(decode_comment_storage_archive(&wrong_text_wire, options(&wrong_text_wire)).is_err());
    let known_group = [0x0b, 0x0c];
    assert!(decode_comment_storage_archive(&known_group, options(&known_group)).is_err());
    let unclosed_group = [0x1b, 0x08, 0x01];
    assert!(decode_comment_storage_archive(&unclosed_group, options(&unclosed_group)).is_err());
    let mismatched_group = [0x1b, 0x24];
    assert!(decode_comment_storage_archive(&mismatched_group, options(&mismatched_group)).is_err());
}

#[test]
fn exact_resource_limits_are_enforced() {
    let source = fixture();
    let (_, report) =
        decode_comment_storage_archive_with_report(&source, options(&source)).unwrap();
    let bytes = decode_comment_storage_archive(
        &source,
        DecodeOptions::new(source.len() - 1, 128, usize::MAX, 8, 32, 4096),
    )
    .unwrap_err();
    assert_eq!(
        bytes.resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1
        })
    );
    let fields = decode_comment_storage_archive(
        &source,
        DecodeOptions::new(source.len(), report.fields() - 1, usize::MAX, 8, 32, 4096),
    )
    .unwrap_err();
    assert!(matches!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    let work = decode_comment_storage_archive(
        &source,
        DecodeOptions::new(source.len(), 128, report.work_bytes() - 1, 8, 32, 4096),
    )
    .unwrap_err();
    assert!(matches!(
        work.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    let text = decode_comment_storage_archive(
        &source,
        DecodeOptions::new(
            source.len(),
            128,
            usize::MAX,
            8,
            32,
            report.text_bytes() - 1,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        text.resource_limit(),
        Some(DecodeLimit::Text { .. })
    ));
    let references = decode_comment_storage_archive(
        &source,
        DecodeOptions::new(
            source.len(),
            128,
            usize::MAX,
            8,
            report.references() - 1,
            4096,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        references.resource_limit(),
        Some(DecodeLimit::References { .. })
    ));
    let depth = decode_comment_storage_archive(
        &source,
        DecodeOptions::new(source.len(), 128, usize::MAX, 1, 32, 4096),
    )
    .unwrap_err();
    assert!(matches!(
        depth.resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));
}

fn reply_ids(source: &[u8]) -> Vec<u64> {
    let mut replies = Replies::default();
    decode_comment_storage_archive_with_visitor(source, options(source), &mut replies).unwrap();
    replies.identifiers
}

fn execute_reply_rewrite(
    source: &[u8],
    rewrite: CommentStorageReplyRewrite,
) -> (Vec<u8>, RewriteExecutionRequirements, RewriteReport) {
    let prepared = prepare_comment_storage_reply_rewrite(source, rewrite, options(source)).unwrap();
    let prepare_report = prepared.prepare_report();
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).unwrap();
    let report = output.report();
    assert_eq!(report.source(), prepare_report);
    assert_eq!(report.input_bytes(), requirements.input_bytes);
    assert_eq!(report.output_bytes(), requirements.output_bytes);
    assert_eq!(report.fields(), requirements.fields);
    assert_eq!(report.work_bytes(), requirements.work_bytes);
    assert_eq!(report.max_depth(), requirements.max_depth);
    assert_eq!(report.references(), requirements.references);
    assert_eq!(report.replies(), requirements.replies);
    assert_eq!(report.reference_bytes(), requirements.reference_bytes);
    assert_eq!(report.allocations(), requirements.allocations);
    assert_eq!(report.scratch_bytes(), requirements.scratch_bytes);
    assert_eq!(report.retained_bytes(), requirements.retained_bytes);
    let bytes = output.into_bytes();
    (bytes, requirements, report)
}

#[test]
fn prepared_reply_rewrite_appends_in_source_order_and_replays_report() {
    let source = fixture();
    let (output, requirements, _report) =
        execute_reply_rewrite(&source, CommentStorageReplyRewrite::append(19));
    assert_eq!(reply_ids(&output), [7, 8, 19]);
    assert_eq!(output.len(), requirements.output_bytes);
    assert_eq!(
        decode_comment_storage_archive(&output, options(&output))
            .unwrap()
            .text(),
        Some("comment")
    );
}

#[test]
fn prepared_reply_rewrite_replace_and_remove_use_checked_ordinals() {
    let source = fixture();
    let (replaced, _, _) =
        execute_reply_rewrite(&source, CommentStorageReplyRewrite::replace(1, 8, 17));
    assert_eq!(reply_ids(&replaced), [7, 17]);
    let (restored, _, _) =
        execute_reply_rewrite(&replaced, CommentStorageReplyRewrite::replace(1, 17, 8));
    assert_eq!(restored, source);

    let (removed, _, _) = execute_reply_rewrite(&source, CommentStorageReplyRewrite::remove(0, 7));
    assert_eq!(reply_ids(&removed), [8]);

    let stale_ordinal = prepare_comment_storage_reply_rewrite(
        &source,
        CommentStorageReplyRewrite::replace(2, 8, 17),
        options(&source),
    )
    .unwrap_err();
    assert!(stale_ordinal.resource_limit().is_none());
    let stale_identifier = prepare_comment_storage_reply_rewrite(
        &source,
        CommentStorageReplyRewrite::remove(1, 7),
        options(&source),
    )
    .unwrap_err();
    assert!(stale_identifier.resource_limit().is_none());
}

#[test]
fn prepared_reply_rewrite_rejects_duplicate_identities_and_preserves_noop_bytes() {
    let source = fixture();
    assert!(
        prepare_comment_storage_reply_rewrite(
            &source,
            CommentStorageReplyRewrite::append(7),
            options(&source),
        )
        .is_err()
    );
    assert!(
        prepare_comment_storage_reply_rewrite(
            &source,
            CommentStorageReplyRewrite::replace(0, 7, 8),
            options(&source),
        )
        .is_err()
    );
    let (noop, _, _) = execute_reply_rewrite(&source, CommentStorageReplyRewrite::replace(0, 7, 7));
    assert_eq!(noop, source);

    let mut duplicate_source = Vec::new();
    field_bytes(
        &mut duplicate_source,
        REPLIES_FIELD,
        &reference(7, None, None),
    );
    field_bytes(
        &mut duplicate_source,
        REPLIES_FIELD,
        &reference(7, None, None),
    );
    assert!(
        prepare_comment_storage_reply_rewrite(
            &duplicate_source,
            CommentStorageReplyRewrite::remove(0, 7),
            options(&duplicate_source),
        )
        .is_err()
    );
}

#[test]
fn append_remove_is_exact_and_remove_only_reply_reports_actual_depth() {
    let source = fixture();
    let (appended, _, _) = execute_reply_rewrite(&source, CommentStorageReplyRewrite::append(19));
    let (restored, _, _) =
        execute_reply_rewrite(&appended, CommentStorageReplyRewrite::remove(2, 19));
    assert_eq!(restored, source);

    let mut only_reply = Vec::new();
    field_bytes(&mut only_reply, TEXT_FIELD, b"root");
    field_bytes(&mut only_reply, REPLIES_FIELD, &reference(31, None, None));
    let prepared = prepare_comment_storage_reply_rewrite(
        &only_reply,
        CommentStorageReplyRewrite::remove(0, 31),
        options(&only_reply),
    )
    .unwrap();
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.report().result().max_depth(), 1);
    assert!(reply_ids(output.bytes()).is_empty());
}

#[test]
fn reply_ordinals_are_independent_of_duplicate_text() {
    let mut source = Vec::new();
    field_bytes(&mut source, TEXT_FIELD, b"same");
    field_bytes(&mut source, REPLIES_FIELD, &reference(31, None, None));
    field_bytes(&mut source, REPLIES_FIELD, &reference(32, None, None));
    field_bytes(&mut source, REPLIES_FIELD, &reference(33, None, None));
    let (output, _, _) =
        execute_reply_rewrite(&source, CommentStorageReplyRewrite::replace(1, 32, 99));
    assert_eq!(reply_ids(&output), [31, 99, 33]);
}

#[test]
fn zero_and_malformed_selected_reply_identifiers_fail_before_execution() {
    let source = fixture();
    for rewrite in [
        CommentStorageReplyRewrite::append(0),
        CommentStorageReplyRewrite::replace(0, 0, 7),
        CommentStorageReplyRewrite::replace(0, 7, 0),
        CommentStorageReplyRewrite::remove(0, 0),
    ] {
        assert!(prepare_comment_storage_reply_rewrite(&source, rewrite, options(&source)).is_err());
    }

    let mut missing_identifier = Vec::new();
    field_bytes(&mut missing_identifier, REPLIES_FIELD, &[]);
    assert_eq!(
        prepare_comment_storage_reply_rewrite(
            &missing_identifier,
            CommentStorageReplyRewrite::remove(0, 1),
            options(&missing_identifier),
        )
        .unwrap_err()
        .missing_required_field(),
        Some("TSP.Reference.identifier")
    );

    let mut duplicate_identifier = reference(7, None, None);
    field_varint(&mut duplicate_identifier, REFERENCE_IDENTIFIER_FIELD, 8);
    let mut duplicate_root = Vec::new();
    field_bytes(&mut duplicate_root, REPLIES_FIELD, &duplicate_identifier);
    assert_eq!(
        prepare_comment_storage_reply_rewrite(
            &duplicate_root,
            CommentStorageReplyRewrite::remove(0, 7),
            options(&duplicate_root),
        )
        .unwrap_err()
        .duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );

    let mut wrong_wire_reference = Vec::new();
    key(&mut wrong_wire_reference, REFERENCE_IDENTIFIER_FIELD, 1);
    wrong_wire_reference.extend_from_slice(&7u64.to_le_bytes());
    let mut wrong_wire_root = Vec::new();
    field_bytes(&mut wrong_wire_root, REPLIES_FIELD, &wrong_wire_reference);
    assert!(
        prepare_comment_storage_reply_rewrite(
            &wrong_wire_root,
            CommentStorageReplyRewrite::remove(0, 7),
            options(&wrong_wire_root),
        )
        .is_err()
    );
}

#[test]
fn unknown_overlong_scalars_and_balanced_groups_remain_byte_exact() {
    let mut prefix = Vec::new();
    prefix.extend_from_slice(&[0x98, 0x86, 0x00, 0x01]);
    key(&mut prefix, 99, 0);
    prefix.extend_from_slice(&[0xfb, 0x00]);
    key(&mut prefix, 105, 2);
    prefix.extend_from_slice(&[0x81, 0x00, 0x5a]);
    key(&mut prefix, 100, 3);
    field_varint(&mut prefix, 101, 8);
    key(&mut prefix, 100, 4);

    let mut suffix = Vec::new();
    key(&mut suffix, 102, 0);
    suffix.extend_from_slice(&[0x81, 0x00]);
    key(&mut suffix, 103, 3);
    field_varint(&mut suffix, 104, 1);
    key(&mut suffix, 103, 4);

    let mut source = prefix.clone();
    source.extend_from_slice(&fixture());
    source.extend_from_slice(&suffix);
    let (output, _, _) =
        execute_reply_rewrite(&source, CommentStorageReplyRewrite::replace(1, 8, 17));
    assert!(output.starts_with(&prefix));
    assert!(output.ends_with(&suffix));
    assert_eq!(
        scan_comment_storage_raw(&output, options(&output), None)
            .unwrap()
            .reply_ids,
        [7, 17]
    );
    assert_eq!(&output[..prefix.len()], prefix.as_slice());
    assert_eq!(&output[output.len() - suffix.len()..], suffix.as_slice());
    assert!(decode_comment_storage_archive(&output, options(&output)).is_ok());
}

#[test]
fn append_candidate_depth_is_rejected_during_prepare() {
    let source = [0xa0, 0x06, 0x01];
    let limited = DecodeOptions::new(source.len(), 32, 128, 1, 8, 64);
    let error = prepare_comment_storage_reply_rewrite(
        &source,
        CommentStorageReplyRewrite::append(1),
        limited,
    )
    .unwrap_err();
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );
}

#[test]
fn prepared_raw_ingress_enforces_the_buffa_hard_message_ceiling() {
    let source = [0xa0, 0x06, 0x01];
    let hard = usize::try_from(buffa::MAX_MESSAGE_BYTES).unwrap();
    let above = hard.checked_add(1).unwrap();
    let error = prepare_comment_storage_reply_rewrite(
        &source,
        CommentStorageReplyRewrite::append(1),
        DecodeOptions::new(above, 32, 128, 2, 8, 64),
    )
    .unwrap_err();
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: above,
            maximum: hard,
        })
    );
}

#[test]
fn deeply_nested_unknown_groups_hit_the_typed_nesting_limit() {
    let mut source = Vec::new();
    for number in 100..=106 {
        key(&mut source, number, 3);
    }
    for number in (100..=106).rev() {
        key(&mut source, number, 4);
    }
    let limited = DecodeOptions::new(source.len(), 128, source.len() * 32, 4, 32, 4096);
    let error = prepare_comment_storage_reply_rewrite(
        &source,
        CommentStorageReplyRewrite::append(1),
        limited,
    )
    .unwrap_err();
    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed,
            maximum
        }) if observed > maximum
    ));
}

#[test]
fn every_prepared_execution_axis_accepts_exact_and_rejects_one_below() {
    let source = fixture();
    let rewrite = CommentStorageReplyRewrite::append(55);
    let prepared =
        prepare_comment_storage_reply_rewrite(&source, rewrite, options(&source)).unwrap();
    let requirements = prepared.execution_requirements();
    let output = prepared.execute(requirements.exact()).unwrap();
    assert_eq!(output.report().output_bytes(), requirements.output_bytes);

    let below = |limits: RewriteExecutionLimits| {
        prepare_comment_storage_reply_rewrite(&source, rewrite, options(&source))
            .unwrap()
            .execute(limits)
            .unwrap_err()
    };
    let assert_axis = |error: DecodeError, expected: DecodeLimit| {
        assert_eq!(error.resource_limit(), Some(expected));
    };
    assert_axis(
        below(
            requirements
                .exact()
                .with_input_bytes(requirements.input_bytes - 1),
        ),
        DecodeLimit::Bytes {
            observed: requirements.input_bytes,
            maximum: requirements.input_bytes - 1,
        },
    );
    assert_axis(
        below(
            requirements
                .exact()
                .with_output_bytes(requirements.output_bytes - 1),
        ),
        DecodeLimit::OutputBytes {
            observed: requirements.output_bytes,
            maximum: requirements.output_bytes - 1,
        },
    );
    assert_axis(
        below(requirements.exact().with_fields(requirements.fields - 1)),
        DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: requirements.fields - 1,
        },
    );
    assert_axis(
        below(
            requirements
                .exact()
                .with_work_bytes(requirements.work_bytes - 1),
        ),
        DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: requirements.work_bytes - 1,
        },
    );
    assert_axis(
        below(
            requirements
                .exact()
                .with_max_depth(requirements.max_depth - 1),
        ),
        DecodeLimit::Nesting {
            observed: requirements.max_depth,
            maximum: requirements.max_depth - 1,
        },
    );
    assert_axis(
        below(
            requirements
                .exact()
                .with_references(requirements.references - 1),
        ),
        DecodeLimit::References {
            observed: requirements.references,
            maximum: requirements.references - 1,
        },
    );
    assert_axis(
        below(requirements.exact().with_replies(requirements.replies - 1)),
        DecodeLimit::Replies {
            observed: requirements.replies,
            maximum: requirements.replies - 1,
        },
    );
    assert_axis(
        below(
            requirements
                .exact()
                .with_reference_bytes(requirements.reference_bytes - 1),
        ),
        DecodeLimit::ReferenceBytes {
            observed: requirements.reference_bytes,
            maximum: requirements.reference_bytes - 1,
        },
    );
    assert_axis(
        below(
            requirements
                .exact()
                .with_allocations(requirements.allocations - 1),
        ),
        DecodeLimit::Allocations {
            observed: requirements.allocations,
            maximum: requirements.allocations - 1,
        },
    );
    assert_axis(
        below(
            requirements
                .exact()
                .with_scratch_bytes(requirements.scratch_bytes - 1),
        ),
        DecodeLimit::Scratch {
            observed: requirements.scratch_bytes,
            maximum: requirements.scratch_bytes - 1,
        },
    );
    assert_axis(
        below(
            requirements
                .exact()
                .with_retained_bytes(requirements.retained_bytes - 1),
        ),
        DecodeLimit::Retained {
            observed: requirements.retained_bytes,
            maximum: requirements.retained_bytes - 1,
        },
    );
}

#[cfg(test)]
mod leaf_tests;
