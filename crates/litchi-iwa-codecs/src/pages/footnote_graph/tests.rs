use super::*;
use buffa::Message as _;
use litchi_iwa_protos::{tsp, tswp};

fn identifier(value: u64) -> NonZeroU64 {
    NonZeroU64::new(value).expect("nonzero test identifier")
}

fn options() -> DecodeOptions {
    DecodeOptions::new(16 * 1024, 16 * 1024, 512, 1_000_000, 8, 64)
}

fn reference(value: NonZeroU64) -> tsp::Reference {
    tsp::Reference {
        identifier: value.get(),
        ..Default::default()
    }
}

fn object_attribute_table(object: Option<NonZeroU64>) -> tswp::ObjectAttributeTable {
    tswp::ObjectAttributeTable {
        entries: vec![tswp::object_attribute_table::ObjectAttribute {
            character_index: 0,
            object: object.map(reference),
        }],
    }
}

fn para_data_table() -> tswp::ParaDataAttributeTable {
    tswp::ParaDataAttributeTable {
        entries: vec![tswp::para_data_attribute_table::ParaDataAttribute {
            character_index: 0,
            first: 0,
            second: 0,
        }],
    }
}

fn language_table(language: &str) -> tswp::StringAttributeTable {
    tswp::StringAttributeTable {
        entries: vec![tswp::string_attribute_table::StringAttribute {
            character_index: 0,
            object: Some(language.to_owned()),
        }],
    }
}

fn styled_write<'text>(text: &'text str) -> FootnoteGraphWrite<'text> {
    FootnoteGraphWrite::new(identifier(100), identifier(101), identifier(102), 12, text)
        .with_custom_mark(Some("custom"))
        .with_storage_template(
            Some(identifier(103)),
            Some(identifier(104)),
            Some(identifier(105)),
            Some("en-US"),
        )
}

#[test]
fn canonical_styled_graph_matches_native_storage_template() {
    let write = styled_write("hello — 北区");
    let (payloads, report) =
        encode_footnote_graph_with_report(write, options()).expect("canonical footnote graph");
    let storage =
        tswp::StorageArchive::decode_from_slice(payloads.storage()).expect("storage archive");
    let expected_storage = tswp::StorageArchive {
        kind: Some(FOOTNOTE_KIND as i32),
        style_sheet: Some(reference(identifier(103))),
        text: vec![format!("{FOOTNOTE_TEXT_PREFIX}hello — 北区")],
        in_document: Some(true),
        table_para_style: Some(object_attribute_table(Some(identifier(104)))),
        table_para_data: Some(para_data_table()),
        table_list_style: Some(object_attribute_table(Some(identifier(105)))),
        table_attachment: Some(object_attribute_table(Some(identifier(102)))),
        table_para_starts: Some(para_data_table()),
        table_language: Some(language_table("en-US")),
        table_para_bidi: Some(para_data_table()),
        table_drop_cap_style: Some(object_attribute_table(None)),
        ..Default::default()
    };
    assert_eq!(storage, expected_storage);
    assert_eq!(
        payloads.storage(),
        expected_storage.encode_to_vec().as_slice()
    );

    let reference_archive =
        tswp::FootnoteReferenceAttachmentArchive::decode_from_slice(payloads.reference())
            .expect("reference archive");
    assert_eq!(
        reference_archive
            .super_
            .as_ref()
            .and_then(|value| value.kind),
        Some(FOOTNOTE_MARK_KIND),
    );
    assert_eq!(
        reference_archive
            .contained_storage
            .as_ref()
            .map(|value| value.identifier),
        Some(identifier(101).get()),
    );
    assert_eq!(
        reference_archive.custom_mark_string.as_deref(),
        Some("custom")
    );

    let marker_archive = tswp::TextualAttachmentArchive::decode_from_slice(payloads.marker())
        .expect("marker archive");
    assert_eq!(marker_archive.kind, Some(FOOTNOTE_MARK_KIND));

    let body_table = tswp::ObjectAttributeTable::decode_from_slice(payloads.body_entry())
        .expect("body entry table");
    assert_eq!(body_table.entries.len(), 1);
    assert_eq!(body_table.entries[0].character_index, 12);
    assert_eq!(
        body_table.entries[0]
            .object
            .as_ref()
            .map(|value| value.identifier),
        Some(identifier(100).get()),
    );
    assert_eq!(
        report.output_bytes(),
        report.reference_bytes()
            + report.storage_bytes()
            + report.marker_bytes()
            + report.body_entry_bytes()
    );
    assert_eq!(report.fields(), canonical_graph_field_count(write));
}

#[test]
fn graph_report_accepts_exact_budget_and_rejects_each_minus_one() {
    let write = styled_write("bounded");
    let baseline = encode_footnote_graph_with_report(write, options()).expect("baseline");
    let report = baseline.1;
    let exact = DecodeOptions::new(
        16 * 1024,
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        8,
        64,
    );
    encode_footnote_graph(write, exact).expect("exact graph budget");

    assert!(matches!(
        encode_footnote_graph(
            write,
            exact.with_max_output_bytes(report.output_bytes().saturating_sub(1)),
        ),
        Err(DecodeError {
            kind: DecodeErrorKind::Limit(DecodeLimit::OutputBytes { .. }),
        })
    ));
    assert!(matches!(
        encode_footnote_graph(
            write,
            DecodeOptions::new(
                16 * 1024,
                report.output_bytes(),
                report.fields().saturating_sub(1),
                report.work_bytes(),
                8,
                64,
            ),
        ),
        Err(DecodeError {
            kind: DecodeErrorKind::Limit(DecodeLimit::Fields { .. }),
        })
    ));
    assert!(matches!(
        encode_footnote_graph(
            write,
            DecodeOptions::new(
                16 * 1024,
                report.output_bytes(),
                report.fields(),
                report.work_bytes().saturating_sub(1),
                8,
                64,
            ),
        ),
        Err(DecodeError {
            kind: DecodeErrorKind::Limit(DecodeLimit::WorkBytes { .. }),
        })
    ));
}

fn unknown_overlong_scalar(output: &mut Vec<u8>, number: u32) {
    put_varint(output, u64::from(number) << 3);
    output.extend_from_slice(&[0x80, 0x00]);
}

fn unknown_group(output: &mut Vec<u8>, number: u32) {
    put_varint(output, (u64::from(number) << 3) | 3);
    unknown_overlong_scalar(output, number + 1);
    put_varint(output, (u64::from(number) << 3) | 4);
}

fn raw_entry(character_index: u32, reference_identifier: NonZeroU64) -> Vec<u8> {
    canonical_entry_payload(character_index, reference_identifier)
}

fn append_entry_table(output: &mut Vec<u8>, payload: &[u8]) {
    append_field_bytes(output, TABLE_ENTRIES_FIELD, payload);
}

#[test]
fn table_rewrite_preserves_unknown_scalars_groups_and_order() {
    let first = raw_entry(2, identifier(201));
    let second = raw_entry(9, identifier(202));
    let mut source = Vec::new();
    unknown_overlong_scalar(&mut source, 40);
    unknown_group(&mut source, 41);
    append_entry_table(&mut source, &first);
    unknown_group(&mut source, 42);
    append_entry_table(&mut source, &second);

    let (snapshot, decode_report) =
        decode_body_footnote_table_with_report(&source, options()).expect("source table");
    assert_eq!(snapshot.len(), 2);
    assert_eq!(decode_report.entries(), 2);
    let retained_first =
        BodyFootnoteEntryWrite::preserve(snapshot.entries().next().expect("first source entry"));
    let retained_second =
        BodyFootnoteEntryWrite::preserve(snapshot.entries().nth(1).expect("second source entry"));
    let inserted = BodyFootnoteEntryWrite::new(5, identifier(203));
    let requested = [retained_first, inserted, retained_second];
    let (rewritten, report) = rewrite_body_footnote_table_with_report(
        &source,
        BodyFootnoteTableWrite::new(&requested),
        options(),
    )
    .expect("inserted table");
    assert_eq!(report.entries_before(), 2);
    assert_eq!(report.entries_after(), 3);
    assert_eq!(report.inserted(), 1);
    assert_eq!(report.removed(), 0);
    assert!(rewritten.windows(2).any(|window| window == [0x80, 0x00]));
    assert!(
        rewritten
            .windows(4)
            .any(|window| window == [0xd8, 0x02, 0x80, 0x00])
    );
    assert!(
        rewritten
            .windows(first.len())
            .any(|window| window == first.as_slice())
    );
    assert!(
        rewritten
            .windows(second.len())
            .any(|window| window == second.as_slice())
    );

    let retained_only = [retained_first];
    let (removed, removed_report) = rewrite_body_footnote_table_with_report(
        &source,
        BodyFootnoteTableWrite::new(&retained_only),
        options(),
    )
    .expect("removed table");
    assert_eq!(removed_report.entries_before(), 2);
    assert_eq!(removed_report.entries_after(), 1);
    assert_eq!(removed_report.removed(), 1);
    assert!(
        removed
            .windows(first.len())
            .any(|window| window == first.as_slice())
    );
    assert!(
        !removed
            .windows(second.len())
            .any(|window| window == second.as_slice())
    );
    assert!(removed.windows(2).any(|window| window == [0x80, 0x00]));
}

#[test]
fn malformed_known_fields_and_references_are_rejected() {
    let mut noncanonical_index = Vec::new();
    noncanonical_index.extend_from_slice(&[0x08, 0x80, 0x00]);
    let reference = canonical_reference(identifier(301));
    append_field_bytes(&mut noncanonical_index, BOUNDARY_OBJECT_FIELD, &reference);
    let mut source = Vec::new();
    append_entry_table(&mut source, &noncanonical_index);
    assert!(decode_body_footnote_table(&source, options()).is_err());

    let mut zero_reference = Vec::new();
    append_field_varint(&mut zero_reference, BOUNDARY_CHARACTER_INDEX_FIELD, 1);
    let mut zero_reference_payload = Vec::new();
    append_field_varint(&mut zero_reference_payload, REFERENCE_IDENTIFIER_FIELD, 0);
    append_field_bytes(
        &mut zero_reference,
        BOUNDARY_OBJECT_FIELD,
        &zero_reference_payload,
    );
    let mut zero_source = Vec::new();
    append_entry_table(&mut zero_source, &zero_reference);
    assert!(decode_body_footnote_table(&zero_source, options()).is_err());

    let mut deprecated_reference = canonical_reference(identifier(302));
    append_field_varint(
        &mut deprecated_reference,
        REFERENCE_DEPRECATED_TYPE_FIELD,
        17,
    );
    let mut deprecated_entry = Vec::new();
    append_field_varint(&mut deprecated_entry, BOUNDARY_CHARACTER_INDEX_FIELD, 1);
    append_field_bytes(
        &mut deprecated_entry,
        BOUNDARY_OBJECT_FIELD,
        &deprecated_reference,
    );
    let mut deprecated_source = Vec::new();
    append_entry_table(&mut deprecated_source, &deprecated_entry);
    assert!(decode_body_footnote_table(&deprecated_source, options()).is_err());

    let mut mismatched_group = Vec::new();
    put_varint(&mut mismatched_group, (60_u64 << 3) | 3);
    put_varint(&mut mismatched_group, (61_u64 << 3) | 4);
    assert!(decode_body_footnote_table(&mismatched_group, options()).is_err());
}
