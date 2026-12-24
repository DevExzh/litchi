use super::*;

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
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

fn push_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    push_varint(output, u64::from(number) << 3);
    push_varint(output, value);
}

fn push_bytes_field(output: &mut Vec<u8>, number: u32, value: &[u8]) {
    push_varint(output, (u64::from(number) << 3) | 2);
    push_varint(output, u64::try_from(value.len()).unwrap());
    output.extend_from_slice(value);
}

fn reference(identifier: u64) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint_field(&mut output, REFERENCE_IDENTIFIER_FIELD, identifier);
    output
}

fn rich_reference(identifier: u64) -> Vec<u8> {
    let mut output = reference(identifier);
    push_varint_field(&mut output, REFERENCE_DEPRECATED_TYPE_FIELD, u64::MAX);
    push_varint_field(&mut output, REFERENCE_DEPRECATED_EXTERNAL_FIELD, 0);
    push_varint_field(&mut output, 99, 77);
    output
}

fn document(sheets: &[Vec<u8>], sidebar: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint_field(&mut output, 99, 1);
    for sheet in sheets {
        push_bytes_field(&mut output, DOCUMENT_SHEETS_FIELD, sheet);
    }
    push_bytes_field(&mut output, DOCUMENT_SIDEBAR_ORDER_FIELD, sidebar);
    output
}

fn wide_document(sheet_count: usize) -> Vec<u8> {
    let sheet = reference(7);
    let sidebar = reference(9);
    let mut output = Vec::with_capacity(
        sheet_count
            .saturating_mul(sheet.len().saturating_add(3))
            .saturating_add(sidebar.len().saturating_add(3)),
    );
    for _ in 0..sheet_count {
        push_bytes_field(&mut output, DOCUMENT_SHEETS_FIELD, &sheet);
    }
    push_bytes_field(&mut output, DOCUMENT_SIDEBAR_ORDER_FIELD, &sidebar);
    output
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(source.len().max(1), 128, 4_096, 2, 32)
}

#[test]
fn document_and_tree_routes_force_reference_presence_and_bits() {
    let first = rich_reference(7);
    let second = reference(8);
    let sidebar = reference(9);
    let source = document(&[first.clone(), second.clone()], &sidebar);
    let (snapshot, report) =
        decode_document_sheet_order_with_report(&source, options(&source)).unwrap();
    assert_eq!(
        snapshot
            .sheet_references()
            .iter()
            .copied()
            .map(ReferenceSnapshot::identifier)
            .collect::<Vec<_>>(),
        [7, 8]
    );
    assert_eq!(snapshot.sheet_references()[0].deprecated_type(), Some(-1));
    assert_eq!(
        snapshot.sheet_references()[0].deprecated_is_external(),
        Some(false)
    );
    assert_eq!(snapshot.sidebar_order().identifier(), 9);
    assert_eq!(report.references(), 3);
    assert_eq!(
        report.reference_bytes(),
        first.len() + second.len() + sidebar.len()
    );
    assert_eq!(report.max_depth(), 2);
    assert_eq!(
        report.work_bytes(),
        source.len() * 2 + report.reference_bytes() * 2
    );

    let mut tree = Vec::new();
    push_bytes_field(&mut tree, TREE_NODE_CHILDREN_FIELD, &first);
    push_bytes_field(&mut tree, TREE_NODE_CHILDREN_FIELD, &second);
    push_bytes_field(&mut tree, TREE_NODE_OBJECT_FIELD, &sidebar);
    let tree_snapshot = decode_tree_node(&tree, options(&tree)).unwrap();
    assert_eq!(tree_snapshot.child_references().len(), 2);
    assert_eq!(
        tree_snapshot
            .object_reference()
            .map(ReferenceSnapshot::identifier),
        Some(9)
    );
}

#[test]
fn distributed_limits_are_inclusive_and_exact() {
    let first = rich_reference(7);
    let second = rich_reference(8);
    let sidebar = rich_reference(9);
    let source = document(&[first, second], &sidebar);
    let (_, exact) = decode_document_sheet_order_with_report(
        &source,
        DecodeOptions::new(source.len(), 128, usize::MAX, 2, 32),
    )
    .unwrap();
    let exact_options = DecodeOptions::new(
        source.len(),
        exact.fields(),
        exact.work_bytes(),
        exact.max_depth(),
        exact.references(),
    );
    assert!(decode_document_sheet_order(&source, exact_options).is_ok());

    let fields = decode_document_sheet_order(
        &source,
        DecodeOptions::new(
            source.len(),
            exact.fields() - 1,
            exact.work_bytes(),
            2,
            exact.references(),
        ),
    )
    .unwrap_err();
    assert_eq!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields {
            observed: exact.fields(),
            maximum: exact.fields() - 1,
        })
    );

    let work = decode_document_sheet_order(
        &source,
        DecodeOptions::new(
            source.len(),
            exact.fields(),
            exact.work_bytes() - 1,
            2,
            exact.references(),
        ),
    )
    .unwrap_err();
    assert_eq!(
        work.resource_limit(),
        Some(DecodeLimit::Work {
            observed: exact.work_bytes(),
            maximum: exact.work_bytes() - 1,
        })
    );

    let references = decode_document_sheet_order(
        &source,
        DecodeOptions::new(
            source.len(),
            exact.fields(),
            exact.work_bytes(),
            2,
            exact.references() - 1,
        ),
    )
    .unwrap_err();
    assert_eq!(
        references.resource_limit(),
        Some(DecodeLimit::References {
            observed: exact.references(),
            maximum: exact.references() - 1,
        })
    );

    let bytes = decode_document_sheet_order(
        &source,
        DecodeOptions::new(
            source.len() - 1,
            exact.fields(),
            exact.work_bytes(),
            2,
            exact.references(),
        ),
    )
    .unwrap_err();
    assert_eq!(
        bytes.resource_limit(),
        Some(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: source.len() - 1,
        })
    );

    let nesting = decode_document_sheet_order(
        &source,
        DecodeOptions::new(
            source.len(),
            exact.fields(),
            exact.work_bytes(),
            1,
            exact.references(),
        ),
    )
    .unwrap_err();
    assert_eq!(
        nesting.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );
}

#[test]
fn wide_reference_routing_scales_linearly_and_max_minus_one_fails_in_preflight() {
    const SMALL_SHEETS: usize = 4_096;
    const LARGE_SHEETS: usize = 8_192;

    let small_source = wide_document(SMALL_SHEETS);
    let large_source = wide_document(LARGE_SHEETS);
    let (small, small_report) = decode_document_sheet_order_with_report(
        &small_source,
        DecodeOptions::new(
            small_source.len(),
            (SMALL_SHEETS + 1) * 2,
            usize::MAX,
            2,
            SMALL_SHEETS + 1,
        ),
    )
    .unwrap();
    let (large, large_report) = decode_document_sheet_order_with_report(
        &large_source,
        DecodeOptions::new(
            large_source.len(),
            (LARGE_SHEETS + 1) * 2,
            usize::MAX,
            2,
            LARGE_SHEETS + 1,
        ),
    )
    .unwrap();

    assert_eq!(small.sheet_references().len(), SMALL_SHEETS);
    assert_eq!(large.sheet_references().len(), LARGE_SHEETS);
    assert_eq!(small_report.references(), SMALL_SHEETS + 1);
    assert_eq!(large_report.references(), LARGE_SHEETS + 1);
    assert_eq!(small_report.fields(), (SMALL_SHEETS + 1) * 2);
    assert_eq!(large_report.fields(), (LARGE_SHEETS + 1) * 2);

    let small_output_bytes = small_report
        .references()
        .saturating_mul(size_of::<ReferenceSnapshot>());
    let large_output_bytes = large_report
        .references()
        .saturating_mul(size_of::<ReferenceSnapshot>());
    assert!(large_source.len() * 10 <= small_source.len() * 23);
    assert!(large_report.fields() * 10 <= small_report.fields() * 23);
    assert!(large_report.work_bytes() * 10 <= small_report.work_bytes() * 23);
    assert!(large_output_bytes * 10 <= small_output_bytes * 23);

    let error = decode_document_sheet_order(
        &large_source,
        DecodeOptions::new(
            large_source.len(),
            large_report.fields(),
            large_report.work_bytes(),
            2,
            large_report.references() - 1,
        ),
    )
    .unwrap_err();
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::References {
            observed: large_report.references(),
            maximum: large_report.references() - 1,
        })
    );
    assert_eq!(error.allocation_amount(), None);
}

#[test]
fn malformed_known_fields_and_noncanonical_encodings_are_rejected() {
    let sidebar = reference(9);
    let valid = document(&[reference(7)], &sidebar);
    assert!(decode_document_sheet_order(&valid, options(&valid)).is_ok());

    let missing_sidebar = {
        let mut value = Vec::new();
        push_bytes_field(&mut value, DOCUMENT_SHEETS_FIELD, &reference(7));
        value
    };
    assert!(decode_document_sheet_order(&missing_sidebar, options(&missing_sidebar)).is_err());

    let duplicate_sidebar = {
        let mut value = document(&[], &sidebar);
        push_bytes_field(&mut value, DOCUMENT_SIDEBAR_ORDER_FIELD, &sidebar);
        value
    };
    assert!(decode_document_sheet_order(&duplicate_sidebar, options(&duplicate_sidebar)).is_err());

    let wrong_outer_wire = [0x08, 1, 0x2a, 2, 0x08, 9];
    assert!(decode_document_sheet_order(&wrong_outer_wire, options(&wrong_outer_wire)).is_err());

    let duplicate_identifier = [0x08, 1, 0x08, 2];
    let duplicate = document(&[duplicate_identifier.to_vec()], &sidebar);
    assert!(decode_document_sheet_order(&duplicate, options(&duplicate)).is_err());

    let overlong_identifier = [0x08, 0x81, 0x00];
    let overlong = document(&[overlong_identifier.to_vec()], &sidebar);
    assert!(decode_document_sheet_order(&overlong, options(&overlong)).is_err());

    let invalid_bool = [0x08, 7, 0x18, 2];
    let invalid_bool_document = document(&[invalid_bool.to_vec()], &sidebar);
    assert!(
        decode_document_sheet_order(&invalid_bool_document, options(&invalid_bool_document))
            .is_err()
    );

    let short_negative_i32 = [0x08, 7, 0x10, 0xff, 0xff, 0xff, 0xff, 0x0f];
    let invalid_i32 = document(&[short_negative_i32.to_vec()], &sidebar);
    assert!(decode_document_sheet_order(&invalid_i32, options(&invalid_i32)).is_err());

    let overlong_tag = [0x8a, 0x00, 0x02, 0x08, 0x07, 0x2a, 0x02, 0x08, 0x09];
    assert!(decode_document_sheet_order(&overlong_tag, options(&overlong_tag)).is_err());
    let overlong_length = [0x0a, 0x82, 0x00, 0x08, 0x07, 0x2a, 0x02, 0x08, 0x09];
    assert!(decode_document_sheet_order(&overlong_length, options(&overlong_length)).is_err());
    let group = [0x0b, 0x0c, 0x2a, 0x02, 0x08, 0x09];
    assert!(decode_document_sheet_order(&group, options(&group)).is_err());
}

#[test]
fn unknown_scalar_and_length_delimited_records_remain_inert() {
    let mut selected = reference(7);
    push_varint_field(&mut selected, 91, 5);
    push_varint(&mut selected, (92_u64 << 3) | 1);
    selected.extend_from_slice(&[0; 8]);
    push_bytes_field(&mut selected, 93, &[0xff, 0x00]);
    push_varint(&mut selected, (94_u64 << 3) | 5);
    selected.extend_from_slice(&[0; 4]);
    let source = document(&[selected], &reference(9));
    assert_eq!(
        decode_document_sheet_order(&source, options(&source))
            .unwrap()
            .sheet_references()[0]
            .identifier(),
        7
    );
}

#[test]
fn empty_tree_is_valid_and_reports_two_zero_byte_owner_passes() {
    let (snapshot, report) =
        decode_tree_node_with_report(&[], DecodeOptions::new(0, 0, 0, 1, 0)).unwrap();
    assert!(snapshot.child_references().is_empty());
    assert_eq!(snapshot.object_reference(), None);
    assert_eq!(report.fields(), 0);
    assert_eq!(report.work_bytes(), 0);
    assert_eq!(report.max_depth(), 1);
    assert_eq!(report.references(), 0);
    assert_eq!(report.reference_bytes(), 0);
}

#[test]
fn errors_are_content_free_and_invalid_profiles_are_typed() {
    let error = decode_tree_node(&[0xff], DecodeOptions::new(1, 1, 1, 1, 1)).unwrap_err();
    assert_eq!(error.to_string(), "invalid Numbers sheet-order payload");
    assert_eq!(error.resource_limit(), None);
    assert_eq!(error.allocation_amount(), None);

    let too_deep = decode_tree_node(&[], DecodeOptions::new(0, 0, 0, 65, 0)).unwrap_err();
    assert_eq!(
        too_deep.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 65,
            maximum: 64,
        })
    );
}
