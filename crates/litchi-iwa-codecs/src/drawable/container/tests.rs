use super::*;
use buffa::Message as _;
use litchi_iwa_protos::{tsd, tsp};

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
        .with_max_fields(usize::MAX)
        .with_max_work_bytes(usize::MAX)
        .with_max_references(usize::MAX)
}

fn reference(identifier: u64) -> tsp::Reference {
    tsp::Reference {
        identifier,
        deprecated_type: Some(-7),
        deprecated_is_external: Some(false),
    }
}

fn varint_field(field: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(&mut output, u64::from(field) << 3);
    push_varint(&mut output, value);
    output
}

fn length_field(field: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(&mut output, (u64::from(field) << 3) | 2);
    push_varint(
        &mut output,
        u64::try_from(payload.len()).expect("fixture length fits u64"),
    );
    output.extend_from_slice(payload);
    output
}

fn start_group(field: u32) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(&mut output, (u64::from(field) << 3) | 3);
    output
}

fn end_group(field: u32) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(&mut output, (u64::from(field) << 3) | 4);
    output
}

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = u8::try_from(value & 0x7f).expect("varint chunk fits u8");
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

#[test]
fn container_snapshot_matches_native_edges_and_skips_null_references() {
    let native = tsd::ContainerArchive {
        parent: Some(reference(7)),
        children: vec![reference(0), reference(21), reference(21), reference(22)],
        ..Default::default()
    };
    let source = native.encode_to_vec();
    let snapshot = decode_container_references(&source, options(&source)).expect("snapshot");

    assert_eq!(snapshot.parent().map(NonZeroU64::get), Some(7));
    assert_eq!(
        snapshot.children().map(NonZeroU64::get).collect::<Vec<_>>(),
        [21, 21, 22]
    );
    assert_eq!(
        snapshot
            .references()
            .map(NonZeroU64::get)
            .collect::<Vec<_>>(),
        [7, 21, 21, 22]
    );
    let decoded =
        tsd::ContainerArchive::decode_from_slice(source.as_slice()).expect("native decode");
    assert_eq!(decoded.parent, native.parent);
    assert_eq!(decoded.children, native.children);
}

#[test]
fn group_snapshot_matches_required_super_with_optional_parent() {
    let native = tsd::GroupArchive {
        super_: tsd::DrawableArchive::default(),
        children: vec![reference(0), reference(31)],
        ..Default::default()
    };
    let source = native.encode_to_vec();
    let snapshot = decode_group_references(&source, options(&source)).expect("snapshot");

    assert_eq!(snapshot.parent(), None);
    assert_eq!(
        snapshot
            .references()
            .map(NonZeroU64::get)
            .collect::<Vec<_>>(),
        [31]
    );
}

#[test]
fn group_requires_super_but_not_super_parent() {
    let error = decode_group_references(&[], DecodeOptions::for_source(&[]))
        .expect_err("required group super");
    assert_eq!(
        error.missing_required_field(),
        Some("TSD.GroupArchive.super")
    );
}

#[test]
fn malformed_late_child_is_rejected_before_snapshot_publication() {
    let valid = tsd::ContainerArchive {
        parent: Some(reference(7)),
        children: vec![reference(21)],
        ..Default::default()
    };
    let mut source = valid.encode_to_vec();
    source.extend(length_field(CONTAINER_CHILDREN_FIELD, &varint_field(2, 1)));

    let error = decode_container_references(&source, options(&source))
        .expect_err("missing identifier in late child");
    assert_eq!(
        error.missing_required_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn duplicate_parent_and_wrong_wire_are_rejected() {
    let native = tsd::ContainerArchive {
        parent: Some(reference(7)),
        ..Default::default()
    };
    let mut duplicate = native.encode_to_vec();
    duplicate.extend(length_field(
        CONTAINER_PARENT_FIELD,
        &reference(8).encode_to_vec(),
    ));
    let duplicate_error =
        decode_container_references(&duplicate, options(&duplicate)).expect_err("duplicate parent");
    assert_eq!(
        duplicate_error.duplicate_singular_field(),
        Some("TSD.ContainerArchive.parent")
    );

    let wrong_wire = varint_field(CONTAINER_PARENT_FIELD, 7);
    let wrong_wire_error = decode_container_references(&wrong_wire, options(&wrong_wire))
        .expect_err("wrong parent wire type");
    assert!(matches!(
        wrong_wire_error.kind,
        DecodeErrorKind::Wire(buffa::DecodeError::WireTypeMismatch { .. })
    ));
}

#[test]
fn reference_varint_overflow_and_nonminimal_values_are_rejected() {
    let mut overflow_reference = vec![0x08];
    overflow_reference.extend([0x80; 9]);
    overflow_reference.push(0x02);
    let overflow_source = length_field(CONTAINER_CHILDREN_FIELD, &overflow_reference);
    let overflow_error = decode_container_references(&overflow_source, options(&overflow_source))
        .expect_err("overflowing identifier");
    assert!(matches!(
        overflow_error.kind,
        DecodeErrorKind::Wire(buffa::DecodeError::VarintTooLong)
    ));

    let nonminimal_reference = [0x08, 0x81, 0x00];
    let nonminimal_source = length_field(CONTAINER_CHILDREN_FIELD, &nonminimal_reference);
    let nonminimal_error =
        decode_container_references(&nonminimal_source, options(&nonminimal_source))
            .expect_err("non-minimal identifier");
    assert_eq!(
        nonminimal_error.noncanonical_reason(),
        Some("protobuf varint value")
    );
}

#[test]
fn balanced_unknown_groups_are_scanned_and_recursive_groups_are_bounded() {
    let native = tsd::ContainerArchive {
        parent: Some(reference(7)),
        ..Default::default()
    };
    let mut valid_source = native.encode_to_vec();
    valid_source.extend(start_group(99));
    valid_source.extend(varint_field(100, 7));
    valid_source.extend(end_group(99));
    let snapshot = decode_container_references(&valid_source, options(&valid_source))
        .expect("balanced unknown group");
    assert_eq!(
        snapshot
            .references()
            .map(NonZeroU64::get)
            .collect::<Vec<_>>(),
        [7]
    );

    let recursive_source = [
        start_group(99),
        start_group(100),
        end_group(100),
        end_group(99),
    ]
    .concat();
    let error = decode_container_references(
        &recursive_source,
        options(&recursive_source).with_recursion_limit(1),
    )
    .expect_err("recursive unknown group");
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 2,
            maximum: 1,
        })
    );
}

#[test]
fn finite_reference_field_and_work_limits_are_enforced() {
    let native = tsd::ContainerArchive {
        parent: Some(reference(7)),
        children: vec![reference(21)],
        ..Default::default()
    };
    let source = native.encode_to_vec();
    let reference_error =
        decode_container_references(&source, options(&source).with_max_references(1))
            .expect_err("reference cap");
    assert!(matches!(
        reference_error.resource_limit(),
        Some(DecodeLimit::References { .. })
    ));

    let field_error = decode_container_references(&source, options(&source).with_max_fields(1))
        .expect_err("field cap");
    assert!(matches!(
        field_error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let work_error =
        decode_container_references(&source, options(&source).with_max_work_bytes(source.len()))
            .expect_err("work cap");
    assert!(matches!(
        work_error.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
}
