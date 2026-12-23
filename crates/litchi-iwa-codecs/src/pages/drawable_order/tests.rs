use super::*;

fn varint(mut value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return output;
        }
    }
}

fn field_varint(number: u32, value: u64) -> Vec<u8> {
    [varint(u64::from(number) << 3), varint(value)].concat()
}

fn field_bytes(number: u32, value: &[u8]) -> Vec<u8> {
    [
        varint((u64::from(number) << 3) | 2),
        varint(value.len() as u64),
        value.to_vec(),
    ]
    .concat()
}

fn reference(identifier: u64, tail: &[u8]) -> Vec<u8> {
    [field_varint(1, identifier), tail.to_vec()].concat()
}

fn order(references: &[Vec<u8>], tail: &[u8]) -> Vec<u8> {
    let mut source = Vec::new();
    for reference in references {
        source.extend(field_bytes(1, reference));
    }
    source.extend(tail);
    source
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        source.len().saturating_mul(2).max(1),
        usize::MAX,
        source.len().saturating_mul(64).max(1),
        8,
        64,
    )
}

#[test]
fn borrowed_snapshot_iterates_identifiers_and_complete_reference_bytes() {
    let first = reference(11, &field_varint(2, u64::MAX));
    let second = reference(22, &field_varint(3, 1));
    let source = order(&[first.clone(), second.clone()], &field_varint(99, 7));
    let (snapshot, report) = decode_drawable_order_with_report(&source, options(&source))
        .expect("strict drawable order");
    assert_eq!(snapshot.identifiers().collect::<Vec<_>>(), [11, 22]);
    assert_eq!(
        snapshot
            .references()
            .map(ReferenceSnapshot::raw)
            .collect::<Vec<_>>(),
        [first.as_slice(), second.as_slice()]
    );
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(snapshot.len(), 2);
    assert_eq!(report.references(), 2);
    assert_eq!(report.allocations(), 0);
}

#[test]
fn unknown_root_nested_fields_and_balanced_groups_are_preserved() {
    let nested_group = [0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03];
    let reference = reference(7, &nested_group);
    let root_group = [0xa3, 0x03, 0x08, 0x01, 0xa4, 0x03];
    let source = order(&[reference], &root_group);
    let write = DrawableOrderWrite::new(&[7]);
    let (candidate, _) = rewrite_drawable_order_with_report(
        &source,
        write,
        options(&source).with_max_output_bytes(source.len() + 8),
    )
    .expect("rewrite unknowns");
    assert!(
        candidate
            .windows(nested_group.len())
            .any(|window| window == nested_group)
    );
    assert!(
        candidate
            .windows(root_group.len())
            .any(|window| window == root_group)
    );
    assert_eq!(
        decode_drawable_order(&candidate, options(&candidate))
            .unwrap()
            .identifiers()
            .collect::<Vec<_>>(),
        [7]
    );
}

#[test]
fn optional_reference_fields_are_strict_and_source_preserved() {
    let optional = [field_varint(2, u64::MAX), field_varint(3, 1)].concat();
    let source = order(&[reference(7, &optional)], &[]);
    let write = DrawableOrderWrite::new(&[7]);
    let candidate = rewrite_drawable_order(&source, write, options(&source)).expect("rewrite");
    assert!(
        candidate
            .windows(optional.len())
            .any(|window| window == optional)
    );
    assert_eq!(
        decode_drawable_order(&candidate, options(&candidate))
            .unwrap()
            .identifiers()
            .collect::<Vec<_>>(),
        [7]
    );
    for malformed in [
        order(&[reference(7, &[0x12, 0x01, 0x01])], &[]),
        order(&[reference(7, &[0x18, 0x02])], &[]),
        order(&[reference(7, &[0x10, 0x01, 0x10, 0x01])], &[]),
        order(&[reference(7, &[0x18, 0x01, 0x18, 0x01])], &[]),
        order(&[reference(7, &[0x10, 0x81, 0x00])], &[]),
    ] {
        assert!(decode_drawable_order(&malformed, options(&malformed)).is_err());
    }
}

#[test]
fn required_identifier_wrong_wire_missing_zero_duplicate_and_noncanonical_fail() {
    let malformed = [
        order(&[vec![0x0a, 0x00]], &[]),
        order(&[vec![0x0a, 0x02, 0x10, 0x01]], &[]),
        order(&[vec![0x0a, 0x02, 0x08, 0x00]], &[]),
        order(&[vec![0x0a, 0x04, 0x08, 0x01, 0x08, 0x02]], &[]),
        vec![0x8a, 0x00, 0x80, 0x00],
    ];
    for source in malformed {
        assert!(
            decode_drawable_order(&source, options(&source)).is_err(),
            "{source:?}"
        );
    }
}

#[test]
fn permutation_validation_is_exact_and_source_is_immutable() {
    let source = order(&[reference(1, &[]), reference(2, &[])], &[]);
    let before = source.clone();
    for requested in [&[1][..], &[1, 1][..], &[1, 3][..], &[0, 2][..]] {
        assert!(
            rewrite_drawable_order(
                &source,
                DrawableOrderWrite::new(requested),
                options(&source)
            )
            .is_err()
        );
        assert_eq!(source, before);
    }
    let candidate =
        rewrite_drawable_order(&source, DrawableOrderWrite::new(&[2, 1]), options(&source))
            .expect("permutation");
    assert_eq!(
        decode_drawable_order(&candidate, options(&candidate))
            .unwrap()
            .identifiers()
            .collect::<Vec<_>>(),
        [2, 1]
    );
}

#[test]
fn permutation_moves_complete_raw_records_and_keeps_interleaved_root_bytes() {
    let first = reference(11, &[0x98, 0x03, 0x81, 0x00]);
    let second = reference(22, &[0xa0, 0x03, 0x82, 0x00]);
    let first_field = field_bytes(1, &first);
    let second_field = field_bytes(1, &second);
    let root_unknown = field_varint(99, 7);
    let source = [
        first_field.clone(),
        root_unknown.clone(),
        second_field.clone(),
    ]
    .concat();
    let candidate = rewrite_drawable_order(
        &source,
        DrawableOrderWrite::new(&[22, 11]),
        options(&source),
    )
    .expect("record permutation");
    assert_eq!(
        candidate,
        [second_field, root_unknown, first_field].concat()
    );
    assert_eq!(
        decode_drawable_order(&candidate, options(&candidate))
            .unwrap()
            .references()
            .map(ReferenceSnapshot::raw)
            .collect::<Vec<_>>(),
        [second.as_slice(), first.as_slice()]
    );
}

#[test]
fn duplicate_source_identifiers_are_rejected() {
    let source = order(&[reference(1, &[]), reference(1, &[])], &[]);
    let error = decode_drawable_order(&source, options(&source)).expect_err("duplicate");
    assert_eq!(error.duplicate_identifier(), Some(1));
}

#[test]
fn unknown_overlong_scalars_are_retained_but_root_reference_wire_is_strict() {
    let unknown_overlong = [0x98, 0x03, 0x81, 0x00];
    let source = order(&[reference(1, &unknown_overlong)], &[]);
    let candidate =
        rewrite_drawable_order(&source, DrawableOrderWrite::new(&[1]), options(&source))
            .expect("unknown scalar retention");
    assert!(
        candidate
            .windows(unknown_overlong.len())
            .any(|window| window == unknown_overlong)
    );
    let wrong_wire = [0x08, 0x01];
    assert!(decode_drawable_order(&wrong_wire, options(&wrong_wire)).is_err());
}

#[test]
fn unknown_group_depth_is_bounded_at_the_exact_boundary() {
    let depth_two = [0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03];
    let source = order(&[reference(1, &[])], &depth_two);
    let exact = DecodeOptions::new(source.len(), source.len(), usize::MAX, usize::MAX, 2, 4);
    assert!(decode_drawable_order(&source, exact).is_ok());
    let nested = [0x9b, 0x03, 0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03, 0x9c, 0x03];
    let nested_source = order(&[reference(1, &[])], &nested);
    let error = decode_drawable_order(
        &nested_source,
        DecodeOptions::new(
            nested_source.len(),
            nested_source.len(),
            usize::MAX,
            usize::MAX,
            2,
            4,
        ),
    )
    .expect_err("nested unknown group depth");
    assert!(matches!(
        error.resource_limit(),
        Some(WireResourceLimit::Nesting { .. })
    ));
}

#[test]
fn limits_fail_before_output_allocation_and_exact_report_replays() {
    let source = order(
        &[reference(1, &[]), reference(2, &[])],
        &field_varint(99, 1),
    );
    let write = DrawableOrderWrite::new(&[2, 1]);
    let permissive = DecodeOptions::new(
        source.len(),
        source.len() + 16,
        usize::MAX,
        usize::MAX,
        8,
        usize::MAX,
    );
    let (expected, report) =
        rewrite_drawable_order_with_report(&source, write, permissive).expect("permissive rewrite");
    let exact = DecodeOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.references(),
    );
    reset_output_allocations();
    let (actual, replay) =
        rewrite_drawable_order_with_report(&source, write, exact).expect("exact replay");
    assert_eq!(actual, expected);
    assert_eq!(replay.output_bytes(), report.output_bytes());
    assert_eq!(replay.fields(), report.fields());
    assert_eq!(replay.work_bytes(), report.work_bytes());
    assert_eq!(output_allocations(), 1);
    for limited in [
        DecodeOptions::new(
            source.len(),
            report.output_bytes() - 1,
            report.fields(),
            report.work_bytes(),
            report.max_depth(),
            report.references(),
        ),
        DecodeOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields() - 1,
            report.work_bytes(),
            report.max_depth(),
            report.references(),
        ),
        DecodeOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields(),
            report.work_bytes() - 1,
            report.max_depth(),
            report.references(),
        ),
        DecodeOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields(),
            report.work_bytes(),
            report.max_depth() - 1,
            report.references(),
        ),
        DecodeOptions::new(
            source.len(),
            report.output_bytes(),
            report.fields(),
            report.work_bytes(),
            report.max_depth(),
            report.references() - 1,
        ),
    ] {
        reset_output_allocations();
        assert!(rewrite_drawable_order_with_report(&source, write, limited).is_err());
        assert_eq!(output_allocations(), 0);
    }
}
