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

fn template(headers: &[Vec<u8>], footers: &[Vec<u8>], tail: &[u8]) -> Vec<u8> {
    let mut source = Vec::new();
    for value in headers {
        source.extend(field_bytes(1, value));
    }
    source.extend(tail);
    for value in footers {
        source.extend(field_bytes(2, value));
    }
    source
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        source.len().saturating_mul(2).max(1),
        usize::MAX,
        source.len().saturating_mul(128).max(1),
        8,
        64,
    )
}

#[test]
fn borrowed_snapshot_streams_header_and_footer_records() {
    let header = reference(11, &field_varint(2, u64::MAX));
    let footer = reference(22, &field_varint(3, 1));
    let source = template(
        std::slice::from_ref(&header),
        std::slice::from_ref(&footer),
        &field_varint(99, 7),
    );
    let (snapshot, report) =
        decode_section_template_with_report(&source, options(&source)).expect("strict template");
    assert_eq!(snapshot.header_identifiers().collect::<Vec<_>>(), [11]);
    assert_eq!(snapshot.footer_identifiers().collect::<Vec<_>>(), [22]);
    assert_eq!(
        snapshot.headers().next().expect("header").raw(),
        header.as_slice()
    );
    assert_eq!(
        snapshot.footers().next().expect("footer").raw(),
        footer.as_slice()
    );
    assert_eq!(snapshot.raw(), source.as_slice());
    assert_eq!(snapshot.header_count(), 1);
    assert_eq!(snapshot.footer_count(), 1);
    assert_eq!(report.references(), 2);
    assert_eq!(report.allocations(), 0);
}

#[test]
fn unknown_root_nested_and_overlong_values_are_retained() {
    let nested_group = [0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03];
    let overlong = [0x98, 0x03, 0x81, 0x00];
    let header = reference(7, &[nested_group.as_slice(), &overlong].concat());
    let root_group = [0xa3, 0x03, 0x08, 0x01, 0xa4, 0x03];
    let source = template(std::slice::from_ref(&header), &[], &root_group);
    let replacement = [ReferenceWrite::new(header.as_slice())];
    let candidate = rewrite_section_template(
        &source,
        SectionTemplateWrite::new(&replacement, &[]),
        options(&source),
    )
    .expect("rewrite");
    assert!(
        candidate
            .windows(nested_group.len())
            .any(|window| window == nested_group)
    );
    assert!(
        candidate
            .windows(overlong.len())
            .any(|window| window == overlong)
    );
    assert!(
        candidate
            .windows(root_group.len())
            .any(|window| window == root_group)
    );
}

#[test]
fn malformed_reference_known_fields_fail_closed() {
    let malformed = [
        template(&[vec![0x08, 0x00]], &[], &[]),
        template(&[vec![0x10, 0x01]], &[], &[]),
        template(&[vec![0x08, 0x01, 0x08, 0x02]], &[], &[]),
        template(&[vec![0x10, 0x81, 0x00]], &[], &[]),
        template(&[vec![0x18, 0x02]], &[], &[]),
    ];
    for source in malformed {
        assert!(
            decode_section_template(&source, options(&source)).is_err(),
            "{source:?}"
        );
    }
    let wrong_root_wire = [0x08, 0x01];
    assert!(decode_section_template(&wrong_root_wire, options(&wrong_root_wire)).is_err());
}

#[test]
fn rewrites_exact_lists_and_preserves_interleaved_root_bytes() {
    let first = reference(11, &[0x98, 0x03, 0x81, 0x00]);
    let second = reference(22, &[]);
    let root_tail = [field_varint(99, 7), vec![0x98, 0x03, 0x81, 0x00]].concat();
    let source = template(
        std::slice::from_ref(&first),
        std::slice::from_ref(&second),
        &root_tail,
    );
    let new_header = reference(33, &field_varint(4, 123));
    let new_footer = reference(44, &[]);
    let headers = [ReferenceWrite::new(new_header.as_slice())];
    let footers = [ReferenceWrite::new(new_footer.as_slice())];
    let candidate = rewrite_section_template(
        &source,
        SectionTemplateWrite::new(&headers, &footers),
        options(&source).with_max_output_bytes(source.len() + 32),
    )
    .expect("rewrite");
    let snapshot = decode_section_template(&candidate, options(&candidate)).expect("candidate");
    assert_eq!(snapshot.header_identifiers().collect::<Vec<_>>(), [33]);
    assert_eq!(snapshot.footer_identifiers().collect::<Vec<_>>(), [44]);
    assert!(
        candidate
            .windows(4)
            .any(|window| window == [0x98, 0x03, 0x81, 0x00])
    );
}

#[test]
fn rewrite_limits_fail_before_output_allocation_and_replay_exact_report() {
    let header = reference(11, &[]);
    let footer = reference(22, &[]);
    let source = template(
        std::slice::from_ref(&header),
        std::slice::from_ref(&footer),
        &[],
    );
    let new_header = reference(111, &field_varint(2, 7));
    let new_footer = reference(222, &field_varint(2, 9));
    let headers = [ReferenceWrite::new(new_header.as_slice())];
    let footers = [ReferenceWrite::new(new_footer.as_slice())];
    let write = SectionTemplateWrite::new(&headers, &footers);
    let permissive = DecodeOptions::new(
        source.len(),
        source.len() + 64,
        usize::MAX,
        usize::MAX,
        8,
        usize::MAX,
    );
    let (expected, report) =
        rewrite_section_template_with_report(&source, write, permissive).expect("permissive");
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
        rewrite_section_template_with_report(&source, write, exact).expect("exact replay");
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
        assert!(rewrite_section_template_with_report(&source, write, limited).is_err());
        assert_eq!(output_allocations(), 0);
    }
}

#[test]
fn unknown_group_depth_is_bounded() {
    let group = [0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03];
    let source = template(&[reference(1, &[])], &[], &group);
    let exact = DecodeOptions::new(source.len(), source.len(), usize::MAX, usize::MAX, 2, 4);
    assert!(decode_section_template(&source, exact).is_ok());
    let nested = [0x9b, 0x03, 0x9b, 0x03, 0x08, 0x01, 0x9c, 0x03, 0x9c, 0x03];
    let nested_source = template(&[reference(1, &[])], &[], &nested);
    assert!(matches!(
        decode_section_template(
            &nested_source,
            DecodeOptions::new(
                nested_source.len(),
                nested_source.len(),
                usize::MAX,
                usize::MAX,
                2,
                4
            )
        )
        .expect_err("depth")
        .resource_limit(),
        Some(WireResourceLimit::Nesting { .. })
    ));
}
