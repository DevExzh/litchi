use super::*;

#[test]
fn list_root_malformed_matrix_rejects_wire_varint_presence_reference_truncation_and_groups() {
    let valid = list_minimal();
    let mut cases = Vec::<(&str, Vec<u8>)>::new();

    let mut missing_list_type = Vec::new();
    v(&mut missing_list_type, 2, 2);
    cases.push(("missing required list type", missing_list_type));
    let mut missing_next_list_id = Vec::new();
    v(&mut missing_next_list_id, 1, 1);
    cases.push(("missing required next list id", missing_next_list_id));
    let mut duplicate_list_type = valid.clone();
    v(&mut duplicate_list_type, 1, 2);
    cases.push(("duplicate required list type", duplicate_list_type));
    let mut duplicate_next_list_id = valid.clone();
    v(&mut duplicate_next_list_id, 2, 3);
    cases.push(("duplicate required next list id", duplicate_next_list_id));
    let mut duplicate_optional = valid.clone();
    v(&mut duplicate_optional, 5, 0);
    v(&mut duplicate_optional, 5, 1);
    cases.push(("duplicate optional is_new", duplicate_optional));
    let mut wrong_list_type_wire = Vec::new();
    b(&mut wrong_list_type_wire, 1, &[]);
    v(&mut wrong_list_type_wire, 2, 2);
    cases.push(("wrong list type wire", wrong_list_type_wire));
    let mut wrong_next_id_wire = Vec::new();
    v(&mut wrong_next_id_wire, 1, 1);
    b(&mut wrong_next_id_wire, 2, &[]);
    cases.push(("wrong next list id wire", wrong_next_id_wire));
    let mut wrong_bool_wire = valid.clone();
    b(&mut wrong_bool_wire, 5, &[]);
    cases.push(("wrong is_new wire", wrong_bool_wire));
    let mut noncanonical = Vec::new();
    key(&mut noncanonical, 1, 0);
    noncanonical.extend_from_slice(&[0x81, 0x00]);
    v(&mut noncanonical, 2, 2);
    cases.push(("noncanonical list type varint", noncanonical));
    let mut overflowing = Vec::new();
    v(&mut overflowing, 1, 1);
    v(&mut overflowing, 2, u64::from(u32::MAX) + 1);
    cases.push(("overflowing next list id", overflowing));
    let mut invalid_bool = valid.clone();
    v(&mut invalid_bool, 5, 2);
    cases.push(("invalid is_new bool", invalid_bool));
    let mut zero_reference = valid.clone();
    b(&mut zero_reference, 4, &reference(0));
    cases.push(("zero segment reference", zero_reference));
    let mut external = valid.clone();
    b(&mut external, 4, &external_reference(301));
    cases.push(("external segment reference", external));
    let mut malformed_reference = valid.clone();
    b(&mut malformed_reference, 4, &[0x80]);
    cases.push(("truncated segment reference", malformed_reference));
    let mut truncated = valid.clone();
    truncated.pop();
    cases.push(("truncated root", truncated));
    let mut unclosed_group = valid.clone();
    key(&mut unclosed_group, 90, 3);
    v(&mut unclosed_group, 91, 1);
    cases.push(("unclosed root group", unclosed_group));
    let mut mismatched_group = valid.clone();
    key(&mut mismatched_group, 90, 3);
    key(&mut mismatched_group, 91, 4);
    cases.push(("mismatched root group", mismatched_group));
    let mut stray_end_group = valid.clone();
    key(&mut stray_end_group, 90, 4);
    cases.push(("stray root end group", stray_end_group));

    for (label, source) in cases {
        assert_invalid_list(&source, label);
    }

    let mut deep = valid;
    unknown_groups_to_depth(&mut deep, 100, 6);
    let error = decode_table_data_list(
        &deep,
        DecodeOptions::new(
            deep.len(),
            usize::MAX,
            usize::MAX,
            3,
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
fn list_entry_malformed_matrix_rejects_required_optional_and_nested_payload_failures() {
    let mut cases = Vec::<(&str, Vec<u8>)>::new();
    cases.push(("missing required key", {
        let mut source = Vec::new();
        v(&mut source, 2, 2);
        source
    }));
    cases.push(("missing required refcount", {
        let mut source = Vec::new();
        v(&mut source, 1, 1);
        source
    }));
    let valid = entry_minimal();
    let mut duplicate_key = valid.clone();
    v(&mut duplicate_key, 1, 2);
    cases.push(("duplicate required key", duplicate_key));
    let mut duplicate_refcount = valid.clone();
    v(&mut duplicate_refcount, 2, 3);
    cases.push(("duplicate required refcount", duplicate_refcount));

    let populated = list_entry_oracle(17, true).encode_to_vec();
    for (label, number, payload) in [
        ("string", 3, b"second".to_vec()),
        ("reference", 4, reference(401)),
        ("formula", 5, formula_oracle().encode_to_vec()),
        ("format", 6, format_oracle().encode_to_vec()),
        ("custom format", 8, custom_format_oracle().encode_to_vec()),
        ("rich text payload", 9, reference(402)),
        ("comment storage", 10, reference(403)),
        (
            "import warning set",
            11,
            import_warning_oracle().encode_to_vec(),
        ),
        ("cell spec", 12, cell_spec_oracle().encode_to_vec()),
    ] {
        let mut duplicate = populated.clone();
        b(&mut duplicate, number, &payload);
        cases.push((
            match label {
                "string" => "duplicate optional string",
                "reference" => "duplicate optional reference",
                "formula" => "duplicate optional formula",
                "format" => "duplicate optional format",
                "custom format" => "duplicate optional custom format",
                "rich text payload" => "duplicate optional rich text payload",
                "comment storage" => "duplicate optional comment storage",
                "import warning set" => "duplicate optional import warning set",
                "cell spec" => "duplicate optional cell spec",
                _ => unreachable!(),
            },
            duplicate,
        ));
    }

    for number in [1_u32, 2] {
        let mut wrong_wire = Vec::new();
        b(&mut wrong_wire, number, &[]);
        if number == 1 {
            v(&mut wrong_wire, 2, 2);
        } else {
            v(&mut wrong_wire, 1, 1);
        }
        cases.push(("wrong required field wire", wrong_wire));
    }
    for number in [3_u32, 4, 5, 6, 8, 9, 10, 11, 12] {
        let mut wrong_wire = entry_minimal();
        v(&mut wrong_wire, number, 1);
        cases.push(("wrong optional bytes wire", wrong_wire));
    }

    let mut noncanonical_key = Vec::new();
    key(&mut noncanonical_key, 1, 0);
    noncanonical_key.extend_from_slice(&[0x81, 0x00]);
    v(&mut noncanonical_key, 2, 2);
    cases.push(("noncanonical key varint", noncanonical_key));
    let mut overflowing_refcount = Vec::new();
    v(&mut overflowing_refcount, 1, 1);
    v(&mut overflowing_refcount, 2, u64::from(u32::MAX) + 1);
    cases.push(("overflowing refcount", overflowing_refcount));
    let mut invalid_utf8 = entry_minimal();
    b(&mut invalid_utf8, 3, &[0xff]);
    cases.push(("invalid UTF-8 string", invalid_utf8));

    for number in [4_u32, 9, 10] {
        let mut zero = entry_minimal();
        b(&mut zero, number, &reference(0));
        cases.push(("zero selected reference", zero));
        let mut external = entry_minimal();
        b(&mut external, number, &external_reference(501));
        cases.push(("external selected reference", external));
        let mut malformed = entry_minimal();
        b(&mut malformed, number, &[0x80]);
        cases.push(("malformed selected reference", malformed));
    }
    for number in [5_u32, 6, 8, 11, 12] {
        let mut malformed = entry_minimal();
        b(&mut malformed, number, &[0x80]);
        cases.push(("malformed opaque payload", malformed));
        let mut wrong_wire = entry_minimal();
        b(&mut wrong_wire, number, &[0x0f]);
        cases.push(("invalid opaque payload wire", wrong_wire));
    }
    let mut truncated = populated.clone();
    truncated.pop();
    cases.push(("truncated entry", truncated));
    let mut unclosed_group = populated.clone();
    key(&mut unclosed_group, 90, 3);
    cases.push(("unclosed entry group", unclosed_group));
    let mut mismatched_group = populated.clone();
    key(&mut mismatched_group, 90, 3);
    key(&mut mismatched_group, 91, 4);
    cases.push(("mismatched entry group", mismatched_group));

    for (label, source) in cases {
        assert_invalid_entry(&source, label);
    }

    let mut deep = entry_minimal();
    unknown_groups_to_depth(&mut deep, 100, 6);
    let error = decode_table_data_list_entry(
        &deep,
        DecodeOptions::new(
            deep.len(),
            usize::MAX,
            usize::MAX,
            3,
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
fn list_segment_and_range_malformed_matrix_rejects_required_wire_varint_truncation_and_groups() {
    let valid = segment_minimal();
    let mut cases = Vec::<(&str, Vec<u8>)>::new();
    let mut missing_list_type = Vec::new();
    b(&mut missing_list_type, 2, &range_minimal());
    cases.push(("missing segment list type", missing_list_type));
    let mut missing_range = Vec::new();
    v(&mut missing_range, 1, 1);
    cases.push(("missing segment range", missing_range));
    let mut duplicate_list_type = valid.clone();
    v(&mut duplicate_list_type, 1, 2);
    cases.push(("duplicate segment list type", duplicate_list_type));
    let mut duplicate_range = valid.clone();
    b(&mut duplicate_range, 2, &range_minimal());
    cases.push(("duplicate segment range", duplicate_range));
    let mut wrong_list_type_wire = Vec::new();
    b(&mut wrong_list_type_wire, 1, &[]);
    b(&mut wrong_list_type_wire, 2, &range_minimal());
    cases.push(("wrong segment list type wire", wrong_list_type_wire));
    let mut wrong_range_wire = Vec::new();
    v(&mut wrong_range_wire, 1, 1);
    v(&mut wrong_range_wire, 2, 1);
    cases.push(("wrong segment range wire", wrong_range_wire));
    let mut malformed_range = Vec::new();
    v(&mut malformed_range, 1, 1);
    let mut range = Vec::new();
    v(&mut range, 1, 4);
    b(&mut malformed_range, 2, &range);
    cases.push(("missing range length", malformed_range));
    let mut duplicate_range_location = Vec::new();
    v(&mut duplicate_range_location, 1, 1);
    let mut range = Vec::new();
    v(&mut range, 1, 4);
    v(&mut range, 1, 5);
    v(&mut range, 2, 8);
    b(&mut duplicate_range_location, 2, &range);
    cases.push(("duplicate range location", duplicate_range_location));
    let mut duplicate_range_length = Vec::new();
    v(&mut duplicate_range_length, 1, 1);
    let mut range = Vec::new();
    v(&mut range, 1, 4);
    v(&mut range, 2, 8);
    v(&mut range, 2, 9);
    b(&mut duplicate_range_length, 2, &range);
    cases.push(("duplicate range length", duplicate_range_length));
    let mut wrong_range_location_wire = Vec::new();
    v(&mut wrong_range_location_wire, 1, 1);
    let mut range = Vec::new();
    b(&mut range, 1, &[]);
    v(&mut range, 2, 8);
    b(&mut wrong_range_location_wire, 2, &range);
    cases.push(("wrong range location wire", wrong_range_location_wire));
    let mut noncanonical_range = Vec::new();
    v(&mut noncanonical_range, 1, 1);
    let mut range = Vec::new();
    key(&mut range, 1, 0);
    range.extend_from_slice(&[0x84, 0x00]);
    v(&mut range, 2, 8);
    b(&mut noncanonical_range, 2, &range);
    cases.push(("noncanonical range location", noncanonical_range));
    let mut overflowing_range = Vec::new();
    v(&mut overflowing_range, 1, 1);
    let mut range = Vec::new();
    v(&mut range, 1, u64::from(u32::MAX) + 1);
    v(&mut range, 2, 8);
    b(&mut overflowing_range, 2, &range);
    cases.push(("overflowing range location", overflowing_range));
    let mut truncated = valid.clone();
    truncated.pop();
    cases.push(("truncated segment", truncated));
    let mut truncated_range = Vec::new();
    v(&mut truncated_range, 1, 1);
    b(&mut truncated_range, 2, &[0x0a]);
    cases.push(("truncated range", truncated_range));
    let mut unclosed_group = valid.clone();
    key(&mut unclosed_group, 90, 3);
    cases.push(("unclosed segment group", unclosed_group));
    let mut mismatched_group = valid.clone();
    key(&mut mismatched_group, 90, 3);
    key(&mut mismatched_group, 91, 4);
    cases.push(("mismatched segment group", mismatched_group));

    for (label, source) in cases {
        assert_invalid_segment(&source, label);
    }

    let mut deep = valid;
    unknown_groups_to_depth(&mut deep, 100, 6);
    let error = decode_table_data_list_segment(
        &deep,
        DecodeOptions::new(
            deep.len(),
            usize::MAX,
            usize::MAX,
            3,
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
