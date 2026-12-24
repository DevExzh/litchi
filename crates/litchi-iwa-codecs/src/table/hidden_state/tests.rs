use super::*;

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        source.len().saturating_mul(2).max(1),
        source.len().saturating_mul(32).max(64),
        source.len().saturating_mul(128).max(128),
        16,
        128,
    )
    .with_max_allocations(4_096)
    .with_max_retained_bytes(source.len().saturating_mul(8).max(1))
    .with_max_scratch_bytes(source.len().saturating_mul(128).max(1))
}

fn field(number: u32, payload: &[u8]) -> Vec<u8> {
    let mut out = Vec::new();
    emit_length_delimited(number, payload, &mut out);
    out
}

fn varint_field(number: u32, value: u64) -> Vec<u8> {
    let mut out = Vec::new();
    emit_varint_field(number, value, &mut out);
    out
}

fn fixed64_field(number: u32, value: u64) -> Vec<u8> {
    let mut out = Vec::new();
    encode_varint((u64::from(number) << 3) | 1, &mut out);
    out.extend_from_slice(&value.to_le_bytes());
    out
}

fn uuid(lower: u64, upper: u64) -> Vec<u8> {
    canonical_uuid(UuidSnapshot::new(lower, upper)).expect("uuid")
}

fn table_model_source() -> Vec<u8> {
    let mut source = field(TABLE_MODEL_TABLE_ID_FIELD, b"table");
    source.extend_from_slice(&field(TABLE_MODEL_TABLE_STYLE_FIELD, &[]));
    source.extend_from_slice(&field(TABLE_MODEL_BASE_DATA_STORE_FIELD, &[]));
    source.extend_from_slice(&varint_field(TABLE_MODEL_ROWS_FIELD, 4));
    source.extend_from_slice(&varint_field(TABLE_MODEL_COLUMNS_FIELD, 3));
    source.extend_from_slice(&field(TABLE_MODEL_TABLE_NAME_FIELD, b"name"));
    source.extend_from_slice(&fixed64_field(TABLE_MODEL_DEFAULT_ROW_HEIGHT_FIELD, 1));
    source.extend_from_slice(&fixed64_field(TABLE_MODEL_DEFAULT_COLUMN_WIDTH_FIELD, 2));
    for number in [
        TABLE_MODEL_BODY_CELL_STYLE_FIELD,
        TABLE_MODEL_HEADER_ROW_STYLE_FIELD,
        TABLE_MODEL_HEADER_COLUMN_STYLE_FIELD,
        TABLE_MODEL_FOOTER_ROW_STYLE_FIELD,
        TABLE_MODEL_BODY_TEXT_STYLE_FIELD,
        TABLE_MODEL_HEADER_ROW_TEXT_STYLE_FIELD,
        TABLE_MODEL_HEADER_COLUMN_TEXT_STYLE_FIELD,
        TABLE_MODEL_FOOTER_ROW_TEXT_STYLE_FIELD,
    ] {
        source.extend_from_slice(&field(number, &[]));
    }
    source
}

fn table_info_source(reference: ReferenceSnapshot) -> Vec<u8> {
    let mut source = field(TABLE_INFO_SUPER_FIELD, &[]);
    let payload = canonical_reference(reference).expect("reference");
    source.extend_from_slice(&field(TABLE_INFO_MODEL_FIELD, &payload));
    source
}

#[test]
fn unknown_groups_and_overlong_unknown_scalars_survive_owner_rewrite() {
    let state =
        RowOrColumnStateSnapshot::new(UuidSnapshot::new(10, 20)).with_user_hidden(Some(true));
    let extent =
        HiddenStateExtentSnapshot::new(UuidSnapshot::new(11, 20), AxisDirection::Row, [state])
            .expect("extent");
    let column =
        HiddenStateExtentSnapshot::new(UuidSnapshot::new(12, 20), AxisDirection::Column, [])
            .expect("extent");
    let hidden = HiddenStatesSnapshot::new(UuidSnapshot::new(13, 20), column, extent);
    let owner = HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(14, 20), [hidden]).expect("owner");
    let mut source = canonical_owner(&owner).expect("owner");
    source.extend_from_slice(&[0x98, 0x06, 0x80, 0x00]); // unknown field 211, overlong zero
    source.extend_from_slice(&[0x9b, 0x06, 0x98, 0x06, 0x80, 0x00, 0x9c, 0x06]);
    let decoded = decode_hidden_states_owner(&source, options(&source)).expect("decode");
    let output = rewrite_hidden_states_owner(&source, &decoded, options(&source)).expect("rewrite");
    assert!(output.bytes().ends_with(&[
        0x98, 0x06, 0x80, 0x00, 0x9b, 0x06, 0x98, 0x06, 0x80, 0x00, 0x9c, 0x06
    ]));
    assert_eq!(
        decode_hidden_states_owner(output.bytes(), options(output.bytes())).expect("readback"),
        decoded
    );
}

#[test]
fn nested_unknown_groups_consume_one_recursion_level_each() {
    // field 10 start-group, field 11 start/end-group, field 10
    // end-group.  Calling `skip_group` with the same depth for field 11
    // would incorrectly accept this chain under a two-level ceiling.
    let source = [0x53, 0x5b, 0x5c, 0x54];
    let options = DecodeOptions::new(64, 64, 64, 1_024, 2, 64);
    let mut budget = Budget::new(options);
    let error = scan_fields(&source, options, &mut budget, 1)
        .expect_err("nested groups must consume the recursion budget");
    assert_eq!(
        error.resource_limit(),
        Some(DecodeLimit::Nesting {
            observed: 3,
            maximum: 2,
        })
    );
}

#[test]
fn duplicate_and_wrong_wire_selected_fields_are_rejected() {
    let uid = uuid(1, 2);
    let mut source = field(OWNER_UID_FIELD, &uid);
    source.extend_from_slice(&field(OWNER_UID_FIELD, &uid));
    let error = decode_hidden_states_owner(&source, options(&source)).expect_err("duplicate");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TST.HiddenStatesOwnerArchive.owner_uid"),
        "{error:?}"
    );
    let wrong = [0x08, 0x01];
    assert!(decode_hidden_states_owner(&wrong, options(&wrong)).is_err());
}

#[test]
fn unchanged_selected_spans_and_explicit_false_are_preserved() {
    let mut source = field(EXTENT_UID_FIELD, &uuid(7, 8));
    // Unknown fields deliberately surround the explicit false flag. They
    // are not decoded into the semantic snapshot and must retain their
    // original position and bytes across an identity rewrite.
    source.extend_from_slice(&[0x90, 0x03, 0x80, 0x00]);
    source.extend_from_slice(&[0x30, 0x00]);
    source.extend_from_slice(&[0x18, 0x00]);
    source.extend_from_slice(&[0x9a, 0x03, 0x01, 0xaa]);

    let (decoded, _) = decode_hidden_state_extent_with_report(&source, options(&source))
        .expect("extent with explicit false must decode");
    assert_eq!(decoded.needs_to_update_filter_set_for_import(), Some(false));
    let output = rewrite_hidden_state_extent(&source, &decoded, options(&source))
        .expect("identity rewrite must succeed");
    assert_eq!(output.bytes(), source.as_slice());
}

#[test]
fn noncanonical_selected_scalar_is_rejected() {
    let mut source = field(EXTENT_UID_FIELD, &uuid(7, 8));
    source.extend_from_slice(&[0x30, 0x80, 0x00]);
    source.extend_from_slice(&[0x18, 0x00]);
    let error = decode_hidden_state_extent(&source, options(&source))
        .expect_err("overlong selected bool must be rejected");
    assert_eq!(
        error.noncanonical_reason(),
        Some("protobuf varint value"),
        "{error:?}"
    );
}

#[test]
fn changed_uuid_keeps_nested_unknown_wire_bytes() {
    let mut old_uuid = varint_field(UUID_LOWER_FIELD, 7);
    old_uuid.extend_from_slice(&[0x49, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08]); // unknown fixed64
    old_uuid.extend_from_slice(&varint_field(UUID_UPPER_FIELD, 8));
    old_uuid.extend_from_slice(&[0x52, 0x01, 0xaa]); // unknown bytes
    old_uuid.extend_from_slice(&[0x5b, 0x60, 0x01, 0x5c]); // unknown group

    let mut source = field(EXTENT_UID_FIELD, &old_uuid);
    source.extend_from_slice(&[0x30, 0x00, 0x18, 0x00]);
    let decoded = decode_hidden_state_extent(&source, options(&source)).expect("extent");
    let desired =
        HiddenStateExtentSnapshot::new(UuidSnapshot::new(17, 18), AxisDirection::Column, [])
            .expect("desired extent");
    let output = rewrite_hidden_state_extent(&source, &desired, options(&source))
        .expect("changed UUID rewrite");

    assert_ne!(output.bytes(), source.as_slice());
    assert!(
        output
            .bytes()
            .windows(9)
            .any(|window| { window == [0x49, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08] })
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| window == [0x52, 0x01, 0xaa])
    );
    assert!(
        output
            .bytes()
            .windows(4)
            .any(|window| window == [0x5b, 0x60, 0x01, 0x5c])
    );
    assert_eq!(
        decode_hidden_state_extent(output.bytes(), options(output.bytes()))
            .expect("rewritten extent"),
        desired
    );
    assert_eq!(decoded.needs_to_update_filter_set_for_import(), Some(false));
}

#[test]
fn filter_set_offsets_are_strictly_projected_and_type_bounded() {
    let mut source = varint_field(FILTER_SET_TYPE_FIELD, 1);
    source.extend_from_slice(&varint_field(FILTER_SET_OFFSETS_FIELD, 7));
    source.extend_from_slice(&varint_field(FILTER_SET_OFFSETS_FIELD, 11));
    source.extend_from_slice(&varint_field(FILTER_SET_ENABLED_FIELD, 0));
    let decoded = decode_filter_set(&source, options(&source)).expect("filter-set");
    assert_eq!(decoded.filter_type(), Some(1));
    assert_eq!(decoded.filter_offsets(), &[7, 11]);
    assert_eq!(decoded.is_enabled(), Some(false));

    let invalid_type = varint_field(FILTER_SET_TYPE_FIELD, 2);
    assert!(decode_filter_set(&invalid_type, options(&invalid_type)).is_err());
}

#[test]
fn packed_filter_set_offsets_match_unpacked_values() {
    let mut packed = Vec::new();
    encode_varint(7, &mut packed);
    encode_varint(300, &mut packed);
    encode_varint(u32::MAX as u64, &mut packed);
    let mut source = field(FILTER_SET_OFFSETS_FIELD, &packed);
    source.extend_from_slice(&varint_field(FILTER_SET_OFFSETS_FIELD, 11));

    let decoded = decode_filter_set(&source, options(&source)).expect("packed filter-set");
    assert_eq!(decoded.filter_offsets(), &[7, 300, u32::MAX, 11]);
}

#[test]
fn packed_filter_set_offsets_require_canonical_elements() {
    let source = field(FILTER_SET_OFFSETS_FIELD, &[0x80, 0x00]);
    let error = decode_filter_set(&source, options(&source))
        .expect_err("overlong packed offset must be rejected");
    assert_eq!(
        error.noncanonical_reason(),
        Some("packed filter offset varint"),
        "{error:?}"
    );
}

fn exact_encode_options(report: DecodeReport) -> DecodeOptions {
    DecodeOptions::new(
        report.output_bytes().max(1),
        report.output_bytes().max(1),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.states(),
    )
    .with_max_allocations(report.allocations())
    .with_max_retained_bytes(report.retained_bytes())
    .with_max_scratch_bytes(report.scratch_bytes())
}

#[test]
fn canonical_formula_owner_constructor_round_trips_at_exact_limits() {
    let owner_id = CfuuidSnapshot::new(Some(vec![0x11; MAX_CFUUID_BYTES]), [None; 4]);
    let desired = HiddenStateFormulaOwnerSnapshot::new(Some(owner_id), Some(true));
    let generous = DecodeOptions::new(256, 256, 256, 4_096, 8, 32)
        .with_max_allocations(256)
        .with_max_retained_bytes(4_096)
        .with_max_scratch_bytes(4_096);
    let output = encode_hidden_state_formula_owner(&desired, generous).expect("encode");
    assert_eq!(
        decode_hidden_state_formula_owner(output.bytes(), exact_encode_options(output.report()))
            .expect("readback"),
        desired
    );

    let report = output.report();
    assert_eq!(report.input_bytes(), 0);
    assert_eq!(report.output_bytes(), output.bytes().len());
    assert_eq!(report.max_depth(), 2);
    assert_eq!(report.states(), 0);
    assert_eq!(
        measure_hidden_state_formula_owner(&desired, generous).expect("measure"),
        report
    );
    assert!(encode_hidden_state_formula_owner(&desired, exact_encode_options(report)).is_ok());

    for limited in [
        exact_encode_options(report).with_max_output_bytes(report.output_bytes() - 1),
        exact_encode_options(report).with_max_fields(report.fields() - 1),
        exact_encode_options(report).with_max_work_bytes(report.work_bytes() - 1),
        exact_encode_options(report).with_recursion_limit(report.max_depth() - 1),
        exact_encode_options(report).with_max_allocations(report.allocations() - 1),
        exact_encode_options(report).with_max_retained_bytes(report.retained_bytes() - 1),
        exact_encode_options(report).with_max_scratch_bytes(report.scratch_bytes() - 1),
    ] {
        assert!(
            encode_hidden_state_formula_owner(&desired, limited)
                .expect_err("one-under limit")
                .resource_limit()
                .is_some()
        );
    }
}

#[test]
fn canonical_filter_set_constructor_round_trips_and_bounds_offsets() {
    let desired = FilterSetSnapshot::new(Some(1), Some(false), Some(true), [7, 300, u32::MAX])
        .expect("filter-set");
    let generous = DecodeOptions::new(256, 256, 256, 4_096, 4, 32)
        .with_max_allocations(256)
        .with_max_retained_bytes(4_096)
        .with_max_scratch_bytes(4_096);
    let output = encode_filter_set(&desired, generous).expect("encode");
    assert_eq!(
        decode_filter_set(output.bytes(), exact_encode_options(output.report())).expect("readback"),
        desired
    );

    let report = output.report();
    assert_eq!(report.input_bytes(), 0);
    assert_eq!(report.output_bytes(), output.bytes().len());
    assert_eq!(report.max_depth(), 1);
    assert_eq!(report.states(), 3);
    assert_eq!(
        measure_filter_set(&desired, generous).expect("measure"),
        report
    );
    assert!(encode_filter_set(&desired, exact_encode_options(report)).is_ok());

    for limited in [
        exact_encode_options(report).with_max_output_bytes(report.output_bytes() - 1),
        exact_encode_options(report).with_max_fields(report.fields() - 1),
        exact_encode_options(report).with_max_work_bytes(report.work_bytes() - 1),
        exact_encode_options(report).with_recursion_limit(report.max_depth() - 1),
        exact_encode_options(report).with_max_states(report.states() - 1),
        exact_encode_options(report).with_max_allocations(report.allocations() - 1),
        exact_encode_options(report).with_max_retained_bytes(report.retained_bytes() - 1),
        exact_encode_options(report).with_max_scratch_bytes(report.scratch_bytes() - 1),
    ] {
        assert!(
            encode_filter_set(&desired, limited)
                .expect_err("one-under limit")
                .resource_limit()
                .is_some()
        );
    }
    assert!(matches!(
        encode_filter_set(
            &FilterSetSnapshot {
                filter_type: Some(2),
                is_enabled: None,
                needs_formula_rewrite_for_import: None,
                filter_offsets: Vec::new(),
            },
            generous,
        ),
        Err(error) if error.resource_limit().is_none()
    ));
}

#[test]
fn canonical_formula_owner_rejects_inconsistent_cfuuid_forms() {
    let desired = HiddenStateFormulaOwnerSnapshot::new(
        Some(CfuuidSnapshot::new(
            Some(vec![0; 15]),
            [Some(1), None, None, None],
        )),
        None,
    );
    let error = encode_hidden_state_formula_owner(
        &desired,
        DecodeOptions::new(256, 256, 256, 4_096, 8, 32),
    )
    .expect_err("partial CFUUID words must be rejected");
    assert!(error.to_string().contains("CFUUID"));
}

#[test]
fn formula_owner_dependencies_preserve_empty_envelope_presence() {
    let mut base = field(FORMULA_OWNER_UID_FIELD, &uuid(1, 2));
    base.extend_from_slice(&varint_field(FORMULA_OWNER_INTERNAL_ID_FIELD, 7));

    for field_number in [4, 5, 6, 7, 8, 9, 10, 13, 14, 15, 16] {
        let mut source = base.clone();
        source.extend_from_slice(&field(field_number, &[]));
        let decoded =
            decode_formula_owner_dependencies(&source, options(&source)).unwrap_or_else(|error| {
                panic!("empty dependency envelope field {field_number} must decode: {error}")
            });
        assert!(
            decoded.has_dependencies(),
            "field {field_number} presence must be retained"
        );
    }

    let decoded = decode_formula_owner_dependencies(&base, options(&base))
        .expect("identity-only dependency object");
    assert!(!decoded.has_dependencies());
}

#[test]
fn desired_hidden_states_reject_axis_direction_mismatch_before_execution() {
    let source = canonical_owner(
        &HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(14, 20), []).expect("empty owner"),
    )
    .expect("owner");
    let state = RowOrColumnStateSnapshot::new(UuidSnapshot::new(10, 20));
    let wrong_column =
        HiddenStateExtentSnapshot::new(UuidSnapshot::new(11, 20), AxisDirection::Row, [state])
            .expect("extent");
    let row = HiddenStateExtentSnapshot::new(UuidSnapshot::new(12, 20), AxisDirection::Row, [])
        .expect("extent");
    let hidden = HiddenStatesSnapshot::new(UuidSnapshot::new(13, 20), wrong_column, row);
    let desired =
        HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(14, 20), [hidden]).expect("owner");
    let error = prepare_hidden_states_owner_rewrite(&source, &desired, options(&source))
        .expect_err("mismatched axis should fail during preparation");
    assert_eq!(
        error.to_string(),
        "invalid Pages hidden-state graph hidden-state extent direction does not match axis"
    );
}

#[test]
fn int32_rejects_non_sign_extended_ten_byte_values() {
    let source = varint_field(FILTER_SET_TYPE_FIELD, 0xffff_ffff_0000_0000);
    let error = decode_filter_set(&source, options(&source))
        .expect_err("non-sign-extended int32 must be rejected");
    assert_eq!(
        error.noncanonical_reason(),
        Some("int32 scalar is not sign-extended"),
        "{error:?}"
    );

    let valid_negative = varint_field(FILTER_SET_TYPE_FIELD, 0xffff_ffff_8000_0000);
    assert_eq!(decode_int32_checked(0xffff_ffff_8000_0000), Ok(i32::MIN));
    assert!(decode_filter_set(&valid_negative, options(&valid_negative)).is_err());
}

#[test]
fn owner_rewrite_rejects_index_allocations_before_planning() {
    let state = RowOrColumnStateSnapshot::new(UuidSnapshot::new(10, 20));
    let extent =
        HiddenStateExtentSnapshot::new(UuidSnapshot::new(11, 20), AxisDirection::Row, [state])
            .expect("extent");
    let column =
        HiddenStateExtentSnapshot::new(UuidSnapshot::new(12, 20), AxisDirection::Column, [])
            .expect("extent");
    let hidden = HiddenStatesSnapshot::new(UuidSnapshot::new(13, 20), column, extent);
    let owner = HiddenStatesOwnerSnapshot::new(UuidSnapshot::new(14, 20), [hidden]).expect("owner");
    let source = canonical_owner(&owner).expect("owner");
    let accounting = account_desired(&RewriteDesired::HiddenStatesOwner(owner.clone()))
        .expect("owner accounting");
    let preflight_allocations = accounting
        .allocations
        .checked_add(accounting.match_allocations)
        .and_then(|value| value.checked_add(8))
        .expect("fixture accounting");
    validate_desired_accounting(
        accounting,
        options(&source).with_max_allocations(preflight_allocations),
    )
    .expect("the inclusive pre-plan allocation maximum must be accepted");
    let preflight_error = validate_desired_accounting(
        accounting,
        options(&source).with_max_allocations(preflight_allocations - 1),
    )
    .expect_err("one below the pre-plan allocation maximum must be rejected");
    assert!(matches!(
        preflight_error.resource_limit(),
        Some(DecodeLimit::Allocations {
            observed,
            maximum,
        }) if observed == preflight_allocations && maximum + 1 == preflight_allocations
    ));

    let error = prepare_hidden_states_owner_rewrite(
        &source,
        &owner,
        options(&source).with_max_allocations(0),
    )
    .expect_err("index storage must be budgeted before planning");

    assert!(matches!(
        error.resource_limit(),
        Some(DecodeLimit::Allocations {
            observed,
            maximum: 0,
        }) if observed > 0
    ));
}

#[test]
fn public_snapshot_debug_is_content_free() {
    let uuid = UuidSnapshot::new(0xfeed_face_dead_beef, 0x0123_4567_89ab_cdef);
    let reference = ReferenceSnapshot::new(NonZeroU64::new(0x7654_3210).expect("nonzero"));
    let row = RowOrColumnStateSnapshot::new(uuid).with_user_hidden(Some(true));
    let extent = HiddenStateExtentSnapshot::new(uuid, AxisDirection::Row, [row])
        .expect("extent")
        .with_filter_set(Some(reference));
    let hidden = HiddenStatesSnapshot::new(uuid, extent.clone(), extent.clone());
    let owner = HiddenStatesOwnerSnapshot::new(uuid, [hidden]).expect("owner");
    let table_info = TableInfoSnapshot::new(reference)
        .with_hidden_states_uuid(Some(uuid))
        .with_view_column_row_uids(Some(reference));
    let table_model = TableModelSnapshot::new(123, 456).with_hidden_states_owner(Some(owner));

    for debug in [
        format!("{uuid:?}"),
        format!("{reference:?}"),
        format!("{row:?}"),
        format!("{extent:?}"),
        format!("{table_info:?}"),
        format!("{table_model:?}"),
    ] {
        assert!(!debug.contains("feed"));
        assert!(!debug.contains("dead"));
        assert!(!debug.contains("7654"));
        assert!(!debug.contains("123"));
    }
}
#[cfg(test)]
mod requirements_tests;
