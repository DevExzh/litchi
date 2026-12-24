use std::num::NonZeroU64;

use buffa::Message as _;

use super::{
    Budget, DecodeOptions, RewriteExecutionLimits, TableInfoLockWrite, TableInfoSnapshot,
    TableModelReference, WireResourceLimit, decode_table_info, decode_table_info_with_parent,
    decode_table_model_reference, prepare_table_info_lock_rewrite,
    prepare_table_info_lock_rewrite_with_fingerprint, rewrite_table_info_lock,
    table_info_source_fingerprint,
};
use litchi_iwa_protos::{tsd, tsp, tst};

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        source.len().max(1),
        source.len().saturating_mul(4).max(1),
        2,
    )
}

fn decode(source: &[u8]) -> Result<TableModelReference, super::DecodeError> {
    decode_table_model_reference(source, options(source))
}

fn decode_snapshot(source: &[u8]) -> Result<TableInfoSnapshot, super::DecodeError> {
    decode_table_info(source, options(source))
}

fn table_model_field(model: &[u8]) -> Vec<u8> {
    let mut output = vec![0x12, u8::try_from(model.len()).expect("small test payload")];
    output.extend_from_slice(model);
    output
}

fn table_info(model: &[u8]) -> Vec<u8> {
    [vec![0x0a, 0x00], table_model_field(model)].concat()
}

fn table_info_with_super(super_payload: &[u8]) -> Vec<u8> {
    let mut source = vec![
        0x0a,
        u8::try_from(super_payload.len()).expect("small test payload"),
    ];
    source.extend_from_slice(super_payload);
    source.extend(table_model_field(&[0x08, 0x2a]));
    source
}

fn length_field(number: u8, payload: &[u8]) -> Vec<u8> {
    let mut field = vec![
        number << 3 | 2,
        u8::try_from(payload.len()).expect("small test payload"),
    ];
    field.extend_from_slice(payload);
    field
}

fn table_info_with_parent(parent_payload: &[u8]) -> Vec<u8> {
    table_info_with_super(&length_field(2, parent_payload))
}

fn parent_options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
}

fn rewrite_options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::for_source(source)
        .with_max_message_bytes(source.len())
        .with_max_fields(source.len().saturating_mul(32).max(32))
        .with_max_work_bytes(source.len().saturating_mul(128).max(128))
        .with_max_output_bytes(source.len().saturating_add(64))
        .with_max_scratch_bytes(source.len().saturating_add(128))
}

#[test]
fn canonical_native_table_info_matches_the_strict_projection()
-> Result<(), Box<dyn std::error::Error>> {
    let source = tst::TableInfoArchive {
        super_: tsd::DrawableArchive::default(),
        table_model: tsp::Reference {
            identifier: 42,
            deprecated_type: Some(-7),
            deprecated_is_external: Some(false),
        },
        ..tst::TableInfoArchive::default()
    }
    .encode_to_vec();

    assert_eq!(
        decode(&source)?.identifier(),
        NonZeroU64::new(42).expect("non-zero test identifier")
    );
    Ok(())
}

#[test]
fn native_snapshot_matches_buffa_for_absent_false_and_true_drawable_locks()
-> Result<(), Box<dyn std::error::Error>> {
    for locked in [None, Some(false), Some(true)] {
        let source = tst::TableInfoArchive {
            super_: tsd::DrawableArchive {
                locked,
                ..Default::default()
            },
            table_model: tsp::Reference {
                identifier: 42,
                ..Default::default()
            },
            ..Default::default()
        }
        .encode_to_vec();
        let snapshot = decode_snapshot(&source)?;
        assert_eq!(
            snapshot.table_model().identifier(),
            NonZeroU64::new(42).expect("non-zero test identifier")
        );
        assert_eq!(snapshot.locked(), locked);
    }
    Ok(())
}

#[test]
fn parent_projection_is_opt_in_and_keeps_unselected_parent_opaque() {
    // The ordinary lock/model path must not force or validate the nested
    // parent reference. This duplicate therefore remains opaque there,
    // while the ownership path rejects it before lazy projection.
    let duplicate_identifier = [0x08, 0x2a, 0x08, 0x2b];
    let source = table_info_with_parent(&duplicate_identifier);

    let ordinary = decode_table_info(&source, parent_options(&source))
        .expect("ordinary TableInfo projection keeps parent opaque");
    assert_eq!(ordinary.parent(), None);

    let error = decode_table_info_with_parent(&source, parent_options(&source))
        .expect_err("selected parent rejects duplicate identifier");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );
}

#[test]
fn parent_projection_preserves_omission_and_projects_nonzero_identifier()
-> Result<(), Box<dyn std::error::Error>> {
    let absent = table_info_with_super(&[]);
    assert_eq!(
        decode_table_info_with_parent(&absent, parent_options(&absent))?.parent(),
        None
    );

    let reference = tsp::Reference {
        identifier: 99,
        deprecated_type: Some(-7),
        deprecated_is_external: Some(false),
    }
    .encode_to_vec();
    let source = table_info_with_parent(&reference);
    let snapshot = decode_table_info_with_parent(&source, parent_options(&source))?;
    assert_eq!(snapshot.parent(), NonZeroU64::new(99));
    assert_eq!(
        snapshot.table_model().identifier(),
        NonZeroU64::new(42).unwrap()
    );
    Ok(())
}

#[test]
fn parent_projection_qualifies_selected_edge_and_nested_reference() {
    let valid_parent = [0x08, 0x2a];

    let duplicate_parent = [
        length_field(2, &valid_parent),
        length_field(2, &valid_parent),
    ]
    .concat();
    let duplicate_parent_source = table_info_with_super(&duplicate_parent);
    let error = decode_table_info_with_parent(
        &duplicate_parent_source,
        parent_options(&duplicate_parent_source),
    )
    .expect_err("duplicate parent edge");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSD.DrawableArchive.parent")
    );

    for (parent, expected) in [
        (&[0x10, 0x01][..], Some("TSP.Reference.identifier")),
        (&[0x08, 0x00][..], None),
    ] {
        let error = decode_table_info_with_parent(
            &table_info_with_parent(parent),
            parent_options(&table_info_with_parent(parent)),
        )
        .expect_err("invalid selected parent reference");
        if let Some(field) = expected {
            assert_eq!(error.missing_required_field(), Some(field));
        } else {
            assert_eq!(
                error.zero_identifier_field(),
                Some("TSP.Reference.identifier")
            );
        }
    }

    let duplicate_type = [0x08, 0x2a, 0x10, 0x01, 0x10, 0x02];
    let error = decode_table_info_with_parent(
        &table_info_with_parent(&duplicate_type),
        parent_options(&table_info_with_parent(&duplicate_type)),
    )
    .expect_err("duplicate known nested reference field");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.deprecated_type")
    );

    let noncanonical_type = [0x08, 0x2a, 0x10, 0x80, 0x80, 0x80, 0x80, 0x08];
    let error = decode_table_info_with_parent(
        &table_info_with_parent(&noncanonical_type),
        parent_options(&table_info_with_parent(&noncanonical_type)),
    )
    .expect_err("noncanonical nested int32");
    assert_eq!(
        error.noncanonical_reason(),
        Some("int32 scalar is not sign-extended")
    );

    let nonboolean_external = [0x08, 0x2a, 0x18, 0x02];
    let error = decode_table_info_with_parent(
        &table_info_with_parent(&nonboolean_external),
        parent_options(&table_info_with_parent(&nonboolean_external)),
    )
    .expect_err("noncanonical nested bool");
    assert_eq!(
        error.noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );

    let external_parent = [0x08, 0x2a, 0x18, 0x01];
    let external_source = table_info_with_parent(&external_parent);
    let error = decode_table_info_with_parent(&external_source, parent_options(&external_source))
        .expect_err("external nested reference is not a local parent");
    assert_eq!(
        error.nonlocal_reference_field(),
        Some("TSP.Reference.deprecated_is_external")
    );
}

#[test]
fn parent_projection_scans_only_local_super_edge() {
    // A parent-looking payload under an unrelated TableInfo field is
    // preservation-owned and must not become the selected body owner.
    let nested = [0x08, 0x2a];
    let mut source = table_info_with_super(&[]);
    source.extend(length_field(3, &length_field(2, &nested)));
    let snapshot = decode_table_info_with_parent(&source, parent_options(&source))
        .expect("unrelated envelope remains opaque");
    assert_eq!(snapshot.parent(), None);
}

#[test]
fn parent_projection_charges_selected_nested_reference_budget() {
    let parent = [0x08, 0x2a];
    let super_payload = length_field(2, &parent);
    let source = table_info_with_super(&super_payload);
    let exact_work =
        2 * (source.len() + super_payload.len() + parent.len() + 2 + super_payload.len());
    let exact = DecodeOptions::new(source.len(), 5, exact_work, 2);
    assert!(decode_table_info_with_parent(&source, exact).is_ok());

    let one_under_fields = DecodeOptions::new(source.len(), 4, exact_work, 2);
    assert!(decode_table_info_with_parent(&source, one_under_fields).is_err());

    let one_under_work = DecodeOptions::new(source.len(), 5, exact_work - 1, 2);
    assert!(decode_table_info_with_parent(&source, one_under_work).is_err());
}

#[test]
fn unselected_drawable_and_table_info_metadata_remain_opaque()
-> Result<(), Box<dyn std::error::Error>> {
    let source = [
        0x0a, 0x02, 0x18, 0x7f, // unselected DrawableArchive metadata
        0x12, 0x02, 0x08, 0x2a, // selected table-model reference
        0x1a, 0x01, 0xff, // opaque editing_state metadata
    ];
    assert_eq!(
        decode(&source)?.identifier(),
        NonZeroU64::new(42).expect("non-zero test identifier")
    );
    Ok(())
}

#[test]
fn required_and_unique_table_model_identifier_are_enforced() {
    let error = decode(&[]).expect_err("missing drawable super envelope");
    assert_eq!(
        error.missing_required_field(),
        Some("TST.TableInfoArchive.super")
    );

    let error = decode(&[0x0a, 0x00]).expect_err("missing model reference");
    assert_eq!(
        error.missing_required_field(),
        Some("TST.TableInfoArchive.table_model")
    );

    let error = decode(&table_info(&[])).expect_err("missing nested identifier");
    assert_eq!(
        error.missing_required_field(),
        Some("TSP.Reference.identifier")
    );

    let duplicate_model = [
        vec![0x0a, 0x00],
        table_model_field(&[0x08, 0x01]),
        table_model_field(&[0x08, 0x02]),
    ]
    .concat();
    let error = decode(&duplicate_model).expect_err("duplicate model reference");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TST.TableInfoArchive.table_model")
    );

    let error =
        decode(&table_info(&[0x08, 0x01, 0x08, 0x02])).expect_err("duplicate nested identifier");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TSP.Reference.identifier")
    );

    let duplicate_super = [
        vec![0x0a, 0x00],
        vec![0x0a, 0x00],
        table_model_field(&[0x08, 0x01]),
    ]
    .concat();
    let error = decode(&duplicate_super).expect_err("duplicate drawable super envelope");
    assert_eq!(
        error.duplicate_singular_field(),
        Some("TST.TableInfoArchive.super")
    );
}

#[test]
fn wrong_wire_zero_and_malformed_selected_fields_are_rejected() {
    let root_wrong_wire = [0x0a, 0x00, 0x10, 0x2a];
    assert!(decode(&root_wrong_wire).is_err());

    let super_wrong_wire = [0x08, 0x00, 0x12, 0x02, 0x08, 0x2a];
    assert!(decode(&super_wrong_wire).is_err());

    let nested_wrong_wire = table_info(&[0x0a, 0x00]);
    assert!(decode(&nested_wrong_wire).is_err());

    let error = decode(&table_info(&[0x08, 0x00])).expect_err("zero identifier");
    assert_eq!(
        error.zero_identifier_field(),
        Some("TSP.Reference.identifier")
    );

    let malformed = [0x0a, 0x00, 0x12, 0x01, 0x08];
    assert!(decode(&malformed).is_err());

    let duplicate_lock = [
        0x0a, 0x04, 0x28, 0x00, 0x28, 0x01, // duplicate DrawableArchive.locked
        0x12, 0x02, 0x08, 0x2a,
    ];
    assert_eq!(
        decode(&duplicate_lock)
            .expect_err("duplicate drawable lock")
            .duplicate_singular_field(),
        Some("TSD.DrawableArchive.locked")
    );

    let wrong_lock_wire = [0x0a, 0x02, 0x2a, 0x00, 0x12, 0x02, 0x08, 0x2a];
    assert!(decode(&wrong_lock_wire).is_err());

    let nonboolean_lock = [0x0a, 0x02, 0x28, 0x02, 0x12, 0x02, 0x08, 0x2a];
    assert_eq!(
        decode(&nonboolean_lock)
            .expect_err("non-boolean drawable lock")
            .noncanonical_reason(),
        Some("bool scalar is not zero or one")
    );
}

#[test]
fn noncanonical_selected_and_opaque_framing_is_rejected() {
    let overlong_super_length = [0x0a, 0x80, 0x00, 0x12, 0x02, 0x08, 0x2a];
    assert_eq!(
        decode(&overlong_super_length)
            .expect_err("overlong drawable super length")
            .noncanonical_reason(),
        Some("length-delimited size")
    );

    let overlong_key = [0x0a, 0x00, 0x92, 0x00, 0x02, 0x08, 0x2a];
    assert_eq!(
        decode(&overlong_key)
            .expect_err("overlong root key")
            .noncanonical_reason(),
        Some("protobuf field key")
    );

    let overlong_length = [0x0a, 0x00, 0x12, 0x82, 0x00, 0x08, 0x2a];
    assert_eq!(
        decode(&overlong_length)
            .expect_err("overlong nested length")
            .noncanonical_reason(),
        Some("length-delimited size")
    );

    let overlong_identifier = table_info(&[0x08, 0xaa, 0x00]);
    assert_eq!(
        decode(&overlong_identifier)
            .expect_err("overlong identifier")
            .noncanonical_reason(),
        Some("protobuf varint value")
    );

    let noncanonical_opaque = [0x0a, 0x00, 0x18, 0x81, 0x00, 0x12, 0x02, 0x08, 0x2a];
    assert_eq!(
        decode(&noncanonical_opaque)
            .expect_err("noncanonical opaque metadata")
            .noncanonical_reason(),
        Some("protobuf varint value")
    );

    let noncanonical_lock = [0x0a, 0x03, 0x28, 0x81, 0x00, 0x12, 0x02, 0x08, 0x2a];
    assert_eq!(
        decode(&noncanonical_lock)
            .expect_err("noncanonical drawable lock")
            .noncanonical_reason(),
        Some("protobuf varint value")
    );
}

#[test]
fn canonical_unknown_wire_forms_remain_opaque_and_source_owned() {
    let source = [
        0x0a, 0x16, // DrawableArchive.super
        0x08, 0x07, // unknown varint
        0x11, 0, 1, 2, 3, 4, 5, 6, 7, // unknown fixed64
        0x1a, 0x02, 0xaa, 0xbb, // unknown length-delimited bytes
        0x25, 9, 8, 7, 6, // unknown fixed32
        0x28, 0x01, // selected locked=true
        0x12, 0x08, // TableModelReference
        0x08, 0x2a, // selected identifier=42
        0x10, 0x09, // unknown varint in the nested reference
        0x1b, 0x08, 0x0b, 0x1c, // unknown group in the nested reference
        0x98, 0x06, 0x01, // root unknown varint
        0xa1, 0x06, 0, 1, 2, 3, 4, 5, 6, 7, // root unknown fixed64
        0xaa, 0x06, 0x01, 0xff, // root unknown bytes
        0xb5, 0x06, 0, 1, 2, 3, // root unknown fixed32
        0xbb, 0x06, 0x08, 0x01, 0xbc, 0x06, // root unknown group
    ];
    let before = source;

    let snapshot = decode_table_info(
        &source,
        DecodeOptions::new(source.len(), 32, source.len() * 4, 3),
    )
    .expect("canonical unknown fields remain opaque");
    assert_eq!(
        snapshot.table_model().identifier(),
        NonZeroU64::new(42).expect("non-zero test identifier")
    );
    assert_eq!(snapshot.locked(), Some(true));
    assert_eq!(
        source, before,
        "projection must not rewrite caller-owned bytes"
    );
}

#[test]
fn malformed_unknown_groups_and_nested_noncanonical_values_fail_closed() {
    let malformed_groups: [&[u8]; 3] = [
        &[0x0a, 0x01, 0x0b, 0x12, 0x02, 0x08, 0x01],
        &[0x0a, 0x03, 0x0b, 0x08, 0x01, 0x12, 0x02, 0x08, 0x01],
        &[0x0a, 0x03, 0x0b, 0x0c, 0x0c, 0x12, 0x02, 0x08, 0x01],
    ];
    for source in malformed_groups {
        assert!(
            decode(source).is_err(),
            "malformed unknown group: {source:?}"
        );
    }

    let nested_noncanonical = [
        0x0a, 0x03, 0x08, 0x81, 0x00, // noncanonical unknown nested varint
        0x12, 0x02, 0x08, 0x01,
    ];
    assert_eq!(
        decode(&nested_noncanonical)
            .expect_err("noncanonical nested unknown value")
            .noncanonical_reason(),
        Some("protobuf varint value")
    );
}

#[test]
fn nested_unknown_fields_consume_field_and_work_budgets() -> Result<(), Box<dyn std::error::Error>>
{
    let source = [
        0x0a, 0x02, 0x08, 0x01, // one nested unknown field in super
        0x12, 0x04, 0x08, 0x2a, 0x10, 0x09, // identifier + nested unknown
    ];
    // Root has two fields and the selected nested messages have three
    // fields total, for five strict visits. Message work is charged for
    // the root and both selected nested payloads: 2 * (10 + 2 + 4).
    let exact = DecodeOptions::new(source.len(), 5, 32, 2);
    assert_eq!(
        decode_table_model_reference(&source, exact)?
            .identifier()
            .get(),
        42
    );

    assert_eq!(
        decode_table_model_reference(&source, DecodeOptions::new(source.len(), 4, 32, 2))
            .expect_err("nested field cap")
            .field_limit_values(),
        Some((5, 4))
    );
    assert_eq!(
        decode_table_model_reference(&source, DecodeOptions::new(source.len(), 5, 31, 2))
            .expect_err("nested work cap")
            .work_limit_values(),
        Some((32, 31))
    );
    Ok(())
}

#[test]
fn exact_boundary_limits_are_accepted_and_one_less_is_rejected()
-> Result<(), Box<dyn std::error::Error>> {
    let source = [0x0a, 0x00, 0x12, 0x02, 0x08, 0x01];
    let exact = DecodeOptions::new(source.len(), 3, 16, 2);
    assert_eq!(
        decode_table_model_reference(&source, exact)?.identifier(),
        NonZeroU64::new(1).expect("non-zero test identifier")
    );
    assert_eq!(
        decode_table_model_reference(&source, DecodeOptions::new(source.len() - 1, 3, 16, 2))
            .expect_err("byte cap")
            .wire_resource_limit(),
        Some(WireResourceLimit::Bytes {
            observed: Some(source.len()),
            maximum: Some(source.len() - 1),
        })
    );
    assert_eq!(
        decode_table_model_reference(&source, DecodeOptions::new(source.len(), 2, 16, 2))
            .expect_err("field cap")
            .field_limit_values(),
        Some((3, 2))
    );
    assert_eq!(
        decode_table_model_reference(&source, DecodeOptions::new(source.len(), 3, 15, 2))
            .expect_err("work cap")
            .work_limit_values(),
        Some((16, 15))
    );
    assert_eq!(
        decode_table_model_reference(&source, DecodeOptions::new(source.len(), 3, 16, 0))
            .expect_err("zero nesting cap")
            .wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: Some(0),
            maximum: Some(64),
        })
    );
    Ok(())
}

#[test]
fn budget_charge_overflow_is_a_typed_limit() {
    let mut budget = Budget::new(DecodeOptions::new(1, usize::MAX, 1, 2));
    budget.fields = usize::MAX;
    let error = budget
        .charge_field()
        .expect_err("field addition must not saturate");
    assert_eq!(error.field_limit_values(), Some((usize::MAX, usize::MAX)));

    let mut budget = Budget::new(DecodeOptions::new(1, 1, usize::MAX, 2));
    budget.work_bytes = usize::MAX - 1;
    let error = budget
        .charge_message(1)
        .expect_err("work addition must not saturate");
    assert_eq!(error.work_limit_values(), Some((usize::MAX, usize::MAX)));

    let mut budget = Budget::new(DecodeOptions::new(1, 1, usize::MAX, 2));
    let error = budget
        .charge_message(usize::MAX)
        .expect_err("work multiplication must not saturate");
    assert_eq!(error.work_limit_values(), Some((usize::MAX, usize::MAX)));
}

#[test]
fn exhausted_nested_wire_depth_has_a_typed_error() {
    let source = [
        0x0a, 0x02, 0x0b, 0x0c, // one unknown group in DrawableArchive
        0x12, 0x02, 0x08, 0x01,
    ];
    assert_eq!(
        decode_table_info(
            &source,
            DecodeOptions::new(source.len(), source.len(), source.len() * 4, 1),
        )
        .expect_err("nested wire depth")
        .wire_resource_limit(),
        Some(WireResourceLimit::Nesting {
            observed: None,
            maximum: Some(1),
        })
    );
}

#[test]
fn structural_wire_failures_never_panic() {
    let malformed: [&[u8]; 6] = [
        &[0x80],
        &[0x00],
        &[0x0f],
        &[0x12, 0x02, 0x08],
        &[0x0b],
        &[
            0x08, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x80, 0x02,
        ],
    ];
    for source in malformed {
        assert!(decode(source).is_err());
    }
}

#[test]
fn prepared_lock_rewrite_preserves_absent_false_and_true_states()
-> Result<(), Box<dyn std::error::Error>> {
    let absent = table_info(&[0x08, 0x2a]);
    let explicit_false = table_info_with_super(&[0x28, 0x00]);
    let explicit_true = table_info_with_super(&[0x28, 0x01]);

    // Semantic unlocked writes preserve a missing lock field, while an
    // explicit source false remains explicit.  The changed directions
    // use only the canonical one-byte bool representation.
    let cases = [
        (&absent, false, false),
        (&absent, true, true),
        (&explicit_false, false, false),
        (&explicit_false, true, true),
        (&explicit_true, false, true),
        (&explicit_true, true, false),
    ];
    for (source, locked, changed) in cases {
        let options = rewrite_options(source);
        let prepared =
            prepare_table_info_lock_rewrite(source, TableInfoLockWrite::new(locked), options)?;
        assert_eq!(prepared.prepare_report().changed(), changed);
        let output = prepared
            .execute(prepared.execution_requirements().exact())?
            .into_bytes();
        let snapshot = decode_snapshot(&output)?;
        let expected = if source.as_slice() == absent.as_slice() && !locked {
            None
        } else {
            Some(locked)
        };
        assert_eq!(snapshot.locked(), expected);
        if !changed {
            assert_eq!(output, *source);
        }
    }

    let removed = rewrite_table_info_lock(
        &explicit_false,
        TableInfoLockWrite::explicit(None),
        rewrite_options(&explicit_false),
    )?;
    assert_eq!(decode_snapshot(&removed)?.locked(), None);
    Ok(())
}

#[test]
fn prepared_lock_rewrite_retains_unknown_framing_and_supports_fingerprint()
-> Result<(), Box<dyn std::error::Error>> {
    let source = [
        0x0a, 0x08, // DrawableArchive.super
        0x08, 0x07, // unknown varint
        0x1b, 0x08, 0x0b, 0x1c, // balanced unknown group
        0x28, 0x01, // selected locked=true
        0x12, 0x02, 0x08, 0x2a, // required table model reference
        0x1a, 0x01, 0xff, // opaque root bytes
        0x2d, 0x01, 0x02, 0x03, 0x04, // opaque root fixed32
    ];
    let fingerprint = table_info_source_fingerprint(&source);
    let prepared = prepare_table_info_lock_rewrite_with_fingerprint(
        &source,
        fingerprint,
        TableInfoLockWrite::new(false),
        rewrite_options(&source),
    )?;
    assert_eq!(prepared.source_fingerprint(), fingerprint);
    let output = prepared
        .execute(prepared.execution_requirements().exact())?
        .into_bytes();
    assert!(
        output
            .windows(6)
            .any(|window| { window == [0x08, 0x07, 0x1b, 0x08, 0x0b, 0x1c] })
    );
    assert!(output.windows(3).any(|window| window == [0x1a, 0x01, 0xff]));
    assert_eq!(decode_snapshot(&output)?.locked(), Some(false));

    let stale = prepare_table_info_lock_rewrite(
        &source,
        TableInfoLockWrite::new(true).expecting_fingerprint(fingerprint ^ 1),
        rewrite_options(&source),
    )
    .expect_err("stale source fingerprint");
    assert!(stale.is_fingerprint_mismatch());
    Ok(())
}

#[test]
fn prepared_lock_rewrite_rejects_malformed_sources_before_output()
-> Result<(), Box<dyn std::error::Error>> {
    let malformed: [&[u8]; 5] = [
        // duplicate selected lock field
        &[0x0a, 0x04, 0x28, 0x00, 0x28, 0x01, 0x12, 0x02, 0x08, 0x2a],
        // selected lock has the wrong wire type
        &[0x0a, 0x02, 0x2a, 0x00, 0x12, 0x02, 0x08, 0x2a],
        // selected lock has a non-canonical varint value
        &[0x0a, 0x03, 0x28, 0x81, 0x00, 0x12, 0x02, 0x08, 0x2a],
        // unbalanced unknown group inside the selected envelope
        &[0x0a, 0x01, 0x0b, 0x12, 0x02, 0x08, 0x2a],
        // missing required model reference
        &[0x0a, 0x00],
    ];
    for source in malformed {
        assert!(
            prepare_table_info_lock_rewrite(
                source,
                TableInfoLockWrite::new(true),
                rewrite_options(source),
            )
            .is_err(),
            "malformed source was admitted: {source:?}"
        );
    }
    Ok(())
}

#[test]
fn prepared_lock_rewrite_enforces_each_execution_limit_at_max_minus_one()
-> Result<(), Box<dyn std::error::Error>> {
    let source = table_info(&[0x08, 0x2a]);
    let options = rewrite_options(&source);
    let baseline =
        prepare_table_info_lock_rewrite(&source, TableInfoLockWrite::new(true), options)?;
    let requirements = baseline.execution_requirements();
    assert!(requirements.input_bytes() > 0);
    assert!(requirements.output_bytes() > 0);
    assert!(requirements.fields() > 0);
    assert!(requirements.work_bytes() > 0);
    assert!(requirements.max_depth() > 0);
    assert!(requirements.allocations() > 0);
    assert!(requirements.retained_bytes() > 0);
    assert!(requirements.scratch_bytes() > 0);

    let input_error =
        prepare_table_info_lock_rewrite(&source, TableInfoLockWrite::new(true), options)?
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_input_bytes(requirements.input_bytes() - 1),
            )
            .expect_err("input ceiling");
    assert!(input_error.wire_resource_limit().is_some());

    let output_error =
        prepare_table_info_lock_rewrite(&source, TableInfoLockWrite::new(true), options)?
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_output_bytes(requirements.output_bytes() - 1),
            )
            .expect_err("output ceiling");
    assert_eq!(
        output_error.output_limit_values(),
        Some((requirements.output_bytes(), requirements.output_bytes() - 1))
    );

    let field_error =
        prepare_table_info_lock_rewrite(&source, TableInfoLockWrite::new(true), options)?
            .execute(
                RewriteExecutionLimits::exact(requirements).with_fields(requirements.fields() - 1),
            )
            .expect_err("field ceiling");
    assert!(field_error.field_limit_values().is_some());

    let work_error =
        prepare_table_info_lock_rewrite(&source, TableInfoLockWrite::new(true), options)?
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_work_bytes(requirements.work_bytes() - 1),
            )
            .expect_err("work ceiling");
    assert!(work_error.work_limit_values().is_some());

    let nesting_error =
        prepare_table_info_lock_rewrite(&source, TableInfoLockWrite::new(true), options)?
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_max_depth(requirements.max_depth() - 1),
            )
            .expect_err("nesting ceiling");
    assert!(nesting_error.wire_resource_limit().is_some());

    let allocation_error =
        prepare_table_info_lock_rewrite(&source, TableInfoLockWrite::new(true), options)?
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_allocations(requirements.allocations() - 1),
            )
            .expect_err("allocation ceiling");
    assert!(allocation_error.allocation_limit_values().is_some());

    let retained_error =
        prepare_table_info_lock_rewrite(&source, TableInfoLockWrite::new(true), options)?
            .execute(
                RewriteExecutionLimits::exact(requirements)
                    .with_retained_bytes(requirements.retained_bytes() - 1),
            )
            .expect_err("retained ceiling");
    assert!(retained_error.retained_limit_values().is_some());

    let scratch_error = baseline
        .execute(
            RewriteExecutionLimits::exact(requirements)
                .with_scratch_bytes(requirements.scratch_bytes() - 1),
        )
        .expect_err("scratch ceiling");
    assert!(scratch_error.scratch_limit_values().is_some());
    Ok(())
}
