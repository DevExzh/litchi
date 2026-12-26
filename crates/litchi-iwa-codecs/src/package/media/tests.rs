use super::*;

fn varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = (value & 0x7f) as u8;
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

fn varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    varint(output, u64::from(number) << 3);
    varint(output, value);
}

fn bytes_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) {
    varint(output, (u64::from(number) << 3) | 2);
    varint(
        output,
        u64::try_from(payload.len()).expect("test payload fits in a varint"),
    );
    output.extend_from_slice(payload);
}

fn data_info(identifier: u64, seed: u8) -> Vec<u8> {
    let digest = [seed; SHA1_DIGEST_BYTES];
    let mut payload = Vec::new();
    varint_field(&mut payload, DATA_IDENTIFIER_FIELD, identifier);
    bytes_field(&mut payload, DATA_DIGEST_FIELD, &digest);
    bytes_field(&mut payload, DATA_PREFERRED_NAME_FIELD, b"clip.m4a");
    payload
}

fn source() -> Vec<u8> {
    let mut source = Vec::new();
    varint_field(&mut source, ROOT_LAST_IDENTIFIER_FIELD, 10);
    let record = data_info(1, 0x10);
    bytes_field(&mut source, ROOT_DATA_INFO_FIELD, &record);
    source
}

fn source_with_owner(count: u32, owner_unknown: bool) -> Vec<u8> {
    let mut owner = Vec::new();
    varint_field(&mut owner, OWNER_OBJECT_IDENTIFIER_FIELD, 77);
    varint_field(&mut owner, OWNER_COUNT_FIELD, u64::from(count));
    if owner_unknown {
        varint_field(&mut owner, 99, 1);
    }

    let mut reference = Vec::new();
    varint_field(&mut reference, DATA_IDENTIFIER_FIELD, 1);
    bytes_field(&mut reference, OWNER_COUNT_FIELD, &owner);

    let mut component = Vec::new();
    varint_field(&mut component, COMPONENT_IDENTIFIER_FIELD, 9);
    bytes_field(
        &mut component,
        COMPONENT_PREFERRED_LOCATOR_FIELD,
        b"Document",
    );
    bytes_field(&mut component, COMPONENT_DATA_REFERENCE_FIELD, &reference);

    let mut source = source();
    bytes_field(&mut source, ROOT_COMPONENT_FIELD, &component);
    source
}

#[test]
fn strict_scan_rejects_noncanonical_varints() {
    let source = [0x08, 0x80, 0x00];
    let error = inspect_package_metadata_media(&source, DecodeOptions::for_source(&source))
        .expect_err("overlong root identifier must be rejected");
    assert_eq!(error.invalid_reason(), Some(InvalidReason::MalformedWire));
}

#[test]
fn native_legacy_data_info_allows_explicit_empty_optional_name_and_missing_length() {
    let digest = [0x42; SHA1_DIGEST_BYTES];
    let mut record = Vec::new();
    varint_field(&mut record, DATA_IDENTIFIER_FIELD, 7);
    bytes_field(&mut record, DATA_DIGEST_FIELD, &digest);
    bytes_field(&mut record, DATA_PREFERRED_NAME_FIELD, b"native.jpg");
    bytes_field(&mut record, DATA_FILE_NAME_FIELD, b"");
    varint_field(&mut record, 99, 1);

    let mut source = Vec::new();
    varint_field(&mut source, ROOT_LAST_IDENTIFIER_FIELD, 10);
    bytes_field(&mut source, ROOT_DATA_INFO_FIELD, &record);

    let report = inspect_package_metadata_media(&source, DecodeOptions::for_source(&source))
        .expect("unselected native legacy DataInfo remains inspectable");
    assert_eq!(report.data_records(), 1);
    assert_eq!(
        report.unknown_records(),
        1,
        "a legacy field 99 wire shape remains opaque"
    );
}

#[test]
fn data_info_lifecycle_round_trips_without_reencoding_source() {
    let source = source();
    let digest = [0x20; SHA1_DIGEST_BYTES];
    let additions = [DataInfoAddition::new(2, &digest, "new.m4a")];
    let added = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&additions, &[], &[], &[]),
        DecodeOptions::for_source(&source),
    )
    .expect("canonical DataInfo addition");
    assert!(added.bytes().starts_with(&source));
    assert_eq!(
        inspect_package_metadata_media(added.bytes(), DecodeOptions::for_source(added.bytes()),)
            .expect("added source remains canonical")
            .data_records(),
        2
    );

    let removals = [DataInfoRemoval::new(2)];
    let restored = rewrite_package_metadata_media(
        added.bytes(),
        MediaRewriteBatch::new(&[], &removals, &[], &[]),
        DecodeOptions::for_source(added.bytes()),
    )
    .expect("exact DataInfo removal");
    assert_eq!(restored.bytes(), source.as_slice());
}

#[test]
fn owner_count_transition_is_exact_reversible_and_width_safe() {
    let source = source_with_owner(127, false);
    let selector = ComponentSelector::new(9, "Document");
    let forward = [DataReferenceOwnerCountUpdate::new(
        selector, 1, 77, 127, 128,
    )];
    let changed = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::empty().with_owner_count_updates(&forward),
        DecodeOptions::for_source(&source).with_max_output_bytes(source.len() + 2),
    )
    .expect("count transition grows nested varint lengths safely");
    assert_eq!(changed.report().owner_updates(), 1);
    let facts =
        owner_matches(changed.bytes(), selector, 1, 77).expect("rewritten owner remains canonical");
    assert_eq!(facts.owner_count, 128);

    let inverse = [DataReferenceOwnerCountUpdate::new(
        selector, 1, 77, 128, 127,
    )];
    let restored = rewrite_package_metadata_media(
        changed.bytes(),
        MediaRewriteBatch::empty().with_owner_updates(&inverse),
        DecodeOptions::for_source(changed.bytes()),
    )
    .expect("inverse count transition");
    assert_eq!(restored.bytes(), source.as_slice());
}

#[test]
fn owner_count_transition_rejects_stale_zero_unknown_and_conflicting_requests() {
    let source = source_with_owner(2, false);
    let selector = ComponentSelector::new(9, "Document");
    for update in [
        DataReferenceOwnerCountUpdate::new(selector, 1, 77, 3, 1),
        DataReferenceOwnerCountUpdate::new(selector, 1, 77, 2, 0),
        DataReferenceOwnerCountUpdate::new(selector, 1, 77, 0, 1),
    ] {
        let error = rewrite_package_metadata_media(
            &source,
            MediaRewriteBatch::empty().with_owner_updates(std::slice::from_ref(&update)),
            DecodeOptions::for_source(&source),
        )
        .expect_err("invalid compare-and-set request must be atomic");
        assert!(matches!(
            error.invalid_reason(),
            Some(InvalidReason::ExistingOwnerCollision | InvalidReason::InvalidIdentifier)
        ));
    }

    let unknown_source = source_with_owner(2, true);
    let update = [DataReferenceOwnerCountUpdate::new(selector, 1, 77, 2, 1)];
    let error = rewrite_package_metadata_media(
        &unknown_source,
        MediaRewriteBatch::empty().with_owner_updates(&update),
        DecodeOptions::for_source(&unknown_source),
    )
    .expect_err("unknown selected owner fields must fail closed");
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::UnknownSelectedRecord)
    );

    let removal = [DataReferenceOwnerRemoval::new(selector, 1, 77, 2)];
    let error = rewrite_package_metadata_media(
        &source,
        MediaRewriteBatch::new(&[], &[], &[], &removal).with_owner_updates(&update),
        DecodeOptions::for_source(&source),
    )
    .expect_err("one owner cannot be removed and updated together");
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DuplicateOperation)
    );
}
