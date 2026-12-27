use buffa::{LazyMessageView as _, Message as _};

#[test]
fn generated_messages_round_trip_without_runtime_names() -> Result<(), buffa::DecodeError> {
    let input = super::tsp::ArchiveInfo {
        identifier: Some(42),
        message_infos: Vec::new(),
        should_merge: Some(true),
    };
    let encoded = input.encode_to_vec();
    assert_eq!(encoded, [8, 42, 24, 1]);
    let decoded = super::tsp::ArchiveInfo::decode_from_slice(encoded.as_slice())?;
    assert_eq!(decoded, input);
    Ok(())
}

#[test]
fn required_messages_merge_packed_and_unpacked_fragments() -> Result<(), buffa::DecodeError> {
    let mut info = super::tsp::FieldInfo::default();
    assert_eq!(info.encode_to_vec(), [10, 0]);
    // Two occurrences of path, an unknown enum value, and a later path fragment.
    info.merge_from_slice(&[10, 2, 8, 1, 10, 4, 10, 2, 2, 3, 16, 99])?;
    info.merge_from_slice(&[10, 2, 8, 4])?;
    assert_eq!(info.path.path, [1, 2, 3, 4]);
    assert_eq!(info.r#type, Some(99));
    assert_eq!(info.r#type(), super::tsp::field_info::Type::Value);
    assert_eq!(info.encode_to_vec(), [10, 6, 10, 4, 1, 2, 3, 4, 16, 99]);
    Ok(())
}

#[test]
fn malformed_packed_values_cannot_read_the_next_field() {
    assert!(super::tsp::FieldPath::decode_from_slice(&[10, 1, 128, 8, 1]).is_err());
    assert!(super::tsp::FieldPath::decode_from_slice(&[10, 2, 1]).is_err());
}

#[test]
fn buffa_archive_info_matches_native_wire_format() -> Result<(), Box<dyn std::error::Error>> {
    let input = super::tsp::ArchiveInfo {
        identifier: Some(42),
        message_infos: Vec::new(),
        should_merge: Some(true),
    };
    let native_encoded = input.encode_to_vec();

    let buffa_decoded =
        super::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::ArchiveInfo::decode_from_slice(&native_encoded)?;
    assert_eq!(buffa_decoded.identifier, input.identifier);
    assert!(buffa_decoded.message_infos.is_empty());
    assert_eq!(buffa_decoded.should_merge, input.should_merge);

    let buffa_encoded = buffa_decoded.try_encode_to_vec()?;
    let native_decoded = super::tsp::ArchiveInfo::decode_from_slice(buffa_encoded.as_slice())?;
    assert_eq!(native_decoded, input);
    Ok(())
}

#[test]
fn buffa_archive_info_lazy_view_round_trips() -> Result<(), Box<dyn std::error::Error>> {
    let input = super::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::ArchiveInfo {
        identifier: Some(42),
        message_infos: vec![super::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::MessageInfo {
            r#type: 7,
            length: 11,
            ..Default::default()
        }],
        should_merge: Some(true),
        ..Default::default()
    };
    let encoded = input.try_encode_to_vec()?;
    let lazy: super::buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection::ArchiveInfoLazyView<'_> =
        buffa::DecodeOptions::new().decode_lazy_view(&encoded)?;

    assert_eq!(lazy.message_infos.len(), 1);
    let message_info_view = lazy.message_infos.try_get(0)?;
    assert_eq!(
        message_info_view.map(|view| (view.r#type, view.length)),
        Some((7, 11))
    );
    assert_eq!(lazy.to_owned_message()?, input);
    assert_eq!(lazy.try_encode_to_vec()?, encoded);
    Ok(())
}
