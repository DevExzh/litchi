use core::num::NonZeroU64;
use litchi_iwa_protos::buffa_package_metadata_media_generated::LitchiIwaPackageMetadataMediaProjection as projection;
use std::path::{Component, Path};

use super::{
    COMPONENT_DATA_REFERENCE_FIELD, COMPONENT_IDENTIFIER_FIELD, COMPONENT_LOCATOR_FIELD,
    COMPONENT_PREFERRED_LOCATOR_FIELD, ComponentDataReferenceSnapshot, ComponentSnapshot,
    DATA_DIGEST_FIELD, DATA_FILE_NAME_FIELD, DATA_IDENTIFIER_FIELD, DATA_MATERIALIZED_LENGTH_FIELD,
    DATA_PREFERRED_NAME_FIELD, DataInfoSnapshot, DecodeError, DecodeLimit, DecodeOptions,
    InvalidReason, OWNER_COUNT_FIELD, OWNER_OBJECT_IDENTIFIER_FIELD, OwnerSnapshot,
    PackageMetadataMediaVisitor, SHA1_DIGEST_BYTES, ScanState, WireField, bytes, decode_varint,
    fields, utf8, varint,
};

pub(super) fn parse_data_info(
    _source: &[u8],
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
    visitor: &mut dyn PackageMetadataMediaVisitor,
) -> Result<(), DecodeError> {
    if payload.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: payload.len(),
            maximum: options.max_message_bytes,
        }));
    }
    state.work(payload.len(), options)?;
    let mut identifier = None;
    let mut digest = None;
    let mut preferred_file_name = None;
    let mut file_name = None;
    let mut materialized_length = None;
    let mut unknown_fields = false;
    let mut document_resource_locator = false;
    let mut source_bookmark_data = false;
    let mut remote_url = false;
    let mut can_download = false;
    let mut download_priority = false;
    let mut attributes = false;
    let mut encryption_info = false;
    let mut last_mismatched_digest = false;
    let mut unmaterialized_ranges = false;
    let mut remote_data_length = false;
    let mut remote_data_has_package_storage = false;
    let mut upload_status = false;
    let mut remote_data_mtime = false;
    let mut pasteboard_external_file_path = false;
    for result in fields(payload) {
        let field = result?;
        state.field(field, options, 2)?;
        match field.number {
            DATA_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = varint(payload, field)?;
                if NonZeroU64::new(value).is_none() {
                    return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
                }
                identifier = Some(value);
            },
            DATA_DIGEST_FIELD => {
                if digest.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = bytes(payload, field)?;
                if value.len() > options.max_digest_bytes {
                    return Err(DecodeError::limited(DecodeLimit::DigestBytes {
                        observed: value.len(),
                        maximum: options.max_digest_bytes,
                    }));
                }
                if value.len() != SHA1_DIGEST_BYTES {
                    return Err(DecodeError::invalid(InvalidReason::InvalidDigest));
                }
                digest = Some(value);
            },
            DATA_PREFERRED_NAME_FIELD => {
                if preferred_file_name.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = utf8(payload, field)?;
                validate_required_name(value, options)?;
                preferred_file_name = Some(value);
            },
            DATA_FILE_NAME_FIELD => {
                if file_name.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = utf8(payload, field)?;
                validate_optional_name(value, options)?;
                file_name = Some(value);
            },
            DATA_MATERIALIZED_LENGTH_FIELD => {
                if materialized_length.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                materialized_length = Some(varint(payload, field)?);
            },
            5 | 7 | 99 => {
                if field.number == 99 && field.wire_type != 2 {
                    // Older native files occasionally carry an unrecognised
                    // field 99 shape.  Keep it inspectable as opaque source,
                    // while ensuring any selected mutation fails closed.
                    unknown_fields = true;
                    state.unknown()?;
                    continue;
                }
                let value = utf8(payload, field)?;
                let seen = match field.number {
                    5 => &mut document_resource_locator,
                    7 => &mut remote_url,
                    _ => &mut pasteboard_external_file_path,
                };
                if *seen {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                *seen = true;
                let _ = value;
            },
            6 | 12 => {
                let seen = if field.number == 6 {
                    &mut source_bookmark_data
                } else {
                    &mut last_mismatched_digest
                };
                if *seen {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                *seen = true;
                let _ = bytes(payload, field)?;
            },
            8 | 15 => {
                let seen = if field.number == 8 {
                    &mut can_download
                } else {
                    &mut remote_data_has_package_storage
                };
                if *seen {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                *seen = true;
                if varint(payload, field)? > 1 {
                    return Err(DecodeError::invalid(InvalidReason::UnsupportedField));
                }
            },
            9 | 16 => {
                let seen = if field.number == 9 {
                    &mut download_priority
                } else {
                    &mut upload_status
                };
                if *seen {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                *seen = true;
                let _ = varint(payload, field)?;
            },
            10 | 11 | 13 => {
                let seen = match field.number {
                    10 => &mut attributes,
                    11 => &mut encryption_info,
                    _ => &mut unmaterialized_ranges,
                };
                if *seen {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                *seen = true;
                let nested = bytes(payload, field)?;
                state.work(nested.len(), options)?;
                for nested_result in fields(nested) {
                    let nested_field = nested_result?;
                    state.field(nested_field, options, 3)?;
                }
            },
            14 => {
                if remote_data_length {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                remote_data_length = true;
                let _ = varint(payload, field)?;
            },
            17 => {
                if remote_data_mtime {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                remote_data_mtime = true;
                if field.wire_type != 1 || field.payload_end - field.payload_start != 8 {
                    return Err(DecodeError::invalid(InvalidReason::MalformedWire));
                }
            },
            _ => {
                unknown_fields = true;
                state.unknown()?;
            },
        }
    }
    let snapshot = DataInfoSnapshot {
        identifier: identifier
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        digest: digest.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        preferred_file_name: preferred_file_name
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        file_name,
        materialized_length,
        raw: payload,
        unknown_fields,
    };
    let view: projection::DataInfoArchiveLazyView<'_> =
        options
            .buffa()
            .decode_lazy_view(payload)
            .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    if view.identifier != snapshot.identifier
        || view.digest != snapshot.digest
        || view.preferred_file_name != snapshot.preferred_file_name
        || view.file_name != snapshot.file_name
        || view.materialized_length != snapshot.materialized_length
    {
        return Err(DecodeError::invalid(InvalidReason::Verification));
    }
    visitor.visit_data_info(snapshot)
}

pub(super) fn parse_component(
    source: &[u8],
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
    versioned: bool,
    visitor: &mut dyn PackageMetadataMediaVisitor,
) -> Result<(), DecodeError> {
    if payload.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: payload.len(),
            maximum: options.max_message_bytes,
        }));
    }
    state.work(payload.len(), options)?;
    let mut identifier = None;
    let mut preferred_locator = None;
    let mut locator = None;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
        state.field(field, options, 2)?;
        match field.number {
            COMPONENT_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = varint(payload, field)?;
                if NonZeroU64::new(value).is_none() {
                    return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
                }
                identifier = Some(value);
            },
            COMPONENT_PREFERRED_LOCATOR_FIELD => {
                if preferred_locator.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = utf8(payload, field)?;
                validate_required_name(value, options)?;
                preferred_locator = Some(value);
            },
            COMPONENT_LOCATOR_FIELD => {
                if locator.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = utf8(payload, field)?;
                validate_optional_name(value, options)?;
                locator = Some(value);
            },
            4 | 5 | 14 | 15 | 20 => validate_packed_varints(bytes(payload, field)?)?,
            6 | 7 | 11 | 13 | 18 => {
                let _ = bytes(payload, field)?;
            },
            10 | 17 | 19 => {
                let value = varint(payload, field)?;
                if value > 1 {
                    return Err(DecodeError::invalid(InvalidReason::UnsupportedField));
                }
            },
            12 | 16 | 21 => {
                let _ = varint(payload, field)?;
            },
            _ => {
                unknown_fields = true;
                state.unknown()?;
            },
        }
    }
    let component = ComponentSnapshot {
        identifier: identifier
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        preferred_locator: preferred_locator
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        locator,
        versioned,
        unknown_fields,
        raw: payload,
    };
    state.max_locator_bytes = state
        .max_locator_bytes
        .max(component.effective_locator().len());
    visitor.visit_component(component)?;

    // Revisit only field-7 payloads to stream their owner records.  No
    // generated repeated view or owned nested collection is created.
    for result in fields(payload) {
        let field = result?;
        if field.number == COMPONENT_DATA_REFERENCE_FIELD {
            parse_data_reference(
                source,
                field.payload(payload),
                options,
                state,
                component,
                visitor,
            )?;
        }
    }
    Ok(())
}

fn parse_data_reference(
    _source: &[u8],
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
    component: ComponentSnapshot<'_>,
    visitor: &mut dyn PackageMetadataMediaVisitor,
) -> Result<(), DecodeError> {
    if payload.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: payload.len(),
            maximum: options.max_message_bytes,
        }));
    }
    state.data_reference()?;
    state.work(payload.len(), options)?;
    let mut data_identifier = None;
    let mut owner_count = 0usize;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
        state.field(field, options, 3)?;
        match field.number {
            DATA_IDENTIFIER_FIELD => {
                if data_identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = varint(payload, field)?;
                if NonZeroU64::new(value).is_none() {
                    return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
                }
                data_identifier = Some(value);
            },
            OWNER_COUNT_FIELD => {
                let owner = bytes(payload, field)?;
                state.owner(options)?;
                let _ = parse_owner(owner, options, state)?;
                owner_count = owner_count
                    .checked_add(1)
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
            },
            _ => {
                unknown_fields = true;
                state.unknown()?;
            },
        }
    }
    let snapshot = ComponentDataReferenceSnapshot {
        data_identifier: data_identifier
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        owner_count,
        raw: payload,
        unknown_fields,
    };
    let view: projection::ComponentDataReferenceArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(payload)
        .map_err(|_error| DecodeError::invalid(InvalidReason::MalformedWire))?;
    if view.data_identifier != snapshot.data_identifier {
        return Err(DecodeError::invalid(InvalidReason::Verification));
    }
    visitor.visit_data_reference(component, snapshot)?;

    for result in fields(payload) {
        let field = result?;
        if field.number == OWNER_COUNT_FIELD {
            let owner_payload = field.payload(payload);
            let owner = parse_owner(owner_payload, options, state)?;
            visitor.visit_owner(component, snapshot, owner)?;
        }
    }
    Ok(())
}

fn parse_owner<'source>(
    payload: &'source [u8],
    options: DecodeOptions,
    state: &mut ScanState,
) -> Result<OwnerSnapshot<'source>, DecodeError> {
    if payload.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: payload.len(),
            maximum: options.max_message_bytes,
        }));
    }
    state.work(payload.len(), options)?;
    let mut object_identifier = None;
    let mut count = None;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
        state.field(field, options, 4)?;
        match field.number {
            OWNER_OBJECT_IDENTIFIER_FIELD => {
                if object_identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = varint(payload, field)?;
                if NonZeroU64::new(value).is_none() {
                    return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
                }
                object_identifier = Some(value);
            },
            OWNER_COUNT_FIELD => {
                if count.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = varint(payload, field)?;
                let value = u32::try_from(value)
                    .map_err(|_error| DecodeError::invalid(InvalidReason::InvalidIdentifier))?;
                if value == 0 {
                    return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
                }
                count = Some(value);
            },
            _ => {
                unknown_fields = true;
                state.unknown()?;
            },
        }
    }
    Ok(OwnerSnapshot {
        object_identifier: object_identifier
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        count: count.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        raw: payload,
        unknown_fields,
    })
}

#[derive(Debug, Clone, Copy)]
pub(super) struct ReferenceFacts {
    pub(super) identifier: u64,
    pub(super) deprecated_type: Option<i32>,
    pub(super) external: Option<bool>,
    pub(super) unknown_fields: bool,
}

fn canonical_int32(source: &[u8], field: WireField) -> Result<i32, DecodeError> {
    let value = varint(source, field)?;
    if value > i32::MAX as u64 && value < 0xffff_ffff_8000_0000 {
        return Err(DecodeError::invalid(InvalidReason::UnsupportedField));
    }
    Ok(value as i32)
}

pub(super) fn parse_reference_facts(
    payload: &[u8],
    options: DecodeOptions,
    state: &mut ScanState,
    depth: u32,
) -> Result<ReferenceFacts, DecodeError> {
    if payload.len() > options.max_message_bytes {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: payload.len(),
            maximum: options.max_message_bytes,
        }));
    }
    state.work(payload.len(), options)?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut external = None;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
        state.field(field, options, depth)?;
        match field.number {
            1 => {
                if identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = varint(payload, field)?;
                if NonZeroU64::new(value).is_none() {
                    return Err(DecodeError::invalid(InvalidReason::InvalidIdentifier));
                }
                identifier = Some(value);
            },
            2 => {
                if deprecated_type.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                deprecated_type = Some(canonical_int32(payload, field)?);
            },
            3 => {
                if external.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = varint(payload, field)?;
                if value > 1 {
                    return Err(DecodeError::invalid(InvalidReason::UnsupportedField));
                }
                external = Some(value == 1);
            },
            _ => {
                unknown_fields = true;
                state.unknown()?;
            },
        }
    }
    Ok(ReferenceFacts {
        identifier: identifier
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        deprecated_type,
        external,
        unknown_fields,
    })
}

pub(super) fn validate_packed_varints(payload: &[u8]) -> Result<(), DecodeError> {
    let mut offset = 0usize;
    while offset < payload.len() {
        let (_, end) = decode_varint(payload, offset)?;
        offset = end;
    }
    Ok(())
}

pub(super) fn validate_required_name(
    name: &str,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if name.is_empty() {
        return Err(DecodeError::invalid(InvalidReason::InvalidName));
    }
    validate_optional_name(name, options)
}

pub(super) fn validate_optional_name(
    name: &str,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if name.len() > options.max_name_bytes {
        return Err(DecodeError::limited(DecodeLimit::NameBytes {
            observed: name.len(),
            maximum: options.max_name_bytes,
        }));
    }
    let path = Path::new(name);
    if path.is_absolute()
        || name.contains(['\0', '\\'])
        || path
            .components()
            .any(|component| !matches!(component, Component::Normal(_)))
    {
        return Err(DecodeError::invalid(InvalidReason::InvalidName));
    }
    Ok(())
}
