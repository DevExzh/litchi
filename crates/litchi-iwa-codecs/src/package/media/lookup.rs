use core::num::NonZeroU64;

use super::{
    COMPONENT_DATA_REFERENCE_FIELD, COMPONENT_IDENTIFIER_FIELD, COMPONENT_LOCATOR_FIELD,
    COMPONENT_PREFERRED_LOCATOR_FIELD, ComponentSelector, ComponentSnapshot, DATA_DIGEST_FIELD,
    DATA_FILE_NAME_FIELD, DATA_IDENTIFIER_FIELD, DATA_MATERIALIZED_LENGTH_FIELD,
    DATA_PREFERRED_NAME_FIELD, DataInfoSnapshot, DataReferenceOwnerRemoval, DecodeError,
    DecodeOptions, InvalidReason, NoopVisitor, OWNER_COUNT_FIELD, OWNER_OBJECT_IDENTIFIER_FIELD,
    OwnerSnapshot, ROOT_COMPONENT_FIELD, ROOT_DATA_INFO_FIELD, ROOT_VERSIONED_COMPONENT_FIELD,
    RewriteError, ScanState, bytes, fields, map_decode, next_field, parse_data_info, utf8,
    validate_nonzero, validate_packed_varints, varint,
};

pub(super) fn operation_component_matches(
    source: &[u8],
    selector: ComponentSelector<'_>,
    _options: DecodeOptions,
) -> Result<(usize, bool), RewriteError> {
    validate_nonzero(selector.identifier)?;
    let mut count = 0usize;
    let mut unknown = false;
    let mut versioned_match = false;
    let mut offset = 0usize;
    while let Some(field) = next_field(source, offset).map_err(map_decode)? {
        offset = field.end;
        if field.number != ROOT_COMPONENT_FIELD && field.number != ROOT_VERSIONED_COMPONENT_FIELD {
            continue;
        }
        let component = component_facts(
            field.payload(source),
            field.number == ROOT_VERSIONED_COMPONENT_FIELD,
        )
        .map_err(map_decode)?;
        if component.identifier == selector.identifier
            && component.effective_locator() == selector.locator
        {
            if component.is_versioned() {
                versioned_match = true;
                continue;
            }
            count = count
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            unknown |= component.has_unknown_fields();
        }
    }
    if count == 0 && versioned_match {
        return Err(RewriteError::invalid(InvalidReason::VersionedComponent));
    }
    if count > 1 {
        return Err(RewriteError::invalid(InvalidReason::ComponentAmbiguous));
    }
    Ok((count, unknown))
}

pub(super) fn component_facts<'source>(
    payload: &'source [u8],
    versioned: bool,
) -> Result<ComponentSnapshot<'source>, DecodeError> {
    let mut identifier = None;
    let mut preferred_locator = None;
    let mut locator = None;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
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
                preferred_locator = Some(utf8(payload, field)?);
            },
            COMPONENT_LOCATOR_FIELD => {
                if locator.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                locator = Some(utf8(payload, field)?);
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
            _ => unknown_fields = true,
        }
    }
    Ok(ComponentSnapshot {
        identifier: identifier
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        preferred_locator: preferred_locator
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        locator,
        versioned,
        unknown_fields,
        raw: payload,
    })
}

pub(super) fn data_info_matches(
    source: &[u8],
    identifier: u64,
    options: DecodeOptions,
) -> Result<(usize, bool), RewriteError> {
    let mut count = 0usize;
    let mut unknown = false;
    let mut offset = 0usize;
    while let Some(field) = next_field(source, offset).map_err(map_decode)? {
        offset = field.end;
        if field.number != ROOT_DATA_INFO_FIELD {
            continue;
        }
        let mut state = ScanState::new(source, options).map_err(map_decode)?;
        let mut visitor = NoopVisitor;
        parse_data_info(
            source,
            field.payload(source),
            options,
            &mut state,
            &mut visitor,
        )
        .map_err(map_decode)?;
        let snapshot = data_info_facts(field.payload(source)).map_err(map_decode)?;
        if snapshot.identifier() == identifier {
            count = count
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            unknown |= snapshot.has_unknown_fields();
        }
    }
    Ok((count, unknown))
}

/// Locate one DataInfo after the strict source pass.  This helper deliberately
/// returns a borrowed snapshot rather than materializing an input-width map;
/// duplicate identity is rejected as soon as a second match is observed.
pub(super) fn selected_data_info<'source>(
    source: &'source [u8],
    identifier: u64,
    options: DecodeOptions,
) -> Result<DataInfoSnapshot<'source>, RewriteError> {
    let mut selected = None;
    let mut offset = 0usize;
    while let Some(field) = next_field(source, offset).map_err(map_decode)? {
        offset = field.end;
        if field.number != ROOT_DATA_INFO_FIELD {
            continue;
        }
        let mut state = ScanState::new(source, options).map_err(map_decode)?;
        let mut visitor = NoopVisitor;
        parse_data_info(
            source,
            field.payload(source),
            options,
            &mut state,
            &mut visitor,
        )
        .map_err(map_decode)?;
        let snapshot = data_info_facts(field.payload(source)).map_err(map_decode)?;
        if snapshot.identifier() != identifier {
            continue;
        }
        if selected.replace(snapshot).is_some() {
            return Err(RewriteError::invalid(InvalidReason::DuplicateDataInfo));
        }
    }
    selected.ok_or_else(|| RewriteError::invalid(InvalidReason::DataInfoNotFound))
}

pub(super) fn data_info_facts<'source>(
    payload: &'source [u8],
) -> Result<DataInfoSnapshot<'source>, DecodeError> {
    let mut identifier = None;
    let mut digest = None;
    let mut preferred_file_name = None;
    let mut file_name = None;
    let mut materialized_length = None;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
        match field.number {
            DATA_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                identifier = Some(varint(payload, field)?);
            },
            DATA_DIGEST_FIELD => {
                if digest.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                digest = Some(bytes(payload, field)?);
            },
            DATA_PREFERRED_NAME_FIELD => {
                if preferred_file_name.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                preferred_file_name = Some(utf8(payload, field)?);
            },
            DATA_FILE_NAME_FIELD => {
                if file_name.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                file_name = Some(utf8(payload, field)?);
            },
            DATA_MATERIALIZED_LENGTH_FIELD => {
                if materialized_length.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                materialized_length = Some(varint(payload, field)?);
            },
            5..=17 => {},
            99 if field.wire_type == 2 => {},
            99 => unknown_fields = true,
            _ => unknown_fields = true,
        }
    }
    Ok(DataInfoSnapshot {
        identifier: identifier
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        digest: digest.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        preferred_file_name: preferred_file_name
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        file_name,
        materialized_length,
        raw: payload,
        unknown_fields,
    })
}

#[derive(Debug, Clone, Copy, Default)]
pub(super) struct OwnerMatchFacts {
    pub(super) components: usize,
    pub(super) component_unknown: bool,
    pub(super) parents: usize,
    pub(super) parent_unknown: bool,
    pub(super) owners: usize,
    pub(super) owner_count: usize,
    parent_owner_count: usize,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct DataReferenceFacts {
    pub(super) data_identifier: u64,
    owners: usize,
    unknown_fields: bool,
}

pub(super) fn data_reference_facts(payload: &[u8]) -> Result<DataReferenceFacts, DecodeError> {
    let mut data_identifier = None;
    let mut owners = 0usize;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
        match field.number {
            DATA_IDENTIFIER_FIELD => {
                if data_identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                data_identifier = Some(varint(payload, field)?);
            },
            OWNER_COUNT_FIELD => {
                owners = owners
                    .checked_add(1)
                    .ok_or_else(|| DecodeError::invalid(InvalidReason::MalformedWire))?;
                let owner = owner_facts(field.payload(payload))?;
                // A parent rewrite would have to understand every selected
                // owner envelope.  Treat an opaque owner extension as part
                // of the selected parent so mutation fails closed instead
                // of copying an unmodelled child beside a new owner.
                unknown_fields |= owner.has_unknown_fields();
            },
            _ => unknown_fields = true,
        }
    }
    Ok(DataReferenceFacts {
        data_identifier: data_identifier
            .ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequiredField))?,
        owners,
        unknown_fields,
    })
}

pub(super) fn owner_facts(payload: &[u8]) -> Result<OwnerSnapshot<'_>, DecodeError> {
    let mut object_identifier = None;
    let mut count = None;
    let mut unknown_fields = false;
    for result in fields(payload) {
        let field = result?;
        match field.number {
            OWNER_OBJECT_IDENTIFIER_FIELD => {
                if object_identifier.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                object_identifier = Some(varint(payload, field)?);
            },
            OWNER_COUNT_FIELD => {
                if count.is_some() {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                let value = u32::try_from(varint(payload, field)?)
                    .map_err(|_error| DecodeError::invalid(InvalidReason::InvalidIdentifier))?;
                count = Some(value);
            },
            _ => unknown_fields = true,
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

pub(super) fn owner_matches(
    source: &[u8],
    selector: ComponentSelector<'_>,
    data_identifier: u64,
    object_identifier: u64,
) -> Result<OwnerMatchFacts, RewriteError> {
    let mut facts = OwnerMatchFacts::default();
    let mut versioned_match = false;
    let mut offset = 0usize;
    while let Some(field) = next_field(source, offset).map_err(map_decode)? {
        offset = field.end;
        if field.number != ROOT_COMPONENT_FIELD && field.number != ROOT_VERSIONED_COMPONENT_FIELD {
            continue;
        }
        let component = component_facts(
            field.payload(source),
            field.number == ROOT_VERSIONED_COMPONENT_FIELD,
        )
        .map_err(map_decode)?;
        if component.identifier != selector.identifier
            || component.effective_locator() != selector.locator
        {
            continue;
        }
        if component.versioned {
            versioned_match = true;
            continue;
        }
        facts.components = facts
            .components
            .checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        facts.component_unknown |= component.unknown_fields;
        for result in fields(field.payload(source)) {
            let child = result.map_err(map_decode)?;
            if child.number != COMPONENT_DATA_REFERENCE_FIELD {
                continue;
            }
            let parent =
                data_reference_facts(child.payload(field.payload(source))).map_err(map_decode)?;
            if parent.data_identifier != data_identifier {
                continue;
            }
            facts.parents = facts
                .parents
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            facts.parent_unknown |= parent.unknown_fields;
            facts.parent_owner_count = facts
                .parent_owner_count
                .checked_add(parent.owners)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            for owner_result in fields(child.payload(field.payload(source))) {
                let owner_field = owner_result.map_err(map_decode)?;
                if owner_field.number != OWNER_COUNT_FIELD {
                    continue;
                }
                let owner = owner_facts(owner_field.payload(child.payload(field.payload(source))))
                    .map_err(map_decode)?;
                if owner.object_identifier == object_identifier {
                    facts.owners = facts
                        .owners
                        .checked_add(1)
                        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
                    facts.owner_count = owner.count as usize;
                }
            }
        }
    }
    if facts.components > 1 {
        return Err(RewriteError::invalid(InvalidReason::ComponentAmbiguous));
    }
    if facts.components == 0 && versioned_match {
        return Err(RewriteError::invalid(InvalidReason::VersionedComponent));
    }
    if facts.parents > 1 {
        return Err(RewriteError::invalid(InvalidReason::DuplicateDataInfo));
    }
    Ok(facts)
}

/// Return whether every current component parent for `data_identifier` is
/// removed by this batch.  An empty parent is still a live reference and
/// cannot be left behind when its DataInfo disappears.  Versioned parents are
/// immutable in this codec and therefore always keep the DataInfo referenced.
pub(super) fn data_references_removed_after_owner_batch(
    source: &[u8],
    data_identifier: u64,
    removals: &[DataReferenceOwnerRemoval<'_>],
) -> Result<bool, RewriteError> {
    let mut offset = 0usize;
    while let Some(field) = next_field(source, offset).map_err(map_decode)? {
        offset = field.end;
        if field.number != ROOT_COMPONENT_FIELD && field.number != ROOT_VERSIONED_COMPONENT_FIELD {
            continue;
        }
        let component_payload = field.payload(source);
        let component = component_facts(
            component_payload,
            field.number == ROOT_VERSIONED_COMPONENT_FIELD,
        )
        .map_err(map_decode)?;
        for result in fields(component_payload) {
            let child = result.map_err(map_decode)?;
            if child.number != COMPONENT_DATA_REFERENCE_FIELD {
                continue;
            }
            let parent =
                data_reference_facts(child.payload(component_payload)).map_err(map_decode)?;
            if parent.data_identifier != data_identifier {
                continue;
            }
            if component.versioned || parent.owners == 0 {
                return Ok(false);
            }
            let removal_count = removals
                .iter()
                .filter(|removal| {
                    removal.data_identifier == data_identifier
                        && removal.component.identifier == component.identifier
                        && removal.component.locator == component.effective_locator()
                })
                .count();
            if removal_count != parent.owners {
                return Ok(false);
            }
        }
    }
    Ok(true)
}
