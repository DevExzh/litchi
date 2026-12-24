use litchi_iwa_protos::buffa_package_metadata_generated::LitchiIwaPackageMetadataProjection as projection;

use super::{
    Budget, InvalidReason, RewriteError, UuidBits, canonical_bool, next_field, set_once,
    strict_utf8,
};

pub(super) fn decode_data_owner(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(u64, u32, bool), RewriteError> {
    budget.reference()?;
    budget.message(source, depth)?;
    let mut object = None;
    let mut count = None;
    let mut unknown_fields = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut object, field.varint()?)?,
            2 => set_once(
                &mut count,
                u32::try_from(field.varint()?)
                    .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?,
            _ => unknown_fields = true,
        }
    }
    Ok((
        object
            .filter(|value| *value != 0)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?,
        count
            .filter(|value| *value != 0)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?,
        unknown_fields,
    ))
}

#[derive(Clone, Copy)]
pub(super) struct ExternalReference {
    pub(super) target: u64,
    pub(super) object: Option<u64>,
    pub(super) is_weak: Option<bool>,
    pub(super) unknown_fields: bool,
}

pub(super) fn decode_external_reference(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ExternalReference, RewriteError> {
    budget.reference()?;
    budget.message(source, depth)?;
    let mut target = None;
    let mut object = None;
    let mut is_weak = None;
    let mut unknown_fields = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut target, field.varint()?)?,
            2 => set_once(&mut object, field.varint()?)?,
            3 => set_once(&mut is_weak, canonical_bool(field.varint()?)?)?,
            _ => unknown_fields = true,
        }
    }
    let target = target
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    if object == Some(0) {
        return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
    }
    let snapshot = ExternalReference {
        target,
        object,
        is_weak,
        unknown_fields,
    };
    budget.message(source, depth)?;
    let view: projection::ComponentExternalReferenceArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_component_identifier()
        || view.component_identifier != target
        || view.object_identifier != object
        || view.is_weak != is_weak
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    Ok(snapshot)
}

#[derive(Clone, Copy)]
pub(super) struct ObjectUuid {
    pub(super) object: u64,
    pub(super) uuid: UuidBits,
    pub(super) unknown_fields: bool,
}

pub(super) fn decode_object_uuid(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ObjectUuid, RewriteError> {
    budget.reference()?;
    budget.message(source, depth)?;
    let child_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut object = None;
    let mut uuid_raw = None;
    let mut uuid = None;
    let mut unknown_fields = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut object, field.varint()?)?,
            2 => {
                let raw = field.bytes()?;
                let (decoded, uuid_unknown_fields) = decode_uuid(raw, budget, child_depth)?;
                set_once(&mut uuid, decoded)?;
                set_once(&mut uuid_raw, raw)?;
                unknown_fields |= uuid_unknown_fields;
            },
            _ => unknown_fields = true,
        }
    }
    let object = object
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    let uuid = uuid.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if uuid == UuidBits::new(0, 0) {
        return Err(RewriteError::invalid(InvalidReason::InvalidUuid));
    }
    budget.message(source, depth)?;
    let view: projection::ObjectUUIDMapEntryArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_identifier()
        || !view.has_uuid()
        || view.identifier != object
        || view.uuid
            != uuid_raw.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    Ok(ObjectUuid {
        object,
        uuid,
        unknown_fields,
    })
}

fn decode_uuid(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(UuidBits, bool), RewriteError> {
    budget.message(source, depth)?;
    let mut lower = None;
    let mut upper = None;
    let mut unknown_fields = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut lower, field.varint()?)?,
            2 => set_once(&mut upper, field.varint()?)?,
            _ => unknown_fields = true,
        }
    }
    let snapshot = UuidBits::new(
        lower.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        upper.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
    );
    budget.message(source, depth)?;
    let view: projection::UUIDArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_lower()
        || !view.has_upper()
        || view.lower != snapshot.lower
        || view.upper != snapshot.upper
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    Ok((snapshot, unknown_fields))
}

pub(super) fn component_header<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(u64, &'source str), RewriteError> {
    budget.message(source, depth)?;
    let mut identifier = None;
    let mut preferred = None;
    let mut locator = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => set_once(&mut preferred, strict_utf8(field.bytes()?)?)?,
            3 => set_once(&mut locator, strict_utf8(field.bytes()?)?)?,
            _ => {},
        }
    }
    Ok((
        identifier
            .filter(|value| *value != 0)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?,
        locator.unwrap_or(
            preferred.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        ),
    ))
}
