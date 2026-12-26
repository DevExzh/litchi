use litchi_iwa_protos::buffa_package_metadata_generated::LitchiIwaPackageMetadataProjection as projection;

use super::{
    Batch, Budget, ComponentSelector, ExternalReference, ExternalReferenceAddition, InvalidReason,
    ObjectUuid, ObjectUuidAddition, RewriteError, RewriteLimit, RewriteOptions, ScanMode, UuidBits,
    checked_add, component_header, decode_external_reference, decode_object_uuid,
    length_delimited_field_len, next_field, put_key, put_varint, put_varint_field, set_once,
    strict_utf8, varint_field_len, zeroed_vec,
};

#[derive(Default, Clone, Copy)]
pub(super) struct SelectorCount {
    pub(super) identifier: usize,
    pub(super) locator: usize,
    pub(super) exact: usize,
}

pub(super) struct ScanState {
    pub(super) selectors: Vec<SelectorCount>,
    pub(super) object_matches: Vec<usize>,
    pub(super) external_matches: Vec<usize>,
}

impl ScanState {
    pub(super) fn new(batch: Batch<'_>, budget: &mut Budget) -> Result<Self, RewriteError> {
        let selectors = batch
            .object_uuids
            .len()
            .checked_add(
                batch
                    .external_references
                    .len()
                    .checked_mul(2)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
        Ok(Self {
            selectors: zeroed_vec(selectors, budget)?,
            object_matches: zeroed_vec(batch.object_uuids.len(), budget)?,
            external_matches: zeroed_vec(batch.external_references.len(), budget)?,
        })
    }

    pub(super) fn validate_selectors(&self) -> Result<(), RewriteError> {
        if self
            .selectors
            .iter()
            .any(|count| count.identifier != 1 || count.locator != 1 || count.exact != 1)
        {
            return Err(RewriteError::invalid(InvalidReason::ComponentMismatch));
        }
        Ok(())
    }

    pub(super) fn validate_verification(&self) -> Result<(), RewriteError> {
        self.validate_selectors()?;
        if self.object_matches.iter().any(|count| *count != 1)
            || self.external_matches.iter().any(|count| *count != 1)
        {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        Ok(())
    }
}

pub(super) fn validate_batch(
    batch: Batch<'_>,
    options: RewriteOptions,
) -> Result<(), RewriteError> {
    let additions = batch
        .object_uuids
        .len()
        .checked_add(batch.external_references.len())
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if additions > options.max_additions {
        return Err(RewriteError::limited(RewriteLimit::Additions {
            observed: additions,
            maximum: options.max_additions,
        }));
    }
    if batch.expected_last_object_identifier == 0
        || batch.new_last_object_identifier <= batch.expected_last_object_identifier
    {
        return Err(RewriteError::invalid(
            InvalidReason::LastIdentifierNotIncreasing,
        ));
    }
    for addition in batch.object_uuids.iter() {
        validate_selector(addition.component)?;
        if addition.object_identifier <= batch.expected_last_object_identifier
            || addition.object_identifier > batch.new_last_object_identifier
        {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
        if addition.uuid == UuidBits::new(0, 0) {
            return Err(RewriteError::invalid(InvalidReason::InvalidUuid));
        }
    }
    for addition in batch.external_references.iter() {
        validate_selector(addition.source)?;
        validate_selector(addition.target)?;
        if addition.object_identifier == 0
            || addition.object_identifier > batch.new_last_object_identifier
        {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
    }
    Ok(())
}

pub(super) fn validate_batch_duplicates(
    batch: Batch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    for (index, addition) in batch.object_uuids.iter().enumerate() {
        for prior in batch.object_uuids[..index].iter() {
            budget.work(1)?;
            if prior.object_identifier == addition.object_identifier || prior.uuid == addition.uuid
            {
                return Err(RewriteError::invalid(InvalidReason::DuplicateAddition));
            }
        }
    }
    for (index, addition) in batch.external_references.iter().enumerate() {
        for prior in batch.external_references[..index].iter() {
            budget.work(1)?;
            if prior.source == addition.source
                && prior.target.identifier == addition.target.identifier
                && prior.object_identifier == addition.object_identifier
            {
                return Err(RewriteError::invalid(InvalidReason::DuplicateAddition));
            }
        }
    }
    Ok(())
}

pub(super) fn validate_selector(selector: ComponentSelector<'_>) -> Result<(), RewriteError> {
    if selector.identifier == 0 || selector.locator.is_empty() {
        return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
    }
    Ok(())
}

pub(super) fn selector_count(batch: Batch<'_>) -> usize {
    batch.object_uuids.len() + batch.external_references.len() * 2
}

pub(super) fn selector_at<'source>(
    batch: Batch<'source>,
    index: usize,
) -> ComponentSelector<'source> {
    if index < batch.object_uuids.len() {
        return batch.object_uuids[index].component;
    }
    let shifted = index - batch.object_uuids.len();
    let addition = batch.external_references[shifted / 2];
    if shifted % 2 == 0 {
        addition.source
    } else {
        addition.target
    }
}

pub(super) fn scan_metadata(
    source: &[u8],
    batch: Batch<'_>,
    mode: ScanMode,
    state: &mut ScanState,
    budget: &mut Budget,
    require_expected_last: bool,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut last = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => set_once(&mut last, field.varint()?)?,
            3 | 11 => scan_component(
                field.bytes()?,
                field.number == 3,
                batch,
                mode,
                state,
                budget,
                2,
            )?,
            _ => {},
        }
    }
    let expected = if require_expected_last {
        batch.expected_last_object_identifier
    } else {
        batch.new_last_object_identifier
    };
    if last != Some(expected) {
        return Err(RewriteError::invalid(if require_expected_last {
            InvalidReason::LastIdentifierMismatch
        } else {
            InvalidReason::Verification
        }));
    }
    budget.message(source, 1)?;
    let view: projection::PackageMetadataArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_last_object_identifier() || view.last_object_identifier != expected {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    Ok(())
}

fn scan_component(
    source: &[u8],
    current: bool,
    batch: Batch<'_>,
    mode: ScanMode,
    state: &mut ScanState,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.component()?;
    budget.message(source, depth)?;
    let child_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut identifier = None;
    let mut preferred_locator = None;
    let mut locator = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => set_once(&mut preferred_locator, strict_utf8(field.bytes()?)?)?,
            3 => set_once(&mut locator, strict_utf8(field.bytes()?)?)?,
            _ => {},
        }
    }
    let identifier = identifier
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    let preferred_locator =
        preferred_locator.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let effective_locator = locator.unwrap_or(preferred_locator);
    budget.message(source, depth)?;
    let view: projection::ComponentInfoArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_identifier()
        || !view.has_preferred_locator()
        || view.identifier != identifier
        || view.preferred_locator != preferred_locator
        || view.locator != locator
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }

    if current {
        for index in 0..selector_count(batch) {
            budget.work(1)?;
            let selector = selector_at(batch, index);
            let count = &mut state.selectors[index];
            if identifier == selector.identifier {
                count.identifier = count
                    .identifier
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
            if effective_locator == selector.locator {
                count.locator = count
                    .locator
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
            if identifier == selector.identifier && effective_locator == selector.locator {
                count.exact = count
                    .exact
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
        }
    }

    budget.message(source, depth)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 | 18 => {
                let reference = decode_external_reference(field.bytes()?, budget, child_depth)?;
                scan_external_collision(
                    identifier,
                    effective_locator,
                    reference,
                    batch,
                    mode,
                    state,
                    budget,
                )?;
            },
            11 => {
                let entry = decode_object_uuid(field.bytes()?, budget, child_depth)?;
                scan_object_collision(
                    identifier,
                    effective_locator,
                    entry,
                    batch,
                    mode,
                    state,
                    budget,
                )?;
            },
            _ => {},
        }
    }
    Ok(())
}

pub(super) fn scan_object_collision(
    component: u64,
    locator: &str,
    entry: ObjectUuid,
    batch: Batch<'_>,
    mode: ScanMode,
    state: &mut ScanState,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    for (index, addition) in batch.object_uuids.iter().enumerate() {
        budget.work(1)?;
        let id_match = entry.object == addition.object_identifier;
        let uuid_match = entry.uuid == addition.uuid;
        if !id_match && !uuid_match {
            continue;
        }
        match mode {
            ScanMode::Source => {
                return Err(RewriteError::invalid(if id_match {
                    InvalidReason::ExistingObjectCollision
                } else {
                    InvalidReason::ExistingUuidCollision
                }));
            },
            ScanMode::Verification => {
                if id_match
                    && uuid_match
                    && component == addition.component.identifier
                    && locator == addition.component.locator
                {
                    state.object_matches[index] = state.object_matches[index]
                        .checked_add(1)
                        .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
                } else {
                    return Err(RewriteError::invalid(InvalidReason::Verification));
                }
            },
        }
    }
    Ok(())
}

pub(super) fn scan_external_collision(
    component: u64,
    locator: &str,
    reference: ExternalReference,
    batch: Batch<'_>,
    mode: ScanMode,
    state: &mut ScanState,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    for (index, addition) in batch.external_references.iter().enumerate() {
        budget.work(1)?;
        if component != addition.source.identifier
            || locator != addition.source.locator
            || reference.target != addition.target.identifier
            || reference.object != Some(addition.object_identifier)
        {
            continue;
        }
        if reference.is_weak != addition.is_weak {
            return Err(RewriteError::invalid(InvalidReason::ConflictingWeakness));
        }
        match mode {
            ScanMode::Source => {
                return Err(RewriteError::invalid(
                    InvalidReason::ExistingReferenceCollision,
                ));
            },
            ScanMode::Verification => {
                state.external_matches[index] = state.external_matches[index]
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?
            },
        }
    }
    Ok(())
}

pub(super) fn component_append_len(
    identifier: u64,
    locator: &str,
    batch: Batch<'_>,
) -> Result<usize, RewriteError> {
    let mut amount = 0usize;
    for addition in batch.object_uuids.iter().filter(|addition| {
        addition.component.identifier == identifier && addition.component.locator == locator
    }) {
        let payload = object_uuid_payload_len(*addition)?;
        amount = checked_add(amount, length_delimited_field_len(11, payload)?)?;
    }
    for addition in batch.external_references.iter().filter(|addition| {
        addition.source.identifier == identifier && addition.source.locator == locator
    }) {
        let payload = external_payload_len(*addition)?;
        amount = checked_add(amount, length_delimited_field_len(6, payload)?)?;
    }
    Ok(amount)
}

pub(super) fn precharge_rewrite_and_verification(
    source: &[u8],
    batch: Batch<'_>,
    output_size: usize,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    let measured = budget.clone();

    // Rewrite traversal: one root pass and one header pass per current
    // component. This is charged before the output allocation begins.
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if field.number != 3 {
            continue;
        }
        let payload = field.bytes()?;
        let (identifier, locator) = component_header(payload, budget, 2)?;
        let _append = component_append_len(identifier, locator, batch)?;
    }

    // Candidate verification has the same root/component field cardinality as
    // the source plus the caller's canonical appends. Its byte work is known
    // exactly from the sizing pass, so no speculative candidate is needed.
    budget.source_phase = false;
    budget.message_len(output_size, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if matches!(field.number, 3 | 11) {
            precharge_candidate_component(field.bytes()?, field.number == 3, batch, budget, 2)?;
        }
    }
    budget.message_len(output_size, 1)?;
    budget.preflight_repeat_delta(&measured)?;
    Ok(())
}

fn precharge_candidate_component(
    source: &[u8],
    current: bool,
    batch: Batch<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.component()?;
    let (identifier, locator) = raw_component_header(source, budget, depth)?;
    let object_additions = if current {
        batch
            .object_uuids
            .iter()
            .filter(|addition| {
                addition.component.identifier == identifier && addition.component.locator == locator
            })
            .count()
    } else {
        0
    };
    let external_additions = if current {
        batch
            .external_references
            .iter()
            .filter(|addition| {
                addition.source.identifier == identifier && addition.source.locator == locator
            })
            .count()
    } else {
        0
    };
    // Registry additions belong to the current component only.  Versioned
    // records are source-authoritative and are deliberately copied without
    // additions; charging their candidate length as if they had the current
    // component's appended records overestimates the verification work.
    let append = if current {
        component_append_len(identifier, locator, batch)?
    } else {
        0
    };
    let candidate_len = checked_add(source.len(), append)?;

    // Header pass and Buffa parity pass.
    budget.message_len(candidate_len, depth)?;
    charge_fields(
        object_additions
            .checked_add(external_additions)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        budget,
    )?;
    budget.message_len(candidate_len, depth)?;
    if current {
        budget.work(selector_count(batch))?;
    }

    // Registry pass, including exact nested and Buffa work for existing and
    // newly appended records.
    budget.message_len(candidate_len, depth)?;
    let child_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 | 18 => {
                let _snapshot = decode_external_reference(field.bytes()?, budget, child_depth)?;
                budget.work(batch.external_references.len())?;
            },
            11 => {
                let _snapshot = decode_object_uuid(field.bytes()?, budget, child_depth)?;
                budget.work(batch.object_uuids.len())?;
            },
            _ => {},
        }
    }
    charge_fields(
        object_additions
            .checked_add(external_additions)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        budget,
    )?;
    for addition in batch.object_uuids.iter().filter(|addition| {
        current
            && addition.component.identifier == identifier
            && addition.component.locator == locator
    }) {
        precharge_object_uuid(*addition, budget, child_depth)?;
        budget.work(batch.object_uuids.len())?;
    }
    for addition in batch.external_references.iter().filter(|addition| {
        current && addition.source.identifier == identifier && addition.source.locator == locator
    }) {
        precharge_external(*addition, budget, child_depth)?;
        budget.work(batch.external_references.len())?;
    }
    Ok(())
}

pub(super) fn raw_component_header<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(u64, &'source str), RewriteError> {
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
        identifier.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        locator.unwrap_or(
            preferred.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        ),
    ))
}

fn charge_fields(amount: usize, budget: &mut Budget) -> Result<(), RewriteError> {
    for _ in 0..amount {
        budget.field()?;
    }
    Ok(())
}

pub(super) fn precharge_object_uuid(
    addition: ObjectUuidAddition<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.reference()?;
    let uuid_len = checked_add(
        varint_field_len(1, addition.uuid.lower),
        varint_field_len(2, addition.uuid.upper),
    )?;
    let entry_len = object_uuid_payload_len(addition)?;
    budget.message_len(entry_len, depth)?;
    charge_fields(2, budget)?;
    let uuid_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    budget.message_len(uuid_len, uuid_depth)?;
    charge_fields(2, budget)?;
    budget.message_len(uuid_len, uuid_depth)?;
    budget.message_len(entry_len, depth)?;
    Ok(())
}

pub(super) fn precharge_external(
    addition: ExternalReferenceAddition<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.reference()?;
    let payload_len = external_payload_len(addition)?;
    budget.message_len(payload_len, depth)?;
    charge_fields(2 + usize::from(addition.is_weak.is_some()), budget)?;
    budget.message_len(payload_len, depth)?;
    Ok(())
}

pub(super) fn exact_output_size(
    source: &[u8],
    batch: Batch<'_>,
    budget: &mut Budget,
) -> Result<usize, RewriteError> {
    budget.message(source, 1)?;
    let mut output = 0usize;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => {
                output = checked_add(
                    output,
                    varint_field_len(1, batch.new_last_object_identifier),
                )?
            },
            3 => {
                let payload = field.bytes()?;
                let (identifier, locator) = component_header(payload, budget, 2)?;
                let append = component_append_len(identifier, locator, batch)?;
                let length = checked_add(payload.len(), append)?;
                output = checked_add(output, length_delimited_field_len(3, length)?)?;
            },
            _ => output = checked_add(output, field.raw.len())?,
        }
    }
    Ok(output)
}

pub(super) fn rewrite_into(
    source: &[u8],
    batch: Batch<'_>,
    output: &mut Vec<u8>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => put_varint_field(output, 1, batch.new_last_object_identifier),
            3 => {
                let payload = field.bytes()?;
                let (identifier, locator) = component_header(payload, budget, 2)?;
                let append = component_append_len(identifier, locator, batch)?;
                if append == 0 {
                    output.extend_from_slice(field.raw);
                    continue;
                }
                budget.changed_component()?;
                put_key(output, 3, 2);
                put_varint(
                    output,
                    u64::try_from(checked_add(payload.len(), append)?)
                        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
                );
                output.extend_from_slice(payload);
                for addition in batch.object_uuids.iter().filter(|addition| {
                    addition.component.identifier == identifier
                        && addition.component.locator == locator
                }) {
                    append_object_uuid(output, *addition)?;
                }
                for addition in batch.external_references.iter().filter(|addition| {
                    addition.source.identifier == identifier && addition.source.locator == locator
                }) {
                    append_external(output, *addition)?;
                }
            },
            _ => output.extend_from_slice(field.raw),
        }
    }
    Ok(())
}

pub(super) fn append_object_uuid(
    output: &mut Vec<u8>,
    addition: ObjectUuidAddition<'_>,
) -> Result<(), RewriteError> {
    let uuid_len = checked_add(
        varint_field_len(1, addition.uuid.lower),
        varint_field_len(2, addition.uuid.upper),
    )?;
    let payload_len = checked_add(
        varint_field_len(1, addition.object_identifier),
        length_delimited_field_len(2, uuid_len)?,
    )?;
    put_key(output, 11, 2);
    put_varint(
        output,
        u64::try_from(payload_len)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
    );
    put_varint_field(output, 1, addition.object_identifier);
    put_key(output, 2, 2);
    put_varint(
        output,
        u64::try_from(uuid_len)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
    );
    put_varint_field(output, 1, addition.uuid.lower);
    put_varint_field(output, 2, addition.uuid.upper);
    Ok(())
}

pub(super) fn append_external(
    output: &mut Vec<u8>,
    addition: ExternalReferenceAddition<'_>,
) -> Result<(), RewriteError> {
    let payload_len = external_payload_len(addition)?;
    put_key(output, 6, 2);
    put_varint(
        output,
        u64::try_from(payload_len)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
    );
    put_varint_field(output, 1, addition.target.identifier);
    put_varint_field(output, 2, addition.object_identifier);
    if let Some(value) = addition.is_weak {
        put_varint_field(output, 3, u64::from(value));
    }
    Ok(())
}

fn object_uuid_payload_len(addition: ObjectUuidAddition<'_>) -> Result<usize, RewriteError> {
    let uuid_len = checked_add(
        varint_field_len(1, addition.uuid.lower),
        varint_field_len(2, addition.uuid.upper),
    )?;
    checked_add(
        varint_field_len(1, addition.object_identifier),
        length_delimited_field_len(2, uuid_len)?,
    )
}

fn external_payload_len(addition: ExternalReferenceAddition<'_>) -> Result<usize, RewriteError> {
    let mut length = checked_add(
        varint_field_len(1, addition.target.identifier),
        varint_field_len(2, addition.object_identifier),
    )?;
    if addition.is_weak.is_some() {
        length = checked_add(length, varint_field_len(3, 1))?;
    }
    Ok(length)
}
