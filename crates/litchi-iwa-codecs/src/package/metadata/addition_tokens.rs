use litchi_iwa_protos::buffa_package_metadata_generated::LitchiIwaPackageMetadataProjection as projection;

use super::{
    AdditionSaveTokenBatch, Batch, Budget, ComponentSelector, Field, InvalidReason, RewriteError,
    SaveTokenBatch, SaveTokenScanState, ScanMode, ScanState, append_external, append_object_uuid,
    checked_add, component_append_len, decode_external_reference, decode_object_uuid,
    length_delimited_field_len, next_field, precharge_external, precharge_object_uuid, put_key,
    put_varint, put_varint_field, raw_component_header, scan_external_collision,
    scan_object_collision, selector_at, selector_count, set_once, strict_utf8, varint_field_len,
};

pub(super) struct AdditionSaveTokenScanState {
    pub(super) additions: ScanState,
    pub(super) save_tokens: SaveTokenScanState,
}

impl AdditionSaveTokenScanState {
    pub(super) fn new(
        additions: Batch<'_>,
        save_tokens: SaveTokenBatch<'_>,
        budget: &mut Budget,
    ) -> Result<Self, RewriteError> {
        Ok(Self {
            additions: ScanState::new(additions, budget)?,
            save_tokens: SaveTokenScanState::new(save_tokens, budget)?,
        })
    }
}

fn addition_source_selector_count(batch: Batch<'_>) -> Result<usize, RewriteError> {
    batch
        .object_uuids
        .len()
        .checked_add(batch.external_references.len())
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))
}

fn addition_source_selector_at<'source>(
    batch: Batch<'source>,
    index: usize,
) -> ComponentSelector<'source> {
    if index < batch.object_uuids.len() {
        batch.object_uuids[index].component
    } else {
        batch.external_references[index - batch.object_uuids.len()].source
    }
}

/// Require the token selectors to cover every current component whose
/// registry is changed by an addition. Several additions may share one source
/// component, so comparisons are made over the distinct source set. Extra
/// token-only selectors are permitted for native members changed by the same
/// package transaction.
pub(super) fn validate_addition_save_token_selector_coverage(
    batch: AdditionSaveTokenBatch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    let count = addition_source_selector_count(batch.additions)?;
    for index in 0..count {
        let selector = addition_source_selector_at(batch.additions, index);
        let mut duplicate = false;
        for prior_index in 0..index {
            let prior = addition_source_selector_at(batch.additions, prior_index);
            budget.work(
                selector
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            if prior == selector {
                duplicate = true;
                break;
            }
        }
        if duplicate {
            continue;
        }
        let mut found = false;
        for candidate in batch.save_tokens.components.iter().copied() {
            budget.work(
                selector
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            if candidate == selector {
                found = true;
                break;
            }
        }
        if !found {
            return Err(RewriteError::invalid(InvalidReason::ComponentMismatch));
        }
    }
    Ok(())
}

pub(super) fn scan_addition_save_token_metadata(
    source: &[u8],
    batch: AdditionSaveTokenBatch<'_>,
    mode: ScanMode,
    state: &mut AdditionSaveTokenScanState,
    expected: Option<(u64, u64)>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => set_once(&mut state.save_tokens.last, field.varint()?)?,
            3 | 11 => scan_addition_save_token_component(
                field.bytes()?,
                field.number == 3,
                batch,
                mode,
                state,
                expected.map(|(_, token)| token),
                budget,
                2,
            )?,
            8 => {
                let value = field.varint()?;
                if state.save_tokens.root_token.replace(value).is_some() {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
            },
            _ => {},
        }
    }

    let expected_last = expected.map_or(
        batch.additions.expected_last_object_identifier,
        |(last, _)| last,
    );
    if state.save_tokens.last != Some(expected_last) {
        return Err(RewriteError::invalid(match mode {
            ScanMode::Source => InvalidReason::LastIdentifierMismatch,
            ScanMode::Verification => InvalidReason::Verification,
        }));
    }
    let view: projection::PackageMetadataArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_last_object_identifier()
        || view.last_object_identifier != expected_last
        || view.save_token != state.save_tokens.root_token
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    if let Some((_, expected_token)) = expected {
        if state.save_tokens.root_token != Some(expected_token) {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }
    Ok(())
}

fn scan_addition_save_token_component(
    source: &[u8],
    current: bool,
    batch: AdditionSaveTokenBatch<'_>,
    mode: ScanMode,
    state: &mut AdditionSaveTokenScanState,
    expected_token: Option<u64>,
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
    let mut token = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => set_once(&mut preferred_locator, strict_utf8(field.bytes()?)?)?,
            3 => set_once(&mut locator, strict_utf8(field.bytes()?)?)?,
            12 => {
                let value = field.varint()?;
                if token.replace(value).is_some() {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
            },
            _ => {},
        }
    }
    let identifier = identifier
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    let preferred_locator =
        preferred_locator.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let effective_locator = locator.unwrap_or(preferred_locator);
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
        || view.save_token != token
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }

    if current {
        for index in 0..selector_count(batch.additions) {
            budget.work(1)?;
            let selector = selector_at(batch.additions, index);
            let count = &mut state.additions.selectors[index];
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
        for (index, selector) in batch.save_tokens.components.iter().copied().enumerate() {
            budget.work(
                selector
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            let matched = &mut state.save_tokens.selectors[index];
            if identifier == selector.identifier {
                matched.identifier = matched
                    .identifier
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
            if effective_locator == selector.locator {
                matched.locator = matched
                    .locator
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            }
            if identifier == selector.identifier && effective_locator == selector.locator {
                matched.exact = matched
                    .exact
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
                matched.token = token;
                if matches!(mode, ScanMode::Verification) && token != expected_token {
                    return Err(RewriteError::invalid(InvalidReason::Verification));
                }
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
                    batch.additions,
                    mode,
                    &mut state.additions,
                    budget,
                )?;
            },
            11 => {
                let entry = decode_object_uuid(field.bytes()?, budget, child_depth)?;
                scan_object_collision(
                    identifier,
                    effective_locator,
                    entry,
                    batch.additions,
                    mode,
                    &mut state.additions,
                    budget,
                )?;
            },
            _ => {},
        }
    }
    Ok(())
}

pub(super) fn addition_save_token_output_size(
    source: &[u8],
    batch: AdditionSaveTokenBatch<'_>,
    new_last: u64,
    new_token: u64,
    budget: &mut Budget,
) -> Result<usize, RewriteError> {
    budget.message(source, 1)?;
    let mut output = 0usize;
    let mut has_root_token = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => {
                let _ = field.varint()?;
                output = checked_add(output, varint_field_len(1, new_last))?;
            },
            8 => {
                let _ = field.varint()?;
                if has_root_token {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
                has_root_token = true;
                output = checked_add(output, varint_field_len(8, new_token))?;
            },
            3 | 11 => {
                let payload = field.bytes()?;
                let (new_len, changed) = addition_save_token_component_size(
                    payload,
                    field.number == 3,
                    batch,
                    new_token,
                    budget,
                    2,
                )?;
                output = checked_add(
                    output,
                    if changed {
                        length_delimited_field_len(field.number, new_len)?
                    } else {
                        field.raw.len()
                    },
                )?;
            },
            _ => output = checked_add(output, field.raw.len())?,
        }
    }
    if !has_root_token {
        output = checked_add(output, varint_field_len(8, new_token))?;
    }
    Ok(output)
}

fn addition_save_token_component_size(
    source: &[u8],
    current: bool,
    batch: AdditionSaveTokenBatch<'_>,
    new_token: u64,
    budget: &mut Budget,
    depth: u32,
) -> Result<(usize, bool), RewriteError> {
    budget.message(source, depth)?;
    let mut output = 0usize;
    let mut identifier = None;
    let mut preferred_locator = None;
    let mut locator = None;
    let mut token_raw = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => set_once(&mut preferred_locator, strict_utf8(field.bytes()?)?)?,
            3 => set_once(&mut locator, strict_utf8(field.bytes()?)?)?,
            12 => {
                let _ = field.varint()?;
                if token_raw.replace(field.raw).is_some() {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
            },
            _ => {},
        }
        output = checked_add(output, field.raw.len())?;
    }
    if !current {
        return Ok((output, false));
    }
    let identifier = identifier
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    let preferred_locator =
        preferred_locator.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let effective_locator = locator.unwrap_or(preferred_locator);
    let selected = batch
        .save_tokens
        .components
        .iter()
        .copied()
        .any(|selector| selector.identifier == identifier && selector.locator == effective_locator);
    budget.work(
        batch
            .save_tokens
            .components
            .len()
            .checked_mul(
                effective_locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
    )?;
    let append = component_append_len(identifier, effective_locator, batch.additions)?;
    budget.work(
        batch
            .additions
            .object_uuids
            .len()
            .checked_add(batch.additions.external_references.len())
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
    )?;
    let mut changed = append != 0;
    if selected {
        changed = true;
        if let Some(raw) = token_raw {
            output = output
                .checked_sub(raw.len())
                .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
        }
        output = checked_add(output, varint_field_len(12, new_token))?;
    }
    output = checked_add(output, append)?;
    Ok((output, changed))
}

pub(super) fn precharge_addition_save_token_rewrite_and_verification(
    source: &[u8],
    batch: AdditionSaveTokenBatch<'_>,
    new_token: u64,
    output_size: usize,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    let measured = budget.clone();
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if !matches!(field.number, 3 | 11) {
            continue;
        }
        let payload = field.bytes()?;
        let _ = addition_save_token_component_size(
            payload,
            field.number == 3,
            batch,
            new_token,
            budget,
            2,
        )?;
    }

    budget.source_phase = false;
    budget.message_len(output_size, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if !matches!(field.number, 3 | 11) {
            continue;
        }
        let payload = field.bytes()?;
        let (candidate_len, _changed) = addition_save_token_component_size(
            payload,
            field.number == 3,
            batch,
            new_token,
            budget,
            2,
        )?;
        budget.message_len(candidate_len, 2)?;
        if field.number == 3 {
            let (identifier, locator) = raw_component_header(payload, budget, 2)?;
            for addition in batch.additions.object_uuids.iter().filter(|addition| {
                addition.component.identifier == identifier && addition.component.locator == locator
            }) {
                precharge_object_uuid(*addition, budget, 3)?;
                budget.work(batch.additions.object_uuids.len())?;
            }
            for addition in batch
                .additions
                .external_references
                .iter()
                .filter(|addition| {
                    addition.source.identifier == identifier && addition.source.locator == locator
                })
            {
                precharge_external(*addition, budget, 3)?;
                budget.work(batch.additions.external_references.len())?;
            }
        }
    }
    budget.message_len(output_size, 1)?;
    budget.preflight_repeat_delta(&measured)?;
    Ok(())
}

pub(super) fn rewrite_addition_save_token_into(
    source: &[u8],
    batch: AdditionSaveTokenBatch<'_>,
    new_last: u64,
    new_token: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut has_root_token = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => {
                let _ = field.varint()?;
                put_varint_field(output, 1, new_last);
            },
            8 => {
                let _ = field.varint()?;
                if has_root_token {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
                has_root_token = true;
                put_varint_field(output, 8, new_token);
            },
            3 => rewrite_addition_save_token_component(
                field, true, batch, new_token, output, budget, 2,
            )?,
            11 => output.extend_from_slice(field.raw),
            _ => output.extend_from_slice(field.raw),
        }
    }
    if !has_root_token {
        put_varint_field(output, 8, new_token);
    }
    Ok(())
}

fn rewrite_addition_save_token_component(
    field: Field<'_>,
    current: bool,
    batch: AdditionSaveTokenBatch<'_>,
    new_token: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    let source = field.bytes()?;
    let (identifier, locator) = raw_component_header(source, budget, depth)?;
    let (size, changed) =
        addition_save_token_component_size(source, current, batch, new_token, budget, depth)?;
    if !changed {
        output.extend_from_slice(field.raw);
        return Ok(());
    }
    budget.changed_component()?;
    put_key(output, field.number, 2);
    put_varint(
        output,
        u64::try_from(size)
            .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?,
    );
    budget.message(source, depth)?;
    let mut token_seen = false;
    let mut remaining = source;
    while let Some(nested) = next_field(&mut remaining, budget, depth)? {
        if nested.number == 12 && current {
            let _ = nested.varint()?;
            token_seen = true;
            put_varint_field(output, 12, new_token);
        } else {
            output.extend_from_slice(nested.raw);
        }
    }
    let selected = current
        && batch
            .save_tokens
            .components
            .iter()
            .copied()
            .any(|selector| selector.identifier == identifier && selector.locator == locator);
    if selected && !token_seen {
        put_varint_field(output, 12, new_token);
    }
    for addition in batch.additions.object_uuids.iter().filter(|addition| {
        current
            && addition.component.identifier == identifier
            && addition.component.locator == locator
    }) {
        append_object_uuid(output, *addition)?;
    }
    for addition in batch
        .additions
        .external_references
        .iter()
        .filter(|addition| {
            current
                && addition.source.identifier == identifier
                && addition.source.locator == locator
        })
    {
        append_external(output, *addition)?;
    }
    Ok(())
}
