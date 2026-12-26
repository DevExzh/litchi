use litchi_iwa_protos::buffa_package_metadata_generated::LitchiIwaPackageMetadataProjection as projection;

use super::{
    Budget, Field, InvalidReason, RewriteError, RewriteLimit, RewriteOptions, SaveTokenBatch,
    checked_add, length_delimited_field_len, next_field, put_key, put_varint, put_varint_field,
    set_once, strict_utf8, validate_selector, varint_field_len, zeroed_vec,
};

#[derive(Default, Clone, Copy)]
pub(super) struct SaveTokenMatch {
    pub(super) identifier: usize,
    pub(super) locator: usize,
    pub(super) exact: usize,
    pub(super) token: Option<u64>,
}

#[derive(Clone, Copy)]
pub(super) struct RawFieldBytes {
    bytes: [u8; 11],
    len: usize,
}

impl RawFieldBytes {
    fn from_slice(source: &[u8]) -> Result<Self, RewriteError> {
        let len = source.len();
        if len > 11 {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        let mut bytes = [0; 11];
        bytes[..len].copy_from_slice(source);
        Ok(Self { bytes, len })
    }

    fn matches(self, source: &[u8]) -> bool {
        self.len == source.len() && self.bytes[..self.len] == *source
    }
}

pub(super) struct SaveTokenScanState {
    pub(super) selectors: Vec<SaveTokenMatch>,
    pub(super) last: Option<u64>,
    pub(super) last_raw: Option<RawFieldBytes>,
    pub(super) root_token: Option<u64>,
}

impl SaveTokenScanState {
    pub(super) fn new(
        batch: SaveTokenBatch<'_>,
        budget: &mut Budget,
    ) -> Result<Self, RewriteError> {
        Ok(Self {
            selectors: zeroed_vec(batch.components.len(), budget)?,
            last: None,
            last_raw: None,
            root_token: None,
        })
    }

    pub(super) fn validate_source(&self) -> Result<u64, RewriteError> {
        let root = self.root_token.unwrap_or(0);
        root.checked_add(1)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::SaveTokenOverflow))?;
        if self.last.is_none_or(|value| value == 0) {
            return Err(RewriteError::invalid(InvalidReason::InvalidIdentifier));
        }
        for matched in &self.selectors {
            if matched.identifier != 1 || matched.locator != 1 || matched.exact != 1 {
                return Err(RewriteError::invalid(InvalidReason::ComponentMismatch));
            }
            if matched.token.unwrap_or(0) > root {
                return Err(RewriteError::invalid(InvalidReason::SaveTokenMismatch));
            }
        }
        Ok(root)
    }

    pub(super) fn validate_candidate(&self, root: u64) -> Result<(), RewriteError> {
        if self.last.is_none_or(|value| value == 0)
            || self.root_token != Some(root)
            || self.selectors.iter().any(|matched| {
                matched.identifier != 1
                    || matched.locator != 1
                    || matched.exact != 1
                    || matched.token != Some(root)
            })
        {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
        Ok(())
    }
}

pub(super) fn validate_save_token_batch(
    batch: SaveTokenBatch<'_>,
    options: RewriteOptions,
) -> Result<(), RewriteError> {
    if batch.components.len() > options.max_components {
        return Err(RewriteError::limited(RewriteLimit::Components {
            observed: batch.components.len(),
            maximum: options.max_components,
        }));
    }
    if batch.components.is_empty() {
        return Err(RewriteError::invalid(InvalidReason::ComponentMismatch));
    }
    for selector in batch.components.iter().copied() {
        validate_selector(selector)?;
    }
    Ok(())
}

pub(super) fn validate_save_token_selector_duplicates(
    batch: SaveTokenBatch<'_>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    for (index, selector) in batch.components.iter().copied().enumerate() {
        for prior in batch.components[..index].iter().copied() {
            budget.work(
                prior
                    .locator
                    .len()
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
            )?;
            if prior == selector {
                return Err(RewriteError::invalid(InvalidReason::DuplicateSelector));
            }
        }
    }
    Ok(())
}

#[derive(Clone, Copy)]
pub(super) enum SaveTokenScanMode {
    Source,
    Verification,
}

pub(super) fn scan_save_token_metadata(
    source: &[u8],
    batch: SaveTokenBatch<'_>,
    mode: SaveTokenScanMode,
    state: &mut SaveTokenScanState,
    expected: Option<(RawFieldBytes, u64, u64, Option<u64>)>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => {
                let value = field.varint()?;
                set_once(&mut state.last, value)?;
                if let Some((source_last_raw, source_last, _, replacement_last)) = expected {
                    let expected_last = replacement_last.unwrap_or(source_last);
                    if value != expected_last
                        || (replacement_last.is_none() && !source_last_raw.matches(field.raw))
                    {
                        return Err(RewriteError::invalid(InvalidReason::Verification));
                    }
                } else {
                    state.last_raw = Some(RawFieldBytes::from_slice(field.raw)?);
                }
            },
            3 | 11 => scan_save_token_component(
                field.bytes()?,
                field.number == 3,
                batch,
                mode,
                state,
                expected.map(|(_, _, root, _)| root),
                budget,
                2,
            )?,
            8 => {
                let value = field.varint()?;
                if state.root_token.replace(value).is_some() {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
            },
            _ => {},
        }
    }

    if state.last.is_none_or(|value| value == 0) {
        return Err(RewriteError::invalid(match mode {
            SaveTokenScanMode::Source => InvalidReason::InvalidIdentifier,
            SaveTokenScanMode::Verification => InvalidReason::Verification,
        }));
    }
    if let Some((_, source_last, expected_root, replacement_last)) = expected {
        if state.last != Some(replacement_last.unwrap_or(source_last))
            || state.root_token != Some(expected_root)
        {
            return Err(RewriteError::invalid(InvalidReason::Verification));
        }
    }

    let view: projection::PackageMetadataArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_last_object_identifier() || view.last_object_identifier != state.last.unwrap() {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    if view.save_token != state.root_token {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    Ok(())
}

fn scan_save_token_component<'source>(
    source: &'source [u8],
    current: bool,
    batch: SaveTokenBatch<'source>,
    mode: SaveTokenScanMode,
    state: &mut SaveTokenScanState,
    expected_root: Option<u64>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.component()?;
    budget.message(source, depth)?;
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

    if !current {
        return Ok(());
    }

    for (index, selector) in batch.components.iter().copied().enumerate() {
        budget.work(
            selector
                .locator
                .len()
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )?;
        let matched = &mut state.selectors[index];
        if identifier == selector.identifier {
            matched.identifier = checked_add(matched.identifier, 1)?;
        }
        if effective_locator == selector.locator {
            matched.locator = checked_add(matched.locator, 1)?;
        }
        if identifier == selector.identifier && effective_locator == selector.locator {
            matched.exact = checked_add(matched.exact, 1)?;
            matched.token = token;
            if matches!(mode, SaveTokenScanMode::Verification) && token != expected_root {
                return Err(RewriteError::invalid(InvalidReason::Verification));
            }
        }
    }
    Ok(())
}

pub(super) fn save_token_output_size(
    source: &[u8],
    batch: SaveTokenBatch<'_>,
    new_root: u64,
    budget: &mut Budget,
) -> Result<usize, RewriteError> {
    budget.message(source, 1)?;
    let mut output = 0usize;
    let mut has_root_token = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            3 | 11 => {
                let payload = field.bytes()?;
                let (new_len, _selected) = save_token_component_size(
                    payload,
                    field.number == 3,
                    batch,
                    new_root,
                    budget,
                    2,
                )?;
                output = checked_add(
                    output,
                    if new_len == payload.len() {
                        field.raw.len()
                    } else {
                        length_delimited_field_len(field.number, new_len)?
                    },
                )?;
            },
            8 => {
                let _ = field.varint()?;
                has_root_token = true;
                output = checked_add(output, varint_field_len(8, new_root))?;
            },
            _ => output = checked_add(output, field.raw.len())?,
        }
    }
    if !has_root_token {
        output = checked_add(output, varint_field_len(8, new_root))?;
    }
    Ok(output)
}

fn save_token_component_size(
    source: &[u8],
    current: bool,
    batch: SaveTokenBatch<'_>,
    new_root: u64,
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
    let mut selected = false;
    for selector in batch.components.iter().copied() {
        budget.work(
            selector
                .locator
                .len()
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )?;
        selected |= selector.identifier == identifier && selector.locator == effective_locator;
    }
    if selected {
        if let Some(raw) = token_raw {
            output = output
                .checked_sub(raw.len())
                .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
        }
        output = checked_add(output, varint_field_len(12, new_root))?;
    }
    Ok((output, selected))
}

fn save_token_component_output_pass(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.message(source, depth)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                let _ = field.varint()?;
            },
            2 | 3 => {
                let _ = strict_utf8(field.bytes()?)?;
            },
            12 => {
                let _ = field.varint()?;
            },
            _ => {},
        }
    }
    Ok(())
}

fn precharge_save_token_candidate_component(
    source: &[u8],
    current: bool,
    batch: SaveTokenBatch<'_>,
    new_root: u64,
    budget: &mut Budget,
    depth: u32,
) -> Result<(usize, bool), RewriteError> {
    budget.component()?;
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
                let value = field.varint()?;
                if token_raw.replace((value, field.raw)).is_some() {
                    return Err(RewriteError::invalid(InvalidReason::DuplicateSaveToken));
                }
            },
            _ => {},
        }
        output = checked_add(output, field.raw.len())?;
    }
    if !current {
        budget.message_len(output, depth)?;
        return Ok((output, false));
    }
    let identifier = identifier
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    let preferred_locator =
        preferred_locator.ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let effective_locator = locator.unwrap_or(preferred_locator);
    let mut selected = false;
    for selector in batch.components.iter().copied() {
        budget.work(
            selector
                .locator
                .len()
                .checked_add(1)
                .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        )?;
        selected |= identifier == selector.identifier && effective_locator == selector.locator;
    }
    if selected && token_raw.is_none() {
        budget.field()?;
    }
    if selected {
        if let Some((_token, raw)) = token_raw {
            output = output
                .checked_sub(raw.len())
                .ok_or_else(|| RewriteError::invalid(InvalidReason::Verification))?;
        }
        output = checked_add(output, varint_field_len(12, new_root))?;
    }
    budget.message_len(output, depth)?;
    Ok((output, selected))
}

pub(super) fn precharge_save_token_rewrite_and_verification(
    source: &[u8],
    batch: SaveTokenBatch<'_>,
    new_root: u64,
    output_size: usize,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    let measured = budget.clone();
    budget.message(source, 1)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if field.number == 3 {
            let payload = field.bytes()?;
            let (_size, selected) =
                save_token_component_size(payload, true, batch, new_root, budget, 2)?;
            if selected {
                save_token_component_output_pass(payload, budget, 2)?;
            }
        }
    }

    budget.source_phase = false;
    budget.message_len(output_size, 1)?;
    let mut has_root_token = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        if field.number == 8 {
            has_root_token = true;
        }
        if !matches!(field.number, 3 | 11) {
            continue;
        }
        let payload = field.bytes()?;
        let (_candidate_len, _selected) = precharge_save_token_candidate_component(
            payload,
            field.number == 3,
            batch,
            new_root,
            budget,
            2,
        )?;
    }
    if !has_root_token {
        budget.field()?;
    }
    budget.preflight_repeat_delta(&measured)?;
    Ok(())
}

pub(super) fn rewrite_save_token_into(
    source: &[u8],
    batch: SaveTokenBatch<'_>,
    new_root: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
) -> Result<(), RewriteError> {
    budget.message(source, 1)?;
    let mut has_root_token = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            8 => {
                let _ = field.varint()?;
                has_root_token = true;
                put_varint_field(output, 8, new_root);
            },
            3 => rewrite_save_token_component(field, true, batch, new_root, output, budget, 2)?,
            11 => output.extend_from_slice(field.raw),
            _ => output.extend_from_slice(field.raw),
        }
    }
    if !has_root_token {
        put_varint_field(output, 8, new_root);
    }
    Ok(())
}

fn rewrite_save_token_component(
    field: Field<'_>,
    current: bool,
    batch: SaveTokenBatch<'_>,
    new_root: u64,
    output: &mut Vec<u8>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), RewriteError> {
    let source = field.bytes()?;
    let (size, selected) =
        save_token_component_size(source, current, batch, new_root, budget, depth)?;
    if !selected {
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
        match nested.number {
            1 => {
                let _ = nested.varint()?;
                output.extend_from_slice(nested.raw);
            },
            2 => {
                let _ = strict_utf8(nested.bytes()?)?;
                output.extend_from_slice(nested.raw);
            },
            3 => {
                let _ = strict_utf8(nested.bytes()?)?;
                output.extend_from_slice(nested.raw);
            },
            12 => {
                let _ = nested.varint()?;
                token_seen = true;
                put_varint_field(output, 12, new_root);
            },
            _ => output.extend_from_slice(nested.raw),
        }
    }
    if selected && !token_seen {
        put_varint_field(output, 12, new_root);
    }
    Ok(())
}
