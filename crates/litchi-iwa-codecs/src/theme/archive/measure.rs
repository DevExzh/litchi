use super::{
    APPLICATION_PRESETS_FIELD, Budget, CHART_PRESETS_FIELD, COLOR_PRESETS_FIELD,
    DOCUMENT_STYLESHEET_FIELD, DRAWING_PRESETS_FIELD, DecodeError, DecodeLimit, EXTENSION_FIELDS,
    FieldPatch, LEGACY_STYLESHEET_FIELD, NEW_PRESET_UUIDS_FIELD, OLD_PRESET_UUIDS_FIELD, Preflight,
    ReferenceFields, RewriteExecutionLimits, RewriteExecutionRequirements, TABLE_PRESETS_FIELD,
    TEXT_PRESETS_FIELD, THEME_IDENTIFIER_FIELD, THEME_SUPER_FIELD, ThemeArchiveSnapshot,
    ThemeArchiveWrite, ThemeExtension, ThemeReferenceSnapshot, encoded_field_len,
    encoded_reference_field_len, encoded_varint_field_len, extension_field, extension_from_field,
    extension_index, field_overflow, measure_reference_list_payload, next_field, output_overflow,
    scan_fields, size_of, str, validate_color, validate_reference, validate_theme_extension,
    validate_uuid, work_overflow,
};

pub(super) fn measure_rewrite(
    source: &[u8],
    preflight: Preflight<'_>,
    write: ThemeArchiveWrite<'_>,
    budget: &mut Budget,
) -> Result<(usize, usize), DecodeError> {
    let inner_before = budget.fields;
    let inner_bytes = measure_inner(preflight.theme, write, budget)?;
    let inner_fields = budget.fields.saturating_sub(inner_before);
    let maximum = budget.options.max_output_bytes;
    let mut output_bytes = 0usize;
    scan_fields(source, 1, None, budget, |field| {
        if field.number == THEME_SUPER_FIELD {
            output_bytes = output_bytes
                .checked_add(encoded_field_len(THEME_SUPER_FIELD, inner_bytes))
                .ok_or_else(|| output_overflow(maximum))?;
        } else {
            output_bytes = output_bytes
                .checked_add(field.span.end - field.span.start)
                .ok_or_else(|| output_overflow(maximum))?;
        }
        Ok(())
    })?;
    let _ = inner_fields;
    Ok((inner_bytes, output_bytes))
}

fn measure_inner(
    theme: &[u8],
    write: ThemeArchiveWrite<'_>,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let maximum = budget.options.max_output_bytes;
    let mut output_bytes = 0usize;
    let mut emitted = [false; 8];
    let mut pending_reference_list = None;
    scan_fields(theme, 2, None, budget, |field| {
        if let Some((index, patch)) = patch_for(write, field.number) {
            match patch {
                FieldPatch::Preserve => {
                    output_bytes = output_bytes
                        .checked_add(field.span.end - field.span.start)
                        .ok_or_else(|| output_overflow(maximum))?;
                },
                FieldPatch::Clear => {},
                FieldPatch::Replace(payload) => {
                    if !emitted[index] {
                        output_bytes = output_bytes
                            .checked_add(encoded_field_len(field.number, payload.len()))
                            .ok_or_else(|| output_overflow(maximum))?;
                        emitted[index] = true;
                    }
                },
                FieldPatch::ReferenceList { .. } => {
                    if !emitted[index] {
                        pending_reference_list = Some((field.number, field.span, patch));
                        emitted[index] = true;
                    }
                },
            }
        } else {
            output_bytes = output_bytes
                .checked_add(field.span.end - field.span.start)
                .ok_or_else(|| output_overflow(maximum))?;
        }
        Ok(())
    })?;
    if let Some((
        outer_field_number,
        span,
        FieldPatch::ReferenceList {
            field_number,
            references,
            ..
        },
    )) = pending_reference_list
    {
        let payload_bytes = measure_reference_list_payload(
            span.payload(theme),
            field_number,
            references,
            Some(budget),
        )?;
        if payload_bytes != 0 {
            output_bytes = output_bytes
                .checked_add(encoded_field_len(outer_field_number, payload_bytes))
                .ok_or_else(|| output_overflow(maximum))?;
        }
    }
    for (index, patch) in all_patches(write).iter().copied().enumerate() {
        if !emitted[index] {
            match patch {
                FieldPatch::Replace(payload) => {
                    output_bytes = output_bytes
                        .checked_add(encoded_field_len(patch_field(index), payload.len()))
                        .ok_or_else(|| output_overflow(maximum))?;
                },
                FieldPatch::ReferenceList {
                    field_number,
                    references,
                    ..
                } => {
                    let payload_bytes = measure_reference_list_payload(
                        &[],
                        field_number,
                        references,
                        Some(budget),
                    )?;
                    if payload_bytes != 0 {
                        output_bytes = output_bytes
                            .checked_add(encoded_field_len(patch_field(index), payload_bytes))
                            .ok_or_else(|| output_overflow(maximum))?;
                    }
                },
                FieldPatch::Preserve | FieldPatch::Clear => {},
            }
        }
    }
    Ok(output_bytes)
}

/// Account the linear field traversals performed by the allocation-free
/// emitter. Unknown groups remain one source span here; strict nested
/// validation is charged separately by the candidate readback pass.
pub(super) fn account_emission(
    wrapper: &[u8],
    theme: &[u8],
    write: ThemeArchiveWrite<'_>,
    output_bytes: usize,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    account_linear_fields(theme, budget)?;
    account_linear_fields(wrapper, budget)?;
    account_linear_fields(theme, budget)?;
    account_emission_reference_walks(theme, write, budget)?;
    budget.charge_work(output_bytes)
}

/// Account the repeated reference-list walks performed by the allocation-free
/// emitter. `emit_wrapper` measures the inner message once, then `emit_inner`
/// measures and emits it again; all three passes use the duplicate/reorder
/// matcher even though their runtime budget parameter is deliberately absent.
fn account_emission_reference_walks(
    theme: &[u8],
    write: ThemeArchiveWrite<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let mut emitted = [false; 8];
    let mut cursor = 0usize;
    while cursor < theme.len() {
        let field = next_field(theme, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
        if let Some((
            index,
            FieldPatch::ReferenceList {
                field_number,
                references,
                ..
            },
        )) = patch_for(write, field.number)
        {
            if emitted[index] {
                continue;
            }
            emitted[index] = true;
            let source = &theme[field.span.payload_start..field.span.payload_end];
            // One sizing pass belongs to the wrapper measurement and one to
            // `emit_inner`'s own measurement. The final emitter walk runs
            // only when that second measurement produces a field payload.
            let first =
                measure_reference_list_payload(source, field_number, references, Some(budget))?;
            let second =
                measure_reference_list_payload(source, field_number, references, Some(budget))?;
            if second != first {
                return Err(DecodeError::projection());
            }
            if second != 0 {
                let third =
                    measure_reference_list_payload(source, field_number, references, Some(budget))?;
                if third != second {
                    return Err(DecodeError::projection());
                }
            }
        }
    }
    for (index, patch) in all_patches(write).iter().copied().enumerate() {
        if emitted[index] {
            continue;
        }
        if let FieldPatch::ReferenceList {
            field_number,
            references,
            ..
        } = patch
        {
            let first =
                measure_reference_list_payload(&[], field_number, references, Some(budget))?;
            let second =
                measure_reference_list_payload(&[], field_number, references, Some(budget))?;
            if second != first {
                return Err(DecodeError::projection());
            }
            if second != 0 {
                let third =
                    measure_reference_list_payload(&[], field_number, references, Some(budget))?;
                if third != second {
                    return Err(DecodeError::projection());
                }
            }
        }
    }
    Ok(())
}

fn account_linear_fields(source: &[u8], budget: &mut Budget) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    while cursor < source.len() {
        let field = next_field(source, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
        budget.field()?;
        budget.charge_work(field.span.end - field.span.start)?;
    }
    Ok(())
}

/// Precharge strict candidate readback without materializing the candidate.
/// Replacements are represented by encoded lengths and validated through the
/// same bounded nested passes used by ingress.
pub(super) fn account_candidate_readback(
    source: &[u8],
    preflight: Preflight<'_>,
    write: ThemeArchiveWrite<'_>,
    inner_bytes: usize,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    account_candidate_wrapper(source, inner_bytes, budget)?;
    account_candidate_base(preflight.theme, write, budget)
}

fn account_candidate_wrapper(
    source: &[u8],
    inner_bytes: usize,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    while cursor < source.len() {
        let field = next_field(source, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
        if field.number == THEME_SUPER_FIELD {
            budget.field()?;
            budget.charge_work(encoded_field_len(THEME_SUPER_FIELD, inner_bytes))?;
        } else {
            account_preserved_field(&source[field.span.start..field.span.end], 1, budget)?;
        }
    }
    Ok(())
}

fn account_candidate_base(
    theme: &[u8],
    write: ThemeArchiveWrite<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let mut present = [false; 8];
    let mut cursor = 0usize;
    while cursor < theme.len() {
        let field = next_field(theme, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
        if let Some((index, patch)) = patch_for(write, field.number) {
            present[index] = true;
            match patch {
                FieldPatch::Preserve => {
                    account_preserved_field(&theme[field.span.start..field.span.end], 2, budget)?;
                    validate_candidate_nested(
                        field.number,
                        &theme[field.span.payload_start..field.span.payload_end],
                        3,
                        budget,
                    )?;
                },
                FieldPatch::Clear => {},
                FieldPatch::Replace(payload) => {
                    account_replacement_field(field.number, payload, budget)?;
                    validate_candidate_nested(field.number, payload, 3, budget)?;
                },
                FieldPatch::ReferenceList {
                    extension,
                    field_number,
                    references,
                } => {
                    account_reference_list_candidate(
                        field.number,
                        extension,
                        field.span.payload(theme),
                        field_number,
                        references,
                        budget,
                    )?;
                },
            }
        } else {
            account_preserved_field(&theme[field.span.start..field.span.end], 2, budget)?;
        }
    }
    for (index, patch) in all_patches(write).iter().copied().enumerate() {
        if present[index] {
            continue;
        }
        match patch {
            FieldPatch::Replace(payload) => {
                let number = patch_field(index);
                account_replacement_field(number, payload, budget)?;
                validate_candidate_nested(number, payload, 3, budget)?;
            },
            FieldPatch::ReferenceList {
                extension,
                field_number,
                references,
            } => {
                account_reference_list_candidate(
                    patch_field(index),
                    extension,
                    &[],
                    field_number,
                    references,
                    budget,
                )?;
            },
            FieldPatch::Preserve | FieldPatch::Clear => {},
        }
    }
    Ok(())
}

fn account_replacement_field(
    number: u32,
    payload: &[u8],
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.field()?;
    budget.charge_work(encoded_field_len(number, payload.len()))
}

fn account_reference_list_candidate(
    outer_field_number: u32,
    extension: ThemeExtension,
    source: &[u8],
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let payload_bytes =
        measure_reference_list_payload(source, field_number, references, Some(budget))?;
    if payload_bytes == 0 {
        return Ok(());
    }
    budget.field()?;
    budget.charge_work(encoded_field_len(outer_field_number, payload_bytes))?;
    // Unknown and retained source records receive the same strict validation
    // pass as an ordinary extension replacement. Canonical replacement
    // records are charged separately below without allocating a temporary
    // encoded payload.
    validate_theme_extension(source, extension_field(extension), 3, budget)?;
    for reference in references {
        account_reference_snapshot(*reference, 4, budget)?;
    }
    Ok(())
}

fn account_reference_snapshot(
    reference: ThemeReferenceSnapshot,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.observe_depth(depth)?;
    let identifier = encoded_varint_field_len(1, reference.identifier);
    budget.field()?;
    budget.charge_work(identifier)?;
    if let Some(value) = reference.deprecated_type {
        budget.field()?;
        budget.charge_work(encoded_varint_field_len(2, value as i64 as u64))?;
    }
    if let Some(value) = reference.deprecated_is_external {
        budget.field()?;
        budget.charge_work(encoded_varint_field_len(3, u64::from(value)))?;
    }
    Ok(())
}

fn account_preserved_field(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let mut cursor = 0usize;
    let field = next_field(source, &mut cursor)
        .ok_or_else(|| DecodeError::invalid("theme source changed after preflight"))?;
    if field.wire_type == 3 {
        // Strict ingress recursively counts fields inside unknown groups.
        scan_fields(source, depth, None, budget, |_| Ok(()))?;
    } else {
        budget.field()?;
        budget.charge_work(source.len())?;
    }
    Ok(())
}

fn validate_candidate_nested(
    number: u32,
    payload: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    match number {
        LEGACY_STYLESHEET_FIELD | DOCUMENT_STYLESHEET_FIELD => {
            validate_reference(payload, depth, budget)
        },
        OLD_PRESET_UUIDS_FIELD | NEW_PRESET_UUIDS_FIELD => validate_uuid(payload, depth, budget),
        COLOR_PRESETS_FIELD => validate_color(payload, depth, budget),
        DRAWING_PRESETS_FIELD
        | TEXT_PRESETS_FIELD
        | CHART_PRESETS_FIELD
        | TABLE_PRESETS_FIELD
        | APPLICATION_PRESETS_FIELD => validate_theme_extension(payload, number, depth, budget),
        _ => Ok(()),
    }
}

/// Account the `ReferenceFields` replay used by semantic no-op verification.
/// The strict source pass has already validated the extension, so this helper
/// only charges the additional outer and nested scans plus scalar comparisons
/// performed by the borrowed iterator.
pub(super) fn account_reference_fields_match(
    payload: Option<&[u8]>,
    field_number: u32,
    references: &[ThemeReferenceSnapshot],
    budget: &mut Budget,
) -> Result<bool, DecodeError> {
    let Some(payload) = payload else {
        budget.charge_work(
            references
                .len()
                .checked_mul(size_of::<ThemeReferenceSnapshot>())
                .ok_or_else(|| work_overflow(usize::MAX))?,
        )?;
        return Ok(references.is_empty());
    };

    // ReferenceFields reparses the extension envelope and then reparses each
    // selected TSP.Reference record while producing its semantic snapshot.
    account_linear_fields(payload, budget)?;
    let mut cursor = 0usize;
    while cursor < payload.len() {
        let field = next_field(payload, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme extension source changed after match"))?;
        if field.number == field_number {
            scan_fields(field.span.payload(payload), 4, None, budget, |_| Ok(()))?;
        }
    }
    budget.charge_work(
        references
            .len()
            .checked_mul(size_of::<ThemeReferenceSnapshot>())
            .ok_or_else(|| work_overflow(usize::MAX))?,
    )?;
    Ok(ReferenceFields::new(payload, field_number).eq(references.iter().copied()))
}

pub(super) fn account_matches_write(
    snapshot: ThemeArchiveSnapshot<'_>,
    write: ThemeArchiveWrite<'_>,
    budget: &mut Budget,
) -> Result<bool, DecodeError> {
    let mut matches = account_patch_match(snapshot.legacy_stylesheet(), write.legacy, budget)?;
    matches &= account_patch_match(
        snapshot.theme_identifier().map(str::as_bytes),
        write.identifier,
        budget,
    )?;
    matches &= account_patch_match(snapshot.document_stylesheet(), write.document, budget)?;
    for (index, patch) in write.extensions.iter().copied().enumerate() {
        let current = snapshot_extension_payload(
            snapshot,
            extension_from_field(EXTENSION_FIELDS[index]).expect("known extension field"),
        );
        match patch {
            FieldPatch::ReferenceList {
                field_number,
                references,
                ..
            } => {
                matches &=
                    account_reference_fields_match(current, field_number, references, budget)?;
            },
            patch => {
                matches &= account_patch_match(current, patch, budget)?;
            },
        }
    }
    Ok(matches)
}

fn account_patch_match(
    current: Option<&[u8]>,
    patch: FieldPatch<'_>,
    budget: &mut Budget,
) -> Result<bool, DecodeError> {
    match patch {
        FieldPatch::Preserve => Ok(true),
        FieldPatch::Clear => Ok(current.is_none()),
        FieldPatch::Replace(value) => {
            // Slice equality may inspect every replacement byte before the
            // semantic match is decided. The write-validation pass already
            // admits the replacement itself; charge this comparison replay
            // separately.
            budget.charge_work(value.len())?;
            Ok(current == Some(value))
        },
        FieldPatch::ReferenceList { .. } => Ok(false),
    }
}

fn account_patch_comparison(patch: FieldPatch<'_>, budget: &mut Budget) -> Result<(), DecodeError> {
    if let FieldPatch::Replace(value) = patch {
        budget.charge_work(value.len())?;
    }
    Ok(())
}

/// Precharge the semantic match against the candidate extension payload. The
/// source extension is an admitted upper bound for preserved unknown fields;
/// requested references account for records added or reordered by the write.
pub(super) fn account_candidate_matches_write(
    theme: &[u8],
    write: ThemeArchiveWrite<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    account_patch_comparison(write.legacy, budget)?;
    account_patch_comparison(write.identifier, budget)?;
    account_patch_comparison(write.document, budget)?;
    for patch in write.extensions.iter().copied() {
        account_patch_comparison(patch, budget)?;
    }
    let mut present = [false; 5];
    let mut cursor = 0usize;
    while cursor < theme.len() {
        let field = next_field(theme, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme source changed after match admission"))?;
        let Some(index) = extension_index(field.number) else {
            continue;
        };
        let FieldPatch::ReferenceList {
            field_number,
            references,
            ..
        } = write.extensions[index]
        else {
            continue;
        };
        if present[index] {
            continue;
        }
        present[index] = true;
        let source = field.span.payload(theme);
        validate_theme_extension(source, field.number, 3, budget)?;
        account_linear_fields(source, budget)?;
        for reference in references {
            budget.field()?;
            budget.charge_work(encoded_reference_field_len(field_number, *reference))?;
            account_reference_snapshot(*reference, 4, budget)?;
        }
    }
    for (index, patch) in write.extensions.iter().copied().enumerate() {
        if present[index] {
            continue;
        }
        if let FieldPatch::ReferenceList {
            field_number,
            references,
            ..
        } = patch
        {
            for reference in references {
                budget.field()?;
                budget.charge_work(encoded_reference_field_len(field_number, *reference))?;
                account_reference_snapshot(*reference, 4, budget)?;
            }
        }
    }
    Ok(())
}

pub(super) fn snapshot_extension_payload<'source>(
    snapshot: ThemeArchiveSnapshot<'source>,
    extension: ThemeExtension,
) -> Option<&'source [u8]> {
    match extension {
        ThemeExtension::Drawing => snapshot.drawing_presets(),
        ThemeExtension::Text => snapshot.text_presets(),
        ThemeExtension::Chart => snapshot.chart_presets(),
        ThemeExtension::Table => snapshot.table_presets(),
        ThemeExtension::Application => snapshot.application_presets(),
    }
}

pub(super) fn account_reference_projection<T, I, F>(
    snapshot: ThemeArchiveSnapshot<'_>,
    selectors: I,
    route: &F,
    budget: &mut Budget,
) -> Result<usize, DecodeError>
where
    I: IntoIterator<Item = T>,
    F: Fn(T) -> (ThemeExtension, u32),
{
    let mut count = 0usize;
    for selector in selectors {
        let (extension, field_number) = route(selector);
        // Charge the route itself so a caller cannot submit an arbitrarily
        // large selector slice outside the source-derived field ceiling.
        budget.field()?;
        let Some(payload) = snapshot_extension_payload(snapshot, extension) else {
            continue;
        };
        let mut cursor = 0usize;
        while cursor < payload.len() {
            let field = next_field(payload, &mut cursor)
                .ok_or_else(|| DecodeError::invalid("theme extension source changed after scan"))?;
            budget.field()?;
            budget.charge_work(field.span.end - field.span.start)?;
            if field.number == field_number {
                count = count
                    .checked_add(1)
                    .ok_or_else(|| field_overflow(usize::MAX))?;
                // The projection copies the typed scalar values out of the
                // nested record after the outer field walk.
                budget.charge_work(field.span.payload(payload).len())?;
            }
        }
    }
    Ok(count)
}

pub(super) fn patch_for(
    write: ThemeArchiveWrite<'_>,
    field_number: u32,
) -> Option<(usize, FieldPatch<'_>)> {
    match field_number {
        LEGACY_STYLESHEET_FIELD => Some((0, write.legacy)),
        THEME_IDENTIFIER_FIELD => Some((1, write.identifier)),
        DOCUMENT_STYLESHEET_FIELD => Some((2, write.document)),
        DRAWING_PRESETS_FIELD => Some((3, write.extensions[0])),
        TEXT_PRESETS_FIELD => Some((4, write.extensions[1])),
        CHART_PRESETS_FIELD => Some((5, write.extensions[2])),
        TABLE_PRESETS_FIELD => Some((6, write.extensions[3])),
        APPLICATION_PRESETS_FIELD => Some((7, write.extensions[4])),
        _ => None,
    }
}

pub(super) fn all_patches(write: ThemeArchiveWrite<'_>) -> [FieldPatch<'_>; 8] {
    [
        write.legacy,
        write.identifier,
        write.document,
        write.extensions[0],
        write.extensions[1],
        write.extensions[2],
        write.extensions[3],
        write.extensions[4],
    ]
}

pub(super) fn patch_field(index: usize) -> u32 {
    match index {
        0 => LEGACY_STYLESHEET_FIELD,
        1 => THEME_IDENTIFIER_FIELD,
        2 => DOCUMENT_STYLESHEET_FIELD,
        index => EXTENSION_FIELDS[index - 3],
    }
}

pub(super) fn ensure_requirements(
    requirements: RewriteExecutionRequirements,
    limits: RewriteExecutionLimits,
) -> Result<(), DecodeError> {
    let checks = [
        (
            DecodeLimit::OutputBytes,
            requirements.output_bytes,
            limits.output_bytes,
        ),
        (DecodeLimit::Fields, requirements.fields, limits.fields),
        (
            DecodeLimit::WorkBytes,
            requirements.work_bytes,
            limits.work_bytes,
        ),
        (
            DecodeLimit::Nesting,
            requirements.max_depth as usize,
            limits.max_depth as usize,
        ),
        (
            DecodeLimit::Allocations,
            requirements.allocations,
            limits.allocations,
        ),
        (
            DecodeLimit::RetainedBytes,
            requirements.retained_bytes,
            limits.retained_bytes,
        ),
        (
            DecodeLimit::ScratchBytes,
            requirements.scratch_bytes,
            limits.scratch_bytes,
        ),
    ];
    for (limit, observed, maximum) in checks {
        if observed > maximum {
            return Err(DecodeError::resource(limit, observed, maximum));
        }
    }
    Ok(())
}
