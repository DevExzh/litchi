use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, Patch, THEME_DEFAULT_TEMPLATE_FIELD,
    THEME_DEFAULT_TEMPLATE_GUESS_FIELD, THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD,
    THEME_LIVE_VIDEO_FIELD, THEME_SUPER_FIELD, THEME_TEMPLATES_FIELD, THEME_UUID_FIELD,
    ThemeArchiveWrite, ThemeReferenceSnapshot, checked_add, encoded_field_len,
    encoded_reference_field_len, encoded_reference_payload_len, next_field, next_field_unchecked,
    reference_field_count, reference_field_count_from_payload, reference_snapshot_unchecked,
    selected_index,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct RewritePlan {
    pub(super) output_len: usize,
    pub(super) source_fields: usize,
    pub(super) output_fields: usize,
    pub(super) source_template_payload_bytes: usize,
    pub(super) output_template_payload_bytes: usize,
    pub(super) output_selected_nested_bytes: usize,
}

pub(super) fn measure_rewrite(
    source: &[u8],
    write: ThemeArchiveWrite<'_>,
    options: DecodeOptions,
) -> Result<RewritePlan, DecodeError> {
    let mut budget = Budget::new(options);
    budget.charge_work(source.len())?;
    let mut cursor = 0usize;
    let mut output_len = 0usize;
    let mut source_fields = 0usize;
    let mut output_fields = 0usize;
    let mut source_template_payload_bytes = 0usize;
    let mut output_template_payload_bytes = 0usize;
    let mut output_selected_nested_bytes = 0usize;
    let mut seen_templates = false;
    let mut seen = [false; 6];
    loop {
        let fields_before = budget.fields;
        let Some(field) = next_field(source, &mut cursor, 1, &mut budget)? else {
            break;
        };
        let mut field_cost = budget.fields - fields_before;
        if matches!(
            field.number,
            THEME_TEMPLATES_FIELD
                | THEME_DEFAULT_TEMPLATE_FIELD
                | THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD
                | THEME_LIVE_VIDEO_FIELD
        ) {
            if let Some(payload) = field.payload {
                field_cost = field_cost
                    .checked_add(reference_field_count_from_payload(payload)?)
                    .ok_or_else(|| {
                        DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
                    })?;
            }
        }
        source_fields = source_fields.checked_add(field_cost).ok_or_else(|| {
            DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
        })?;
        if field.number == THEME_TEMPLATES_FIELD {
            let payload = field.payload.unwrap_or_default();
            source_template_payload_bytes = source_template_payload_bytes
                .checked_add(payload.len())
                .ok_or_else(|| {
                    DecodeError::resource(
                        DecodeLimit::WorkBytes,
                        usize::MAX,
                        options.max_work_bytes,
                    )
                })?;
            if let Some(templates) = write.templates {
                if seen_templates {
                    continue;
                }
                seen_templates = true;
                for (index, reference) in templates.iter().copied().enumerate() {
                    let raw =
                        raw_template_for_desired(source, templates, index, Some(&mut budget))?;
                    let (field_len, payload_len, nested_fields) =
                        template_emission_metrics(raw, reference)?;
                    output_len = checked_add(output_len, field_len, options.max_output_bytes)?;
                    output_fields =
                        output_fields
                            .checked_add(1 + nested_fields)
                            .ok_or_else(|| {
                                DecodeError::resource(
                                    DecodeLimit::Fields,
                                    usize::MAX,
                                    options.max_fields,
                                )
                            })?;
                    output_template_payload_bytes = output_template_payload_bytes
                        .checked_add(payload_len)
                        .ok_or_else(|| {
                            DecodeError::resource(
                                DecodeLimit::WorkBytes,
                                usize::MAX,
                                options.max_work_bytes,
                            )
                        })?;
                }
                continue;
            }
            output_len = checked_add(output_len, field.raw.len(), options.max_output_bytes)?;
            output_fields = output_fields
                .checked_add(1 + reference_field_count_from_payload(payload)?)
                .ok_or_else(|| {
                    DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
                })?;
            output_template_payload_bytes = output_template_payload_bytes
                .checked_add(payload.len())
                .ok_or_else(|| {
                    DecodeError::resource(
                        DecodeLimit::WorkBytes,
                        usize::MAX,
                        options.max_work_bytes,
                    )
                })?;
            continue;
        }
        let replacement = replacement_for_field(write, field.number);
        if let Some(replacement) = replacement {
            let index = selected_index(field.number).unwrap_or(0);
            if seen[index] {
                continue;
            }
            seen[index] = true;
            match replacement {
                Replacement::Bytes(patch) => match patch {
                    Patch::Preserve => {
                        output_len =
                            checked_add(output_len, field.raw.len(), options.max_output_bytes)?;
                        output_fields = output_fields.checked_add(field_cost).ok_or_else(|| {
                            DecodeError::resource(
                                DecodeLimit::Fields,
                                usize::MAX,
                                options.max_fields,
                            )
                        })?;
                    },
                    Patch::Clear => {},
                    Patch::Replace(payload) => {
                        output_len = checked_add(
                            output_len,
                            encoded_field_len(field.number, payload.len())?,
                            options.max_output_bytes,
                        )?;
                        output_fields = output_fields.checked_add(1).ok_or_else(|| {
                            DecodeError::resource(
                                DecodeLimit::Fields,
                                usize::MAX,
                                options.max_fields,
                            )
                        })?;
                    },
                },
                Replacement::Reference(patch) => match patch {
                    Patch::Preserve => {
                        output_len =
                            checked_add(output_len, field.raw.len(), options.max_output_bytes)?;
                        let payload = field.payload.unwrap_or_default();
                        output_fields = output_fields
                            .checked_add(1 + reference_field_count_from_payload(payload)?)
                            .ok_or_else(|| {
                                DecodeError::resource(
                                    DecodeLimit::Fields,
                                    usize::MAX,
                                    options.max_fields,
                                )
                            })?;
                        output_selected_nested_bytes = output_selected_nested_bytes
                            .checked_add(payload.len())
                            .ok_or_else(|| {
                                DecodeError::resource(
                                    DecodeLimit::WorkBytes,
                                    usize::MAX,
                                    options.max_work_bytes,
                                )
                            })?;
                    },
                    Patch::Clear => {},
                    Patch::Replace(reference) => {
                        output_len = checked_add(
                            output_len,
                            encoded_reference_field_len(field.number, reference),
                            options.max_output_bytes,
                        )?;
                        output_fields = output_fields
                            .checked_add(1 + reference_field_count(reference))
                            .ok_or_else(|| {
                                DecodeError::resource(
                                    DecodeLimit::Fields,
                                    usize::MAX,
                                    options.max_fields,
                                )
                            })?;
                        output_selected_nested_bytes = output_selected_nested_bytes
                            .checked_add(encoded_reference_payload_len(reference))
                            .ok_or_else(|| {
                                DecodeError::resource(
                                    DecodeLimit::WorkBytes,
                                    usize::MAX,
                                    options.max_work_bytes,
                                )
                            })?;
                    },
                },
                Replacement::Bool(patch) => match patch {
                    Patch::Preserve => {
                        output_len =
                            checked_add(output_len, field.raw.len(), options.max_output_bytes)?;
                        output_fields = output_fields.checked_add(field_cost).ok_or_else(|| {
                            DecodeError::resource(
                                DecodeLimit::Fields,
                                usize::MAX,
                                options.max_fields,
                            )
                        })?;
                    },
                    Patch::Clear => {},
                    Patch::Replace(_) => {
                        output_len = checked_add(output_len, 2, options.max_output_bytes)?;
                        output_fields = output_fields.checked_add(1).ok_or_else(|| {
                            DecodeError::resource(
                                DecodeLimit::Fields,
                                usize::MAX,
                                options.max_fields,
                            )
                        })?;
                    },
                },
            }
            continue;
        }
        output_len = checked_add(output_len, field.raw.len(), options.max_output_bytes)?;
        output_fields = output_fields.checked_add(field_cost).ok_or_else(|| {
            DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
        })?;
    }
    if let Some(templates) = write.templates {
        if !seen_templates {
            for (index, reference) in templates.iter().copied().enumerate() {
                let raw = raw_template_for_desired(source, templates, index, Some(&mut budget))?;
                let (field_len, payload_len, nested_fields) =
                    template_emission_metrics(raw, reference)?;
                output_len = checked_add(output_len, field_len, options.max_output_bytes)?;
                output_fields = output_fields
                    .checked_add(1 + nested_fields)
                    .ok_or_else(|| {
                        DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
                    })?;
                output_template_payload_bytes = output_template_payload_bytes
                    .checked_add(payload_len)
                    .ok_or_else(|| {
                        DecodeError::resource(
                            DecodeLimit::WorkBytes,
                            usize::MAX,
                            options.max_work_bytes,
                        )
                    })?;
            }
        }
    }
    for (field_number, replacement) in absent_replacements(write, &seen) {
        match replacement {
            Replacement::Bytes(Patch::Replace(payload)) => {
                output_len = checked_add(
                    output_len,
                    encoded_field_len(field_number, payload.len())?,
                    options.max_output_bytes,
                )?;
                output_fields = output_fields.checked_add(1).ok_or_else(|| {
                    DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
                })?;
            },
            Replacement::Reference(Patch::Replace(reference)) => {
                output_len = checked_add(
                    output_len,
                    encoded_reference_field_len(field_number, reference),
                    options.max_output_bytes,
                )?;
                output_fields = output_fields
                    .checked_add(1 + reference_field_count(reference))
                    .ok_or_else(|| {
                        DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
                    })?;
                output_selected_nested_bytes = output_selected_nested_bytes
                    .checked_add(encoded_reference_payload_len(reference))
                    .ok_or_else(|| {
                        DecodeError::resource(
                            DecodeLimit::WorkBytes,
                            usize::MAX,
                            options.max_work_bytes,
                        )
                    })?;
            },
            Replacement::Bool(Patch::Replace(_)) => {
                output_len = checked_add(output_len, 2, options.max_output_bytes)?;
                output_fields = output_fields.checked_add(1).ok_or_else(|| {
                    DecodeError::resource(DecodeLimit::Fields, usize::MAX, options.max_fields)
                })?;
            },
            _ => {},
        }
    }
    Ok(RewritePlan {
        output_len,
        source_fields,
        output_fields,
        source_template_payload_bytes,
        output_template_payload_bytes,
        output_selected_nested_bytes,
    })
}

#[derive(Debug, Clone, Copy)]
pub(super) enum Replacement<'source> {
    Bytes(Patch<&'source [u8]>),
    Reference(Patch<ThemeReferenceSnapshot>),
    Bool(Patch<bool>),
}

pub(super) fn replacement_for_field(
    write: ThemeArchiveWrite<'_>,
    field_number: u32,
) -> Option<Replacement<'_>> {
    match field_number {
        THEME_SUPER_FIELD => Some(Replacement::Bytes(write.super_bytes)),
        THEME_UUID_FIELD => Some(Replacement::Bytes(match write.uuid {
            Patch::Preserve => Patch::Preserve,
            Patch::Clear => Patch::Clear,
            Patch::Replace(value) => Patch::Replace(value.as_bytes()),
        })),
        THEME_DEFAULT_TEMPLATE_FIELD => {
            Some(Replacement::Reference(write.default_template_slide_node))
        },
        THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD => Some(Replacement::Reference(
            write.default_template_slide_node_reference,
        )),
        THEME_DEFAULT_TEMPLATE_GUESS_FIELD => Some(Replacement::Bool(
            write.default_template_slide_node_is_our_best_guess,
        )),
        THEME_LIVE_VIDEO_FIELD => Some(Replacement::Reference(write.live_video_source_collection)),
        _ => None,
    }
}

pub(super) fn absent_replacements<'source>(
    write: ThemeArchiveWrite<'source>,
    seen: &[bool; 6],
) -> [(u32, Replacement<'source>); 6] {
    let mut replacements = [
        (THEME_SUPER_FIELD, Replacement::Bytes(write.super_bytes)),
        (
            THEME_UUID_FIELD,
            Replacement::Bytes(match write.uuid {
                Patch::Preserve => Patch::Preserve,
                Patch::Clear => Patch::Clear,
                Patch::Replace(value) => Patch::Replace(value.as_bytes()),
            }),
        ),
        (
            THEME_DEFAULT_TEMPLATE_FIELD,
            Replacement::Reference(write.default_template_slide_node),
        ),
        (
            THEME_DEFAULT_TEMPLATE_REFERENCE_FIELD,
            Replacement::Reference(write.default_template_slide_node_reference),
        ),
        (
            THEME_DEFAULT_TEMPLATE_GUESS_FIELD,
            Replacement::Bool(write.default_template_slide_node_is_our_best_guess),
        ),
        (
            THEME_LIVE_VIDEO_FIELD,
            Replacement::Reference(write.live_video_source_collection),
        ),
    ];
    for (index, (_, replacement)) in replacements.iter_mut().enumerate() {
        if seen[index] {
            *replacement = match *replacement {
                Replacement::Bytes(_) => Replacement::Bytes(Patch::Preserve),
                Replacement::Reference(_) => Replacement::Reference(Patch::Preserve),
                Replacement::Bool(_) => Replacement::Bool(Patch::Preserve),
            };
        }
    }
    replacements
}

/// Return the source template record corresponding to one desired semantic
/// reference and occurrence. Matching by semantic value keeps unknown nested
/// fields and their original scalar encodings source-owned during a semantic
/// no-op rewrite. A desired record that has no source counterpart is emitted
/// canonically by the caller.
pub(super) fn raw_template_for_desired<'source>(
    source: &'source [u8],
    templates: &[ThemeReferenceSnapshot],
    desired_index: usize,
    mut budget: Option<&mut Budget>,
) -> Result<Option<&'source [u8]>, DecodeError> {
    let desired = templates[desired_index];
    let desired_occurrence = templates[..desired_index]
        .iter()
        .filter(|reference| **reference == desired)
        .count();
    let mut occurrence = 0usize;
    let mut cursor = 0usize;
    let mut unmetered = Budget::new(DecodeOptions::internal_for(source.len()));
    while cursor < source.len() {
        let field = match budget.as_deref_mut() {
            Some(budget) => next_field(source, &mut cursor, 1, budget)?,
            None => next_field(source, &mut cursor, 1, &mut unmetered)?,
        };
        let Some(field) = field else { break };
        if let Some(budget) = budget.as_deref_mut() {
            budget.charge_work(field.raw.len())?;
        }
        if field.number != THEME_TEMPLATES_FIELD {
            continue;
        }
        let Some(payload) = field.payload else {
            continue;
        };
        if reference_snapshot_unchecked(payload) != Some(desired) {
            continue;
        }
        if occurrence == desired_occurrence {
            return Ok(Some(field.raw));
        }
        occurrence = occurrence
            .checked_add(1)
            .ok_or_else(|| DecodeError::resource(DecodeLimit::Fields, usize::MAX, usize::MAX))?;
    }
    Ok(None)
}

fn template_emission_metrics(
    raw: Option<&[u8]>,
    reference: ThemeReferenceSnapshot,
) -> Result<(usize, usize, usize), DecodeError> {
    if let Some(raw) = raw {
        let mut cursor = 0usize;
        let field = next_field_unchecked(raw, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("template source changed after scan"))?;
        let payload = field.payload.unwrap_or_default();
        return Ok((
            raw.len(),
            payload.len(),
            reference_field_count_from_payload(payload)?,
        ));
    }
    Ok((
        encoded_reference_field_len(THEME_TEMPLATES_FIELD, reference),
        encoded_reference_payload_len(reference),
        reference_field_count(reference),
    ))
}
