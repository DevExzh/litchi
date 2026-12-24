use super::{
    Budget, CAPTION_INFO_PLACEMENT_FIELD, CAPTION_INFO_SUPER_FIELD, CaptionInfoWrite,
    DRAWABLE_PARENT_FIELD, DecodeError, DecodeOptions, ParseItem, REFERENCE_IDENTIFIER_FIELD,
    RewriteReport, SHAPE_INFO_DEPRECATED_STORAGE_FIELD, SHAPE_INFO_OWNED_STORAGE_FIELD,
    SHAPE_INFO_SUPER_FIELD, SHAPE_STYLE_FIELD, SHAPE_SUPER_FIELD, decode_caption_info_with_budget,
    parse_strict_field, validate_decode_input,
};

/// Rewrite selected caption-info reference identifiers without generated
/// archive decode/encode.
///
/// Strict preflight and the hidden lazy projection validate the complete
/// source before any candidate bytes are allocated. The rewrite then copies
/// every unselected field span exactly, changing only canonical identifier
/// varints and the enclosing length prefixes required by those changes. A
/// strict readback validates the candidate before it is returned.
pub fn rewrite_caption_info(
    source: &[u8],
    write: CaptionInfoWrite<'_>,
    options: DecodeOptions,
) -> Result<Vec<u8>, DecodeError> {
    Ok(rewrite_caption_info_with_report(source, write, options)?.0)
}

/// Rewrite selected caption-info references and return exact byte accounting.
pub fn rewrite_caption_info_with_report(
    source: &[u8],
    write: CaptionInfoWrite<'_>,
    options: DecodeOptions,
) -> Result<(Vec<u8>, RewriteReport), DecodeError> {
    // Decode before measuring or allocating. This keeps malformed input and
    // resource refusal failure-atomic from the caller's perspective.
    validate_decode_input(source, options)?;
    let mut budget = Budget::new(options);
    decode_caption_info_with_budget(source, options, &mut budget)?;
    let mut changed = 0usize;
    let output_bytes = measure_caption_info(source, options, write, &mut budget, &mut changed)?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::output_limit(
            output_bytes,
            options.max_output_bytes,
        ));
    }
    if changed == 0 {
        let output = clone_output(source)?;
        return Ok((
            output,
            RewriteReport {
                input_bytes: source.len(),
                output_bytes: source.len(),
                references_rewritten: 0,
            },
        ));
    }

    let mut output = reserve_output(output_bytes)?;
    let mut written = 0usize;
    rewrite_caption_info_into(
        source,
        options,
        write,
        &mut budget,
        &mut output,
        &mut written,
    )?;
    debug_assert_eq!(output.len(), output_bytes);
    debug_assert_eq!(written, changed);

    let readback_options = options
        .with_max_output_bytes(options.max_output_bytes.max(output.len()))
        .with_max_message_bytes(options.max_message_bytes.max(output.len()));
    validate_decode_input(&output, readback_options)?;
    decode_caption_info_with_budget(&output, readback_options, &mut budget)?;
    Ok((
        output,
        RewriteReport {
            input_bytes: source.len(),
            output_bytes,
            references_rewritten: changed,
        },
    ))
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum CaptionInfoNode {
    CaptionInfo,
    ShapeInfo,
    Shape,
    Drawable,
    Reference,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum RewriteTarget {
    Nested(CaptionInfoNode),
    Identifier,
}

fn selected_caption_field(
    node: CaptionInfoNode,
    number: u32,
) -> Option<(usize, RewriteTarget, &'static str, bool)> {
    match node {
        CaptionInfoNode::CaptionInfo => match number {
            CAPTION_INFO_SUPER_FIELD => Some((
                0,
                RewriteTarget::Nested(CaptionInfoNode::ShapeInfo),
                "TSA.CaptionInfoArchive.super",
                true,
            )),
            CAPTION_INFO_PLACEMENT_FIELD => Some((
                1,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSA.CaptionInfoArchive.placement",
                false,
            )),
            _ => None,
        },
        CaptionInfoNode::ShapeInfo => match number {
            SHAPE_INFO_SUPER_FIELD => Some((
                0,
                RewriteTarget::Nested(CaptionInfoNode::Shape),
                "TSWP.ShapeInfoArchive.super",
                true,
            )),
            SHAPE_INFO_DEPRECATED_STORAGE_FIELD => Some((
                1,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSWP.ShapeInfoArchive.deprecated_storage",
                false,
            )),
            SHAPE_INFO_OWNED_STORAGE_FIELD => Some((
                2,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSWP.ShapeInfoArchive.owned_storage",
                false,
            )),
            _ => None,
        },
        CaptionInfoNode::Shape => match number {
            SHAPE_SUPER_FIELD => Some((
                0,
                RewriteTarget::Nested(CaptionInfoNode::Drawable),
                "TSD.ShapeArchive.super",
                true,
            )),
            SHAPE_STYLE_FIELD => Some((
                1,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSD.ShapeArchive.style",
                false,
            )),
            _ => None,
        },
        CaptionInfoNode::Drawable => match number {
            DRAWABLE_PARENT_FIELD => Some((
                0,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSD.DrawableArchive.parent",
                true,
            )),
            _ => None,
        },
        CaptionInfoNode::Reference => match number {
            REFERENCE_IDENTIFIER_FIELD => Some((
                0,
                RewriteTarget::Identifier,
                "TSP.Reference.identifier",
                true,
            )),
            _ => None,
        },
    }
}

pub(super) fn measure_caption_info(
    source: &[u8],
    options: DecodeOptions,
    write: CaptionInfoWrite<'_>,
    budget: &mut Budget,
    changed: &mut usize,
) -> Result<usize, DecodeError> {
    measure_caption_node(
        source,
        options,
        write,
        budget,
        changed,
        CaptionInfoNode::CaptionInfo,
    )
}

fn measure_caption_node(
    source: &[u8],
    options: DecodeOptions,
    write: CaptionInfoWrite<'_>,
    budget: &mut Budget,
    changed: &mut usize,
    node: CaptionInfoNode,
) -> Result<usize, DecodeError> {
    budget.charge_message(source.len())?;
    let nested_options = (node != CaptionInfoNode::Reference)
        .then(|| options.descend(budget))
        .transpose()?;
    let mut seen = [false; 3];
    let mut remaining = source;
    let mut output_bytes = 0usize;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, options.recursion_limit, budget)?;
        let end = source.len() - remaining.len();
        let Some(ParseItem::Field(field)) = item else {
            return Err(match item {
                Some(ParseItem::EndGroup(number)) => {
                    buffa::DecodeError::InvalidEndGroup(number).into()
                },
                None => buffa::DecodeError::UnexpectedEof.into(),
                Some(ParseItem::Field(_)) => DecodeError::projection(),
            });
        };
        let replacement = if let Some((slot, target, name, _required)) =
            selected_caption_field(node, field.number)
        {
            if seen[slot] {
                return Err(DecodeError::duplicate_singular(name));
            }
            seen[slot] = true;
            match target {
                RewriteTarget::Nested(child) => {
                    let nested = field.length_delimited()?;
                    let child_options = nested_options.ok_or_else(DecodeError::projection)?;
                    let nested_bytes =
                        measure_caption_node(nested, child_options, write, budget, changed, child)?;
                    length_delimited_field_len(field.number, nested_bytes)
                },
                RewriteTarget::Identifier => {
                    let current = field.varint()?;
                    let identifier = write.identifier(current);
                    if identifier != current {
                        *changed = changed.saturating_add(1);
                    }
                    varint_field_len(field.number, identifier)
                },
            }
        } else {
            end - start
        };
        output_bytes = checked_output_add(output_bytes, replacement, options)?;
    }
    for &(slot, _target, name, required) in selected_caption_fields(node) {
        if required && !seen[slot] {
            return Err(DecodeError::missing_required(name));
        }
    }
    Ok(output_bytes)
}

fn selected_caption_fields(
    node: CaptionInfoNode,
) -> &'static [(usize, RewriteTarget, &'static str, bool)] {
    match node {
        CaptionInfoNode::CaptionInfo => &[
            (
                0,
                RewriteTarget::Nested(CaptionInfoNode::ShapeInfo),
                "TSA.CaptionInfoArchive.super",
                true,
            ),
            (
                1,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSA.CaptionInfoArchive.placement",
                false,
            ),
        ],
        CaptionInfoNode::ShapeInfo => &[
            (
                0,
                RewriteTarget::Nested(CaptionInfoNode::Shape),
                "TSWP.ShapeInfoArchive.super",
                true,
            ),
            (
                1,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSWP.ShapeInfoArchive.deprecated_storage",
                false,
            ),
            (
                2,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSWP.ShapeInfoArchive.owned_storage",
                false,
            ),
        ],
        CaptionInfoNode::Shape => &[
            (
                0,
                RewriteTarget::Nested(CaptionInfoNode::Drawable),
                "TSD.ShapeArchive.super",
                true,
            ),
            (
                1,
                RewriteTarget::Nested(CaptionInfoNode::Reference),
                "TSD.ShapeArchive.style",
                false,
            ),
        ],
        CaptionInfoNode::Drawable => &[(
            0,
            RewriteTarget::Nested(CaptionInfoNode::Reference),
            "TSD.DrawableArchive.parent",
            true,
        )],
        CaptionInfoNode::Reference => &[(
            0,
            RewriteTarget::Identifier,
            "TSP.Reference.identifier",
            true,
        )],
    }
}

pub(super) fn rewrite_caption_info_into(
    source: &[u8],
    options: DecodeOptions,
    write: CaptionInfoWrite<'_>,
    budget: &mut Budget,
    output: &mut Vec<u8>,
    changed: &mut usize,
) -> Result<(), DecodeError> {
    rewrite_caption_node_into(
        source,
        options,
        write,
        budget,
        output,
        changed,
        CaptionInfoNode::CaptionInfo,
    )
}

fn rewrite_caption_node_into(
    source: &[u8],
    options: DecodeOptions,
    write: CaptionInfoWrite<'_>,
    budget: &mut Budget,
    output: &mut Vec<u8>,
    changed: &mut usize,
    node: CaptionInfoNode,
) -> Result<(), DecodeError> {
    budget.charge_message(source.len())?;
    let nested_options = (node != CaptionInfoNode::Reference)
        .then(|| options.descend(budget))
        .transpose()?;
    let mut seen = [false; 3];
    let mut remaining = source;
    while !remaining.is_empty() {
        let start = source.len() - remaining.len();
        let item = parse_strict_field(&mut remaining, options.recursion_limit, budget)?;
        let end = source.len() - remaining.len();
        let Some(ParseItem::Field(field)) = item else {
            return Err(match item {
                Some(ParseItem::EndGroup(number)) => {
                    buffa::DecodeError::InvalidEndGroup(number).into()
                },
                None => buffa::DecodeError::UnexpectedEof.into(),
                Some(ParseItem::Field(_)) => DecodeError::projection(),
            });
        };
        let Some((slot, target, name, _required)) = selected_caption_field(node, field.number)
        else {
            output.extend_from_slice(&source[start..end]);
            continue;
        };
        if seen[slot] {
            return Err(DecodeError::duplicate_singular(name));
        }
        seen[slot] = true;
        match target {
            RewriteTarget::Nested(child) => {
                let nested = field.length_delimited()?;
                let child_options = nested_options.ok_or_else(DecodeError::projection)?;
                let mut nested_changed = 0usize;
                let nested_bytes = measure_caption_node(
                    nested,
                    child_options,
                    write,
                    budget,
                    &mut nested_changed,
                    child,
                )?;
                let mut nested_output = reserve_output(nested_bytes)?;
                rewrite_caption_node_into(
                    nested,
                    child_options,
                    write,
                    budget,
                    &mut nested_output,
                    changed,
                    child,
                )?;
                debug_assert_eq!(nested_output.len(), nested_bytes);
                append_length_delimited_field(output, field.number, &nested_output);
            },
            RewriteTarget::Identifier => {
                let current = field.varint()?;
                let identifier = write.identifier(current);
                if identifier != current {
                    *changed = changed.saturating_add(1);
                }
                append_varint_field(output, field.number, identifier);
            },
        }
    }
    for &(slot, _target, name, required) in selected_caption_fields(node) {
        if required && !seen[slot] {
            return Err(DecodeError::missing_required(name));
        }
    }
    Ok(())
}

fn checked_output_add(
    current: usize,
    additional: usize,
    options: DecodeOptions,
) -> Result<usize, DecodeError> {
    let total = current
        .checked_add(additional)
        .ok_or_else(|| DecodeError::output_limit(usize::MAX, options.max_output_bytes))?;
    if total > options.max_output_bytes {
        return Err(DecodeError::output_limit(total, options.max_output_bytes));
    }
    Ok(total)
}

fn length_delimited_field_len(number: u32, payload_len: usize) -> usize {
    varint_len((u64::from(number) << 3) | 2) + varint_len(payload_len as u64) + payload_len
}

fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

pub(super) fn reserve_output(amount: usize) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(amount)
        .map_err(|_allocation_error| DecodeError::allocation(amount))?;
    if output.capacity() != amount {
        return Err(DecodeError::allocation(amount));
    }
    Ok(output)
}

fn clone_output(source: &[u8]) -> Result<Vec<u8>, DecodeError> {
    let mut output = reserve_output(source.len())?;
    output.extend_from_slice(source);
    Ok(output)
}

fn append_length_delimited_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) {
    append_varint(output, (u64::from(number) << 3) | 2);
    append_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

fn append_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    append_varint(output, u64::from(number) << 3);
    append_varint(output, value);
}

fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}
