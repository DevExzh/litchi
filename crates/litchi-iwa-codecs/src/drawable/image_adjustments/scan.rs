use super::{
    DecodeError, DecodeLimit, DecodeOptions, ENHANCE_FIELD, EXPOSURE_FIELD,
    IMAGE_ADJUSTMENTS_FIELD, ImageAdjustmentsSnapshot, SATURATION_FIELD, size_of,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct ParsedField {
    pub(super) number: u32,
    wire: u8,
    pub(super) start: usize,
    pub(super) value_start: usize,
    pub(super) value_end: usize,
    pub(super) end: usize,
    pub(super) field_count: usize,
    pub(super) work_bytes: usize,
    max_depth: u32,
    value: Option<u64>,
}

#[derive(Debug, Default)]
struct Budget {
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
}

impl Budget {
    fn field(&mut self, options: DecodeOptions) -> Result<(), DecodeError> {
        self.fields = self.fields.checked_add(1).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields, usize::MAX, options.max_fields)
        })?;
        if self.fields > options.max_fields {
            return Err(DecodeError::limit(
                DecodeLimit::Fields,
                self.fields,
                options.max_fields,
            ));
        }
        Ok(())
    }

    fn work(&mut self, amount: usize, options: DecodeOptions) -> Result<(), DecodeError> {
        self.work_bytes = self.work_bytes.checked_add(amount).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work, usize::MAX, options.max_work_bytes)
        })?;
        if self.work_bytes > options.max_work_bytes {
            return Err(DecodeError::limit(
                DecodeLimit::Work,
                self.work_bytes,
                options.max_work_bytes,
            ));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Copy, Default)]
pub(super) struct ParseAccounting {
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

pub(super) struct ArchiveScan<'source> {
    pub(super) snapshot: ImageAdjustmentsSnapshot<'source>,
    pub(super) outer: Vec<ParsedField>,
    pub(super) nested: Option<NestedScan>,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

pub(super) struct NestedScan {
    pub(super) fields: Vec<ParsedField>,
    pub(super) accounting: ParseAccounting,
}

pub(super) fn scan_source_parts<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(ImageAdjustmentsSnapshot<'source>, ParseAccounting), DecodeError> {
    let mut budget = Budget::default();
    if 1 > options.recursion_limit {
        return Err(DecodeError::nesting(1, options.recursion_limit));
    }
    let (outer, outer_accounting) = parse_message(source, 1, options, &mut budget)?;
    let mut nested = None;
    let mut exposure = None;
    let mut saturation = None;
    let mut enhance = None;
    let mut has_image_adjustments = false;
    for field in outer.iter().copied() {
        if field.number != IMAGE_ADJUSTMENTS_FIELD {
            continue;
        }
        if has_image_adjustments {
            return Err(DecodeError::duplicate("TSD.ImageArchive.imageAdjustments"));
        }
        has_image_adjustments = true;
        if field.wire != 2 {
            return Err(DecodeError::wrong_wire("TSD.ImageArchive.imageAdjustments"));
        }
        let payload = &source[field.value_start..field.value_end];
        let (nested_fields, nested_accounting) = parse_message(payload, 2, options, &mut budget)?;
        for nested_field in nested_fields.iter().copied() {
            match nested_field.number {
                EXPOSURE_FIELD => {
                    if exposure.is_some() {
                        return Err(DecodeError::duplicate("ImageAdjustmentsArchive.exposure"));
                    }
                    require_wire(nested_field, 5, "ImageAdjustmentsArchive.exposure")?;
                    exposure = Some(fixed32(payload, nested_field, "exposure")?);
                },
                SATURATION_FIELD => {
                    if saturation.is_some() {
                        return Err(DecodeError::duplicate("ImageAdjustmentsArchive.saturation"));
                    }
                    require_wire(nested_field, 5, "ImageAdjustmentsArchive.saturation")?;
                    saturation = Some(fixed32(payload, nested_field, "saturation")?);
                },
                ENHANCE_FIELD => {
                    if enhance.is_some() {
                        return Err(DecodeError::duplicate("ImageAdjustmentsArchive.enhance"));
                    }
                    require_wire(nested_field, 0, "ImageAdjustmentsArchive.enhance")?;
                    enhance = Some(canonical_bool(nested_field, "enhance")?);
                },
                _ => {},
            }
        }
        nested = Some(NestedScan {
            fields: nested_fields,
            accounting: nested_accounting,
        });
    }
    let snapshot = ImageAdjustmentsSnapshot {
        exposure,
        saturation,
        enhance,
        has_image_adjustments,
        raw: source,
    };
    let accounting = ParseAccounting {
        fields: budget.fields,
        work_bytes: budget.work_bytes,
        max_depth: budget.max_depth,
        allocations: outer_accounting.allocations
            + nested
                .as_ref()
                .map_or(0, |nested| nested.accounting.allocations),
        scratch_bytes: outer_accounting.scratch_bytes
            + nested
                .as_ref()
                .map_or(0, |nested| nested.accounting.scratch_bytes),
    };
    // The nested parser is owned by a temporary scan only to project values;
    // execution reparses it. Keep this function's public accounting compact.
    let _ = nested;
    Ok((snapshot, accounting))
}

pub(super) fn scan_source_parts_with_storage<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<ArchiveScan<'source>, DecodeError> {
    let mut budget = Budget::default();
    let (outer, outer_accounting) = parse_message(source, 1, options, &mut budget)?;
    let mut nested = None;
    let mut exposure = None;
    let mut saturation = None;
    let mut enhance = None;
    let mut has_image_adjustments = false;
    for field in outer.iter().copied() {
        if field.number != IMAGE_ADJUSTMENTS_FIELD {
            continue;
        }
        if has_image_adjustments {
            return Err(DecodeError::duplicate("TSD.ImageArchive.imageAdjustments"));
        }
        has_image_adjustments = true;
        require_wire(field, 2, "TSD.ImageArchive.imageAdjustments")?;
        let payload = &source[field.value_start..field.value_end];
        let (nested_fields, nested_accounting) = parse_message(payload, 2, options, &mut budget)?;
        for nested_field in nested_fields.iter().copied() {
            match nested_field.number {
                EXPOSURE_FIELD => {
                    if exposure.is_some() {
                        return Err(DecodeError::duplicate("ImageAdjustmentsArchive.exposure"));
                    }
                    require_wire(nested_field, 5, "ImageAdjustmentsArchive.exposure")?;
                    exposure = Some(fixed32(payload, nested_field, "exposure")?);
                },
                SATURATION_FIELD => {
                    if saturation.is_some() {
                        return Err(DecodeError::duplicate("ImageAdjustmentsArchive.saturation"));
                    }
                    require_wire(nested_field, 5, "ImageAdjustmentsArchive.saturation")?;
                    saturation = Some(fixed32(payload, nested_field, "saturation")?);
                },
                ENHANCE_FIELD => {
                    if enhance.is_some() {
                        return Err(DecodeError::duplicate("ImageAdjustmentsArchive.enhance"));
                    }
                    require_wire(nested_field, 0, "ImageAdjustmentsArchive.enhance")?;
                    enhance = Some(canonical_bool(nested_field, "enhance")?);
                },
                _ => {},
            }
        }
        nested = Some(NestedScan {
            fields: nested_fields,
            accounting: nested_accounting,
        });
    }
    let nested_allocations = nested
        .as_ref()
        .map_or(0, |nested| nested.accounting.allocations);
    let nested_scratch_bytes = nested
        .as_ref()
        .map_or(0, |nested| nested.accounting.scratch_bytes);
    Ok(ArchiveScan {
        snapshot: ImageAdjustmentsSnapshot {
            exposure,
            saturation,
            enhance,
            has_image_adjustments,
            raw: source,
        },
        outer,
        nested,
        fields: budget.fields,
        work_bytes: budget.work_bytes,
        max_depth: budget.max_depth,
        allocations: outer_accounting.allocations + nested_allocations,
        scratch_bytes: outer_accounting.scratch_bytes + nested_scratch_bytes,
    })
}

fn parse_message(
    source: &[u8],
    depth: u32,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(Vec<ParsedField>, ParseAccounting), DecodeError> {
    if depth > options.recursion_limit {
        return Err(DecodeError::nesting(depth, options.recursion_limit));
    }
    budget.max_depth = budget.max_depth.max(depth);
    let mut fields = Vec::new();
    let mut allocations = 0;
    let before_fields = budget.fields;
    let before_work = budget.work_bytes;
    let mut offset = 0;
    while offset < source.len() {
        reserve_parsed_fields(&mut fields, options.max_fields, &mut allocations)?;
        let (field, next) = parse_field(source, offset, source.len(), depth, options, budget)?;
        fields.push(field);
        offset = next;
    }
    let field_count = budget.fields.saturating_sub(before_fields);
    let work_bytes = budget.work_bytes.saturating_sub(before_work);
    let max_depth = fields
        .iter()
        .map(|field| field.max_depth)
        .max()
        .unwrap_or(depth.min(options.recursion_limit));
    let scratch_bytes = parsed_fields_scratch(fields.capacity())?;
    Ok((
        fields,
        ParseAccounting {
            fields: field_count,
            work_bytes,
            max_depth,
            allocations,
            scratch_bytes,
        },
    ))
}

fn parse_field(
    source: &[u8],
    offset: usize,
    end: usize,
    depth: u32,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(ParsedField, usize), DecodeError> {
    if depth > options.recursion_limit {
        return Err(DecodeError::nesting(depth, options.recursion_limit));
    }
    let (key, key_end) = read_varint(source, offset, end)?;
    let number = u32::try_from(key >> 3).map_err(|_| DecodeError::wire("field number overflow"))?;
    let wire = (key & 7) as u8;
    if number == 0 || number > 0x1fff_ffff {
        return Err(DecodeError::wire("invalid field number"));
    }
    budget.field(options)?;
    let (value_start, value_end, next, child_count, child_depth, child_work, value) = match wire {
        0 => {
            let (value, value_end) = read_varint(source, key_end, end)?;
            (key_end, value_end, value_end, 0, depth, 0, Some(value))
        },
        1 => {
            let value_end = key_end
                .checked_add(8)
                .ok_or_else(|| DecodeError::wire("fixed64 overflow"))?;
            if value_end > end {
                return Err(DecodeError::wire("truncated fixed64"));
            }
            (key_end, value_end, value_end, 0, depth, 0, None)
        },
        2 => {
            let (length, payload_start) = read_varint(source, key_end, end)?;
            let length = usize::try_from(length)
                .map_err(|_| DecodeError::wire("length-delimited size overflow"))?;
            let value_end = payload_start
                .checked_add(length)
                .ok_or_else(|| DecodeError::wire("length-delimited size overflow"))?;
            if value_end > end {
                return Err(DecodeError::wire("truncated length-delimited field"));
            }
            (payload_start, value_end, value_end, 0, depth, 0, None)
        },
        3 => {
            if depth >= options.recursion_limit {
                return Err(DecodeError::nesting(
                    depth.saturating_add(1),
                    options.recursion_limit,
                ));
            }
            let mut cursor = key_end;
            let mut child_count = 0usize;
            let mut max_depth = depth;
            let mut child_work = 0usize;
            loop {
                if cursor >= end {
                    return Err(DecodeError::wire("unterminated group"));
                }
                let (child_key, child_key_end) = read_varint(source, cursor, end)?;
                let child_number = u32::try_from(child_key >> 3)
                    .map_err(|_| DecodeError::wire("field number overflow"))?;
                let child_wire = (child_key & 7) as u8;
                if child_number == 0 || child_number > 0x1fff_ffff {
                    return Err(DecodeError::wire("invalid field number"));
                }
                if child_wire == 4 {
                    if child_number != number {
                        return Err(DecodeError::wire("mismatched end group"));
                    }
                    budget.field(options)?;
                    let end_work = child_key_end - cursor;
                    budget.work(end_work, options)?;
                    cursor = child_key_end;
                    child_count = child_count.saturating_add(1);
                    child_work = child_work.checked_add(end_work).ok_or_else(|| {
                        DecodeError::limit(DecodeLimit::Work, usize::MAX, options.max_work_bytes)
                    })?;
                    max_depth = max_depth.max(depth + 1);
                    break;
                }
                let (child, next_child) =
                    parse_field(source, cursor, end, depth + 1, options, budget)?;
                child_count = child_count.saturating_add(child.field_count);
                child_work = child_work.checked_add(child.work_bytes).ok_or_else(|| {
                    DecodeError::limit(DecodeLimit::Work, usize::MAX, options.max_work_bytes)
                })?;
                max_depth = max_depth.max(child.max_depth);
                cursor = next_child;
            }
            budget.max_depth = budget.max_depth.max(max_depth);
            (
                key_end,
                cursor,
                cursor,
                child_count,
                max_depth,
                child_work,
                None,
            )
        },
        4 => return Err(DecodeError::wire("unexpected end group")),
        5 => {
            let value_end = key_end
                .checked_add(4)
                .ok_or_else(|| DecodeError::wire("fixed32 overflow"))?;
            if value_end > end {
                return Err(DecodeError::wire("truncated fixed32"));
            }
            (key_end, value_end, value_end, 0, depth, 0, None)
        },
        _ => return Err(DecodeError::wire("invalid wire type")),
    };
    let span = next.saturating_sub(offset);
    budget.work(span, options)?;
    let field_work = span
        .checked_add(child_work)
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Work, usize::MAX, options.max_work_bytes))?;
    Ok((
        ParsedField {
            number,
            wire,
            start: offset,
            value_start,
            value_end,
            end: next,
            field_count: child_count.saturating_add(1),
            work_bytes: field_work,
            max_depth: child_depth,
            value,
        },
        next,
    ))
}

pub(super) fn parsed_fields_scratch(capacity: usize) -> Result<usize, DecodeError> {
    capacity
        .checked_mul(size_of::<ParsedField>())
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Scratch, usize::MAX, usize::MAX))
}

pub(super) fn parsed_fields_reservation(field_count: usize, max_fields: usize) -> (usize, usize) {
    let mut capacity = 0;
    let mut allocations = 0;
    while capacity < field_count {
        let remaining = max_fields.saturating_sub(capacity);
        if remaining == 0 {
            break;
        }
        let additional = capacity.max(1).min(remaining);
        capacity += additional;
        allocations += 1;
    }
    (capacity, allocations)
}

fn reserve_parsed_fields(
    fields: &mut Vec<ParsedField>,
    max_fields: usize,
    allocations: &mut usize,
) -> Result<(), DecodeError> {
    if fields.len() != fields.capacity() {
        return Ok(());
    }
    let remaining = max_fields.saturating_sub(fields.len());
    if remaining == 0 {
        return Ok(());
    }
    let additional = fields.capacity().max(1).min(remaining);
    let allocation_bytes = additional
        .checked_mul(size_of::<ParsedField>())
        .ok_or_else(|| DecodeError::limit(DecodeLimit::Scratch, usize::MAX, usize::MAX))?;
    let previous_capacity = fields.capacity();
    fields
        .try_reserve_exact(additional)
        .map_err(|_| DecodeError::allocation(allocation_bytes))?;
    if fields.capacity() > previous_capacity {
        *allocations = allocations
            .checked_add(1)
            .ok_or_else(|| DecodeError::limit(DecodeLimit::Allocations, usize::MAX, usize::MAX))?;
    }
    Ok(())
}

fn read_varint(source: &[u8], mut offset: usize, end: usize) -> Result<(u64, usize), DecodeError> {
    let start = offset;
    let mut value = 0u64;
    for index in 0..10 {
        if offset >= end {
            return Err(DecodeError::wire("truncated varint"));
        }
        let byte = source[offset];
        offset += 1;
        if index == 9 && byte > 1 {
            return Err(DecodeError::wire("varint overflow"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            if offset - start != varint_len(value) {
                return Err(DecodeError::noncanonical("varint"));
            }
            return Ok((value, offset));
        }
    }
    Err(DecodeError::wire("varint too long"))
}

pub(super) fn varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64 - value.leading_zeros()).div_ceil(7) as usize
    }
}

fn require_wire(field: ParsedField, wire: u8, name: &'static str) -> Result<(), DecodeError> {
    (field.wire == wire)
        .then_some(())
        .ok_or_else(|| DecodeError::wrong_wire(name))
}

fn fixed32(source: &[u8], field: ParsedField, name: &'static str) -> Result<f32, DecodeError> {
    let bytes: [u8; 4] = source[field.value_start..field.value_end]
        .try_into()
        .map_err(|_| DecodeError::wrong_wire(name))?;
    let value = f32::from_le_bytes(bytes);
    if !value.is_finite() || !(-1.0..=1.0).contains(&value) {
        return Err(DecodeError::invalid(name));
    }
    Ok(value)
}

fn canonical_bool(field: ParsedField, name: &'static str) -> Result<bool, DecodeError> {
    match field.value {
        Some(0) => Ok(false),
        Some(1) => Ok(true),
        Some(_) => Err(DecodeError::noncanonical(name)),
        None => Err(DecodeError::wrong_wire(name)),
    }
}
