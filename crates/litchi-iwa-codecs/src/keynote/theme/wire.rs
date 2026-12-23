use super::{
    DecodeError, DecodeLimit, DecodeOptions, DecodeReport, MAX_AUTOMATIC_LIMIT,
    REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, ThemeReferenceSnapshot,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct WireField<'source> {
    pub(super) number: u32,
    wire_type: u8,
    pub(super) payload: Option<&'source [u8]>,
    pub(super) varint: Option<u64>,
    pub(super) raw: &'source [u8],
    tag_canonical: bool,
    value_canonical: bool,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_depth: u32,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions) -> Self {
        Self {
            options,
            fields: 0,
            work: 0,
            max_depth: 0,
        }
    }

    pub(super) fn field(&mut self, depth: u32) -> Result<(), DecodeError> {
        self.fields = self.fields.checked_add(1).ok_or_else(|| {
            DecodeError::resource(DecodeLimit::Fields, usize::MAX, self.options.max_fields)
        })?;
        if self.fields > self.options.max_fields {
            return Err(DecodeError::resource(
                DecodeLimit::Fields,
                self.fields,
                self.options.max_fields,
            ));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    pub(super) fn reserve_fields(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.fields.checked_add(amount).ok_or_else(|| {
            DecodeError::resource(DecodeLimit::Fields, usize::MAX, self.options.max_fields)
        })?;
        if observed > self.options.max_fields {
            return Err(DecodeError::resource(
                DecodeLimit::Fields,
                observed,
                self.options.max_fields,
            ));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self.work.checked_add(amount).ok_or_else(|| {
            DecodeError::resource(
                DecodeLimit::WorkBytes,
                usize::MAX,
                self.options.max_work_bytes,
            )
        })?;
        if observed > self.options.max_work_bytes {
            return Err(DecodeError::resource(
                DecodeLimit::WorkBytes,
                observed,
                self.options.max_work_bytes,
            ));
        }
        self.work = observed;
        Ok(())
    }

    pub(super) fn report(self, input_bytes: usize, template_references: usize) -> DecodeReport {
        DecodeReport {
            input_bytes,
            fields: self.fields,
            work_bytes: self.work,
            max_depth: self.max_depth,
            allocations: 0,
            retained_bytes: input_bytes,
            scratch_bytes: 0,
            template_references,
        }
    }
}

pub(super) fn mark_singular(
    seen: &mut u16,
    index: u32,
    name: &'static str,
) -> Result<(), DecodeError> {
    let bit = 1u16
        .checked_shl(index)
        .ok_or_else(|| DecodeError::noncanonical("selected field number exceeds presence mask"))?;
    if *seen & bit != 0 {
        return Err(DecodeError::duplicate(name));
    }
    *seen |= bit;
    Ok(())
}

pub(super) fn require_length_delimited(
    field: &WireField<'_>,
    name: &'static str,
) -> Result<(), DecodeError> {
    if field.wire_type != 2 {
        return Err(DecodeError::invalid(format!(
            "{name} has the wrong wire type"
        )));
    }
    Ok(())
}

pub(super) fn require_varint(field: &WireField<'_>, name: &'static str) -> Result<(), DecodeError> {
    if field.wire_type != 0 {
        return Err(DecodeError::invalid(format!(
            "{name} has the wrong wire type"
        )));
    }
    Ok(())
}

pub(super) fn require_canonical(
    field: &WireField<'_>,
    name: &'static str,
) -> Result<(), DecodeError> {
    if !field.tag_canonical || !field.value_canonical {
        return Err(DecodeError::noncanonical(name));
    }
    Ok(())
}

pub(super) fn selected_reference_payload<'source>(
    field: &WireField<'source>,
    name: &'static str,
) -> Result<&'source [u8], DecodeError> {
    require_length_delimited(field, name)?;
    require_canonical(field, name)?;
    Ok(field.payload.unwrap_or_default())
}

pub(super) fn decode_int32(value: u64) -> i32 {
    value as i32
}

pub(super) fn next_field<'source>(
    source: &'source [u8],
    cursor: &mut usize,
    depth: u32,
    budget: &mut Budget,
) -> Result<Option<WireField<'source>>, DecodeError> {
    if *cursor == source.len() {
        return Ok(None);
    }
    if depth == 0 || depth > budget.options.recursion_limit {
        return Err(DecodeError::resource(
            DecodeLimit::Nesting,
            depth as usize,
            budget.options.recursion_limit as usize,
        ));
    }
    let start = *cursor;
    let (tag, tag_canonical) = read_varint(source, cursor)?;
    let field_number = u32::try_from(tag >> 3)
        .map_err(|_| DecodeError::invalid("protobuf field number overflows u32"))?;
    let wire_type =
        u8::try_from(tag & 7).map_err(|_| DecodeError::invalid("invalid protobuf wire type"))?;
    if field_number == 0 || field_number > 0x1fff_ffff {
        return Err(DecodeError::invalid("protobuf field number is invalid"));
    }
    budget.field(depth)?;
    let mut payload = None;
    let mut varint = None;
    let mut value_canonical = true;
    match wire_type {
        0 => {
            let (value, canonical) = read_varint(source, cursor)?;
            varint = Some(value);
            value_canonical = canonical;
        },
        1 => {
            take_exact(source, cursor, 8)?;
        },
        2 => {
            let (length, canonical) = read_varint(source, cursor)?;
            value_canonical = canonical;
            let length = usize::try_from(length)
                .map_err(|_| DecodeError::invalid("length-delimited field is too large"))?;
            let end = cursor
                .checked_add(length)
                .ok_or_else(|| DecodeError::invalid("length-delimited field overflows"))?;
            if end > source.len() {
                return Err(DecodeError::invalid("length-delimited field is truncated"));
            }
            payload = Some(&source[*cursor..end]);
            *cursor = end;
        },
        3 => skip_group(source, cursor, field_number, depth, budget)?,
        4 => return Err(DecodeError::invalid("unexpected protobuf end-group")),
        5 => {
            take_exact(source, cursor, 4)?;
        },
        _ => return Err(DecodeError::invalid("invalid protobuf wire type")),
    }
    Ok(Some(WireField {
        number: field_number,
        wire_type,
        payload,
        varint,
        raw: &source[start..*cursor],
        tag_canonical,
        value_canonical,
    }))
}

fn skip_group(
    source: &[u8],
    cursor: &mut usize,
    expected_field: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if depth >= budget.options.recursion_limit {
        return Err(DecodeError::resource(
            DecodeLimit::Nesting,
            (depth + 1) as usize,
            budget.options.recursion_limit as usize,
        ));
    }
    loop {
        if *cursor == source.len() {
            return Err(DecodeError::invalid("unterminated protobuf group"));
        }
        let (tag, _) = read_varint(source, cursor)?;
        let number = u32::try_from(tag >> 3)
            .map_err(|_| DecodeError::invalid("protobuf group field number overflows u32"))?;
        let wire_type =
            u8::try_from(tag & 7).map_err(|_| DecodeError::invalid("invalid group wire type"))?;
        if number == 0 {
            return Err(DecodeError::invalid("protobuf group field number is zero"));
        }
        budget.field(depth + 1)?;
        match wire_type {
            4 => {
                if number != expected_field {
                    return Err(DecodeError::invalid(
                        "protobuf group closes the wrong field",
                    ));
                }
                return Ok(());
            },
            3 => skip_group(source, cursor, number, depth + 1, budget)?,
            0 => {
                read_varint(source, cursor)?;
            },
            1 => {
                take_exact(source, cursor, 8)?;
            },
            2 => {
                let (length, _) = read_varint(source, cursor)?;
                let length = usize::try_from(length)
                    .map_err(|_| DecodeError::invalid("group field is too large"))?;
                take_exact(source, cursor, length)?;
            },
            5 => {
                take_exact(source, cursor, 4)?;
            },
            _ => return Err(DecodeError::invalid("invalid protobuf group wire type")),
        }
    }
}

fn read_varint(source: &[u8], cursor: &mut usize) -> Result<(u64, bool), DecodeError> {
    let start = *cursor;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *source
            .get(*cursor)
            .ok_or_else(|| DecodeError::invalid("truncated protobuf varint"))?;
        *cursor += 1;
        if index == 9 && byte > 1 {
            return Err(DecodeError::invalid("protobuf varint overflows u64"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = *cursor - start;
            return Ok((value, consumed == canonical_varint_len(value)));
        }
    }
    Err(DecodeError::invalid("protobuf varint is too long"))
}

fn canonical_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

fn take_exact<'source>(
    source: &'source [u8],
    cursor: &mut usize,
    length: usize,
) -> Result<&'source [u8], DecodeError> {
    let end = cursor
        .checked_add(length)
        .ok_or_else(|| DecodeError::invalid("protobuf field length overflows"))?;
    if end > source.len() {
        return Err(DecodeError::invalid(
            "protobuf fixed-width field is truncated",
        ));
    }
    let payload = &source[*cursor..end];
    *cursor = end;
    Ok(payload)
}

pub(super) fn next_field_unchecked<'source>(
    source: &'source [u8],
    cursor: &mut usize,
) -> Option<WireField<'source>> {
    let mut budget = Budget::new(DecodeOptions::internal_for(source.len()));
    next_field(source, cursor, 1, &mut budget).ok().flatten()
}

pub(super) fn reference_snapshot_unchecked(source: &[u8]) -> Option<ThemeReferenceSnapshot> {
    let mut cursor = 0usize;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    while let Some(field) = next_field_unchecked(source, &mut cursor) {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD if field.wire_type == 0 => identifier = field.varint,
            REFERENCE_DEPRECATED_TYPE_FIELD if field.wire_type == 0 => {
                deprecated_type = field.varint.map(decode_int32)
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD if field.wire_type == 0 => {
                deprecated_is_external = field.varint.map(|value| value == 1)
            },
            _ => {},
        }
    }
    identifier.map(|identifier| ThemeReferenceSnapshot {
        identifier,
        deprecated_type,
        deprecated_is_external,
    })
}

fn encoded_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) fn encoded_field_len(
    field_number: u32,
    payload_len: usize,
) -> Result<usize, DecodeError> {
    encoded_varint_len(u64::from(field_number) << 3 | 2)
        .checked_add(encoded_varint_len(payload_len as u64))
        .and_then(|value| value.checked_add(payload_len))
        .ok_or_else(|| {
            DecodeError::resource(DecodeLimit::OutputBytes, usize::MAX, MAX_AUTOMATIC_LIMIT)
        })
}

pub(super) fn encoded_reference_payload_len(reference: ThemeReferenceSnapshot) -> usize {
    let mut length = encoded_varint_len(u64::from(REFERENCE_IDENTIFIER_FIELD) << 3)
        + encoded_varint_len(reference.identifier);
    if let Some(value) = reference.deprecated_type {
        length += encoded_varint_len(u64::from(REFERENCE_DEPRECATED_TYPE_FIELD) << 3)
            + encoded_varint_len(value as i64 as u64);
    }
    if reference.deprecated_is_external.is_some() {
        length += encoded_varint_len(u64::from(REFERENCE_DEPRECATED_EXTERNAL_FIELD) << 3) + 1;
    }
    length
}

pub(super) fn reference_field_count(reference: ThemeReferenceSnapshot) -> usize {
    1usize
        + usize::from(reference.deprecated_type.is_some())
        + usize::from(reference.deprecated_is_external.is_some())
}

pub(super) fn reference_field_count_from_payload(payload: &[u8]) -> Result<usize, DecodeError> {
    let mut budget = Budget::new(DecodeOptions::internal_for(payload.len()));
    let mut cursor = 0usize;
    while next_field(payload, &mut cursor, 1, &mut budget)?.is_some() {}
    Ok(budget.fields)
}

pub(super) fn encoded_reference_field_len(
    field_number: u32,
    reference: ThemeReferenceSnapshot,
) -> usize {
    encoded_field_len(field_number, encoded_reference_payload_len(reference)).unwrap_or(usize::MAX)
}

fn append_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        let byte = value as u8;
        output.push(byte & 0x7f | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

pub(super) fn append_varint_field(output: &mut Vec<u8>, field_number: u32, value: u64) {
    append_varint(output, u64::from(field_number) << 3);
    append_varint(output, value);
}

pub(super) fn append_length_delimited(output: &mut Vec<u8>, field_number: u32, payload: &[u8]) {
    append_varint(output, u64::from(field_number) << 3 | 2);
    append_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

pub(super) fn append_reference_field(
    output: &mut Vec<u8>,
    field_number: u32,
    reference: ThemeReferenceSnapshot,
) {
    let payload_len = encoded_reference_payload_len(reference);
    append_varint(output, u64::from(field_number) << 3 | 2);
    append_varint(output, payload_len as u64);
    append_reference_payload(output, reference);
}

pub(super) fn append_reference_payload(output: &mut Vec<u8>, reference: ThemeReferenceSnapshot) {
    append_varint_field(output, REFERENCE_IDENTIFIER_FIELD, reference.identifier);
    if let Some(value) = reference.deprecated_type {
        append_varint_field(output, REFERENCE_DEPRECATED_TYPE_FIELD, value as i64 as u64);
    }
    if let Some(value) = reference.deprecated_is_external {
        append_varint_field(
            output,
            REFERENCE_DEPRECATED_EXTERNAL_FIELD,
            u64::from(value),
        );
    }
}
