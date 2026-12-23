use super::{
    AUTHOR_FIELD, CREATION_DATE_FIELD, DATE_SECONDS_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, MAX_RECURSION_LIMIT, REFERENCE_DEPRECATED_EXTERNAL_FIELD,
    REFERENCE_DEPRECATED_TYPE_FIELD, REFERENCE_IDENTIFIER_FIELD, REPLIES_FIELD, STORAGE_UUID_FIELD,
    TEXT_FIELD, UUID_LOWER_FIELD, UUID_UPPER_FIELD, UuidSnapshot, canonical_bool, canonical_int32,
    encoded_varint_len, str,
};

#[derive(Debug, Clone, Copy)]
pub(super) struct RawField {
    pub(super) number: u32,
    wire_type: u8,
    pub(super) start: usize,
    key_end: usize,
    pub(super) value_start: usize,
    pub(super) payload_start: usize,
    pub(super) payload_end: usize,
    pub(super) end: usize,
    key_canonical: bool,
    value_canonical: bool,
    length_canonical: bool,
}

impl RawField {
    pub(super) const fn raw_len(self) -> Result<usize, DecodeError> {
        match self.end.checked_sub(self.start) {
            Some(length) => Ok(length),
            None => Err(DecodeError::invalid()),
        }
    }

    pub(super) const fn payload_len(self) -> Result<usize, DecodeError> {
        match self.payload_end.checked_sub(self.payload_start) {
            Some(length) => Ok(length),
            None => Err(DecodeError::invalid()),
        }
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) struct RawReferenceFacts {
    pub(super) identifier: u64,
    pub(super) identifier_field: RawField,
    pub(super) fields: usize,
    pub(super) deprecated_type: Option<i32>,
    pub(super) deprecated_is_external: Option<bool>,
}

#[derive(Debug)]
pub(super) struct RawScanSummary {
    pub(super) report: DecodeReport,
    pub(super) reply_ids: Vec<u64>,
    pub(super) target: Option<RawField>,
    pub(super) target_reference: Option<RawReferenceFacts>,
    pub(super) text: Option<RawField>,
    pub(super) creation_date: Option<RawField>,
    pub(super) author: Option<RawField>,
    pub(super) author_reference: Option<RawReferenceFacts>,
    pub(super) storage_uuid: Option<RawField>,
    pub(super) storage_uuid_value: Option<UuidSnapshot>,
    pub(super) max_group_depth: u32,
}

pub(super) struct RewriteScanBudget {
    options: DecodeOptions,
    source_bytes: usize,
    fields: usize,
    work_bytes: usize,
    max_depth: u32,
    references: usize,
    replies: usize,
    reference_bytes: usize,
    text_bytes: usize,
}

impl RewriteScanBudget {
    pub(super) fn new(
        source: &[u8],
        options: DecodeOptions,
        input_limit: usize,
    ) -> Result<Self, DecodeError> {
        let hard_bytes =
            usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::invalid())?;
        if options.max_message_bytes > hard_bytes {
            return Err(DecodeError::resource(DecodeLimit::Bytes {
                observed: options.max_message_bytes,
                maximum: hard_bytes,
            }));
        }
        if source.len() > hard_bytes {
            return Err(DecodeError::resource(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: hard_bytes,
            }));
        }
        if source.len() > input_limit {
            return Err(DecodeError::resource(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: input_limit,
            }));
        }
        if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
            return Err(DecodeError::resource(DecodeLimit::Nesting {
                observed: options.recursion_limit,
                maximum: MAX_RECURSION_LIMIT,
            }));
        }
        Ok(Self {
            options,
            source_bytes: source.len(),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
            references: 0,
            replies: 0,
            reference_bytes: 0,
            text_bytes: 0,
        })
    }

    fn message(&mut self, source: &[u8], depth: u32) -> Result<(), DecodeError> {
        self.observe_depth(depth)?;
        self.work(source.len())
    }

    fn field(&mut self) -> Result<(), DecodeError> {
        let observed = self
            .fields
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_fields {
            return Err(DecodeError::resource(DecodeLimit::Fields {
                observed,
                maximum: self.options.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    fn work(&mut self, amount: usize) -> Result<(), DecodeError> {
        let observed = self
            .work_bytes
            .checked_add(amount)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_work_bytes {
            return Err(DecodeError::resource(DecodeLimit::Work {
                observed,
                maximum: self.options.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    fn reference(&mut self, bytes: usize, is_reply: bool) -> Result<(), DecodeError> {
        let observed = self
            .references
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_references {
            return Err(DecodeError::resource(DecodeLimit::References {
                observed,
                maximum: self.options.max_references,
            }));
        }
        self.references = observed;
        if is_reply {
            self.replies = self
                .replies
                .checked_add(1)
                .ok_or_else(DecodeError::invalid)?;
        }
        self.reference_bytes = self
            .reference_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::invalid)?;
        Ok(())
    }

    fn text(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self
            .text_bytes
            .checked_add(bytes)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_text_bytes {
            return Err(DecodeError::resource(DecodeLimit::Text {
                observed,
                maximum: self.options.max_text_bytes,
            }));
        }
        self.text_bytes = observed;
        Ok(())
    }

    fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        if depth > self.options.recursion_limit {
            return Err(DecodeError::resource(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.recursion_limit,
            }));
        }
        self.max_depth = self.max_depth.max(depth);
        Ok(())
    }

    const fn report(&self) -> DecodeReport {
        DecodeReport {
            source_bytes: self.source_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            replies: self.replies,
            reference_bytes: self.reference_bytes,
            text_bytes: self.text_bytes,
        }
    }
}

fn raw_varint(
    source: &[u8],
    offset: usize,
    limit: usize,
) -> Result<(u64, usize, bool), DecodeError> {
    let mut value = 0u64;
    let available = source.len().min(limit);
    for index in 0..10usize {
        let position = offset.checked_add(index).ok_or_else(DecodeError::invalid)?;
        let byte = *source.get(position).ok_or_else(DecodeError::invalid)?;
        if position >= available {
            return Err(DecodeError::invalid());
        }
        if index == 9 && byte > 1 {
            return Err(DecodeError::invalid());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let length = index.checked_add(1).ok_or_else(DecodeError::invalid)?;
            return Ok((value, length, encoded_varint_len(value) == length));
        }
    }
    Err(DecodeError::invalid())
}

fn parse_raw_field(source: &[u8], offset: usize, limit: usize) -> Result<RawField, DecodeError> {
    let (tag, key_length, key_canonical) = raw_varint(source, offset, limit)?;
    let key_end = offset
        .checked_add(key_length)
        .ok_or_else(DecodeError::invalid)?;
    let number = u32::try_from(tag >> 3).map_err(|_error| DecodeError::invalid())?;
    if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER {
        return Err(DecodeError::invalid());
    }
    let wire_type = u8::try_from(tag & 7).map_err(|_error| DecodeError::invalid())?;
    let mut field = RawField {
        number,
        wire_type,
        start: offset,
        key_end,
        value_start: key_end,
        payload_start: key_end,
        payload_end: key_end,
        end: key_end,
        key_canonical,
        value_canonical: true,
        length_canonical: true,
    };
    match wire_type {
        0 => {
            let (value, value_length, value_canonical) = raw_varint(source, key_end, limit)?;
            let end = key_end
                .checked_add(value_length)
                .ok_or_else(DecodeError::invalid)?;
            field.value_start = key_end;
            field.payload_start = key_end;
            field.payload_end = end;
            field.end = end;
            field.value_canonical = value_canonical;
            let _ = value;
        },
        1 => {
            let end = key_end.checked_add(8).ok_or_else(DecodeError::invalid)?;
            if end > limit || end > source.len() {
                return Err(DecodeError::invalid());
            }
            field.payload_end = end;
            field.end = end;
        },
        2 => {
            let (length, length_width, length_canonical) = raw_varint(source, key_end, limit)?;
            let payload_start = key_end
                .checked_add(length_width)
                .ok_or_else(DecodeError::invalid)?;
            let payload_length =
                usize::try_from(length).map_err(|_error| DecodeError::invalid())?;
            let payload_end = payload_start
                .checked_add(payload_length)
                .ok_or_else(DecodeError::invalid)?;
            if payload_end > limit || payload_end > source.len() {
                return Err(DecodeError::invalid());
            }
            field.value_start = key_end;
            field.payload_start = payload_start;
            field.payload_end = payload_end;
            field.end = payload_end;
            field.length_canonical = length_canonical;
        },
        3 | 4 => {},
        5 => {
            let end = key_end.checked_add(4).ok_or_else(DecodeError::invalid)?;
            if end > limit || end > source.len() {
                return Err(DecodeError::invalid());
            }
            field.payload_end = end;
            field.end = end;
        },
        _ => return Err(DecodeError::invalid()),
    }
    Ok(field)
}

fn consume_raw_group(
    source: &[u8],
    offset: usize,
    limit: usize,
    expected: u32,
    budget: &mut RewriteScanBudget,
    depth: u32,
) -> Result<(usize, u32), DecodeError> {
    let mut stack = Vec::new();
    stack.try_reserve(1).map_err(|_error| {
        DecodeError::resource(DecodeLimit::Allocations {
            observed: 1,
            maximum: 0,
        })
    })?;
    stack.push(expected);
    let mut cursor = offset;
    let mut max_depth = depth;
    while let Some(&group) = stack.last() {
        if cursor >= limit {
            return Err(DecodeError::invalid());
        }
        let field = parse_raw_field(source, cursor, limit)?;
        budget.field()?;
        cursor = field.end;
        match field.wire_type {
            3 => {
                let stack_depth =
                    u32::try_from(stack.len()).map_err(|_error| DecodeError::invalid())?;
                let child_depth = depth
                    .checked_add(stack_depth)
                    .ok_or_else(DecodeError::invalid)?;
                budget.observe_depth(child_depth)?;
                max_depth = max_depth.max(child_depth);
                let requested = stack
                    .len()
                    .checked_add(1)
                    .ok_or_else(DecodeError::invalid)?;
                stack.try_reserve(1).map_err(|_error| {
                    DecodeError::resource(DecodeLimit::Allocations {
                        observed: requested,
                        maximum: stack.len(),
                    })
                })?;
                stack.push(field.number);
            },
            4 => {
                if field.number != group {
                    return Err(DecodeError::invalid());
                }
                stack.pop();
                if stack.is_empty() {
                    return Ok((cursor, max_depth));
                }
            },
            _ => {},
        }
    }
    Err(DecodeError::invalid())
}

pub(super) fn next_raw_field(
    source: &[u8],
    offset: &mut usize,
    limit: usize,
    budget: &mut RewriteScanBudget,
    depth: u32,
) -> Result<Option<(RawField, u32)>, DecodeError> {
    if *offset >= limit {
        return Ok(None);
    }
    let mut field = parse_raw_field(source, *offset, limit)?;
    budget.field()?;
    let mut group_depth = 0;
    if field.wire_type == 3 {
        let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
        budget.observe_depth(child_depth)?;
        let (end, max_depth) = consume_raw_group(
            source,
            field.key_end,
            limit,
            field.number,
            budget,
            child_depth,
        )?;
        field.end = end;
        field.payload_end = end;
        group_depth = max_depth;
    } else if field.wire_type == 4 {
        return Err(DecodeError::invalid());
    }
    *offset = field.end;
    Ok(Some((field, group_depth)))
}

fn require_known_field(
    field: RawField,
    wire_type: u8,
    name: &'static str,
) -> Result<(), DecodeError> {
    if field.wire_type != wire_type {
        return Err(DecodeError::invalid());
    }
    if !field.key_canonical {
        return Err(DecodeError::noncanonical(name));
    }
    match wire_type {
        0 if !field.value_canonical => Err(DecodeError::noncanonical(name)),
        2 if !field.length_canonical => Err(DecodeError::noncanonical(name)),
        _ => Ok(()),
    }
}

fn validate_raw_date(
    source: &[u8],
    budget: &mut RewriteScanBudget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut offset = 0;
    let mut seconds = false;
    while let Some((field, _group_depth)) =
        next_raw_field(source, &mut offset, source.len(), budget, depth)?
    {
        if field.number == DATE_SECONDS_FIELD {
            if seconds {
                return Err(DecodeError::duplicate("TSP.Date.seconds"));
            }
            require_known_field(field, 1, "TSP.Date.seconds")?;
            seconds = true;
        }
    }
    if seconds {
        Ok(())
    } else {
        Err(DecodeError::missing("TSP.Date.seconds"))
    }
}

pub(super) fn validate_raw_reference(
    source: &[u8],
    budget: &mut RewriteScanBudget,
    depth: u32,
) -> Result<RawReferenceFacts, DecodeError> {
    budget.message(source, depth)?;
    let before = budget.fields;
    let mut offset = 0;
    let mut identifier = None;
    let mut identifier_field = None;
    let mut deprecated_type = None;
    let mut deprecated_external = None;
    while let Some((field, _group_depth)) =
        next_raw_field(source, &mut offset, source.len(), budget, depth)?
    {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.identifier"));
                }
                require_known_field(field, 0, "TSP.Reference.identifier")?;
                let (value, _length, _canonical) =
                    raw_varint(source, field.value_start, field.payload_end)?;
                if value == 0 {
                    return Err(DecodeError::invalid());
                }
                identifier = Some(value);
                identifier_field = Some(field);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if deprecated_type.is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.deprecated_type"));
                }
                require_known_field(field, 0, "TSP.Reference.deprecated_type")?;
                let (value, _length, _canonical) =
                    raw_varint(source, field.value_start, field.payload_end)?;
                deprecated_type = Some(canonical_int32(value)?);
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if deprecated_external.is_some() {
                    return Err(DecodeError::duplicate(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                require_known_field(field, 0, "TSP.Reference.deprecated_is_external")?;
                let (value, _length, _canonical) =
                    raw_varint(source, field.value_start, field.payload_end)?;
                deprecated_external = Some(canonical_bool(value)?);
            },
            _ => {},
        }
    }
    Ok(RawReferenceFacts {
        identifier: identifier.ok_or_else(|| DecodeError::missing("TSP.Reference.identifier"))?,
        identifier_field: identifier_field.ok_or_else(DecodeError::invalid)?,
        fields: budget
            .fields
            .checked_sub(before)
            .ok_or_else(DecodeError::invalid)?,
        deprecated_type,
        deprecated_is_external: deprecated_external,
    })
}

pub(super) fn validate_raw_uuid(
    source: &[u8],
    budget: &mut RewriteScanBudget,
    depth: u32,
) -> Result<UuidSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut offset = 0;
    let mut lower = None;
    let mut upper = None;
    while let Some((field, _group_depth)) =
        next_raw_field(source, &mut offset, source.len(), budget, depth)?
    {
        match field.number {
            UUID_LOWER_FIELD => {
                if lower.is_some() {
                    return Err(DecodeError::duplicate("TSP.UUID.lower"));
                }
                require_known_field(field, 0, "TSP.UUID.lower")?;
                let (value, _length, _canonical) =
                    raw_varint(source, field.value_start, field.payload_end)?;
                lower = Some(value);
            },
            UUID_UPPER_FIELD => {
                if upper.is_some() {
                    return Err(DecodeError::duplicate("TSP.UUID.upper"));
                }
                require_known_field(field, 0, "TSP.UUID.upper")?;
                let (value, _length, _canonical) =
                    raw_varint(source, field.value_start, field.payload_end)?;
                upper = Some(value);
            },
            _ => {},
        }
    }
    Ok(UuidSnapshot::from_parts(
        lower.ok_or_else(|| DecodeError::missing("TSP.UUID.lower"))?,
        upper.ok_or_else(|| DecodeError::missing("TSP.UUID.upper"))?,
    ))
}

pub(super) fn scan_comment_storage_raw(
    source: &[u8],
    options: DecodeOptions,
    target_ordinal: Option<usize>,
) -> Result<RawScanSummary, DecodeError> {
    let mut budget = RewriteScanBudget::new(source, options, options.max_message_bytes)?;
    budget.message(source, 1)?;
    let mut offset = 0;
    let mut text_seen = false;
    let mut date_seen = false;
    let mut author_seen = false;
    let mut uuid_seen = false;
    let mut reply_ids = Vec::new();
    let mut target = None;
    let mut target_reference = None;
    let mut text_field = None;
    let mut creation_date_field = None;
    let mut author_field = None;
    let mut author_reference = None;
    let mut storage_uuid_field = None;
    let mut storage_uuid_value = None;
    let mut max_group_depth = 0;
    while let Some((field, group_depth)) =
        next_raw_field(source, &mut offset, source.len(), &mut budget, 1)?
    {
        max_group_depth = max_group_depth.max(group_depth);
        match field.number {
            TEXT_FIELD => {
                if text_seen {
                    return Err(DecodeError::duplicate("TSD.CommentStorageArchive.text"));
                }
                require_known_field(field, 2, "TSD.CommentStorageArchive.text")?;
                str::from_utf8(&source[field.payload_start..field.payload_end])
                    .map_err(|_error| DecodeError::utf8("TSD.CommentStorageArchive.text"))?;
                budget.text(field.payload_len()?)?;
                text_seen = true;
                text_field = Some(field);
            },
            CREATION_DATE_FIELD => {
                if date_seen {
                    return Err(DecodeError::duplicate(
                        "TSD.CommentStorageArchive.creation_date",
                    ));
                }
                require_known_field(field, 2, "TSD.CommentStorageArchive.creation_date")?;
                validate_raw_date(
                    &source[field.payload_start..field.payload_end],
                    &mut budget,
                    2,
                )?;
                date_seen = true;
                creation_date_field = Some(field);
            },
            AUTHOR_FIELD => {
                if author_seen {
                    return Err(DecodeError::duplicate("TSD.CommentStorageArchive.author"));
                }
                require_known_field(field, 2, "TSD.CommentStorageArchive.author")?;
                let raw = &source[field.payload_start..field.payload_end];
                let facts = validate_raw_reference(raw, &mut budget, 2)?;
                budget.reference(raw.len(), false)?;
                author_seen = true;
                author_field = Some(field);
                author_reference = Some(facts);
            },
            REPLIES_FIELD => {
                require_known_field(field, 2, "TSD.CommentStorageArchive.replies")?;
                let raw = &source[field.payload_start..field.payload_end];
                let facts = validate_raw_reference(raw, &mut budget, 2)?;
                let ordinal = reply_ids.len();
                let requested = ordinal.checked_add(1).ok_or_else(DecodeError::invalid)?;
                reply_ids.try_reserve_exact(1).map_err(|_error| {
                    DecodeError::resource(DecodeLimit::Allocations {
                        observed: requested,
                        maximum: ordinal,
                    })
                })?;
                reply_ids.push(facts.identifier);
                budget.reference(raw.len(), true)?;
                if target_ordinal == Some(ordinal) {
                    target = Some(field);
                    target_reference = Some(facts);
                }
            },
            STORAGE_UUID_FIELD => {
                if uuid_seen {
                    return Err(DecodeError::duplicate(
                        "TSD.CommentStorageArchive.storage_uuid",
                    ));
                }
                require_known_field(field, 2, "TSD.CommentStorageArchive.storage_uuid")?;
                let value = validate_raw_uuid(
                    &source[field.payload_start..field.payload_end],
                    &mut budget,
                    2,
                )?;
                uuid_seen = true;
                storage_uuid_field = Some(field);
                storage_uuid_value = Some(value);
            },
            _ => {},
        }
    }
    Ok(RawScanSummary {
        report: budget.report(),
        reply_ids,
        target,
        target_reference,
        text: text_field,
        creation_date: creation_date_field,
        author: author_field,
        author_reference,
        storage_uuid: storage_uuid_field,
        storage_uuid_value,
        max_group_depth,
    })
}
