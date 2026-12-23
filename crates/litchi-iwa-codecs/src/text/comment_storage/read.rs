use super::{
    AUTHOR_FIELD, CREATION_DATE_FIELD, CommentStorageSnapshot, CommentStorageVisitor,
    DATE_SECONDS_FIELD, DateSnapshot, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    MAX_RECURSION_LIMIT, MIN_SIGN_EXTENDED_INT32, REFERENCE_DEPRECATED_EXTERNAL_FIELD,
    REFERENCE_DEPRECATED_TYPE_FIELD, REFERENCE_IDENTIFIER_FIELD, REPLIES_FIELD, ReferenceRecord,
    ReferenceSnapshot, STORAGE_UUID_FIELD, TEXT_FIELD, UUID_LOWER_FIELD, UUID_UPPER_FIELD,
    UuidSnapshot, str,
};
use litchi_iwa_protos::buffa_comment_storage_generated::LitchiIwaCommentStorageProjection as projection;

/// Decode one comment-storage payload without retaining repeated replies.
pub fn decode_comment_storage_archive(
    source: &[u8],
    options: DecodeOptions,
) -> Result<CommentStorageSnapshot<'_>, DecodeError> {
    Ok(decode_comment_storage_archive_with_report(source, options)?.0)
}

/// Decode one canonical `TSP.Reference` without materializing a generated
/// message.  This narrow helper is shared by adjacent comment metadata
/// readers whose source bytes remain authoritative for preservation.
pub fn decode_reference(
    source: &[u8],
    options: DecodeOptions,
) -> Result<ReferenceSnapshot, DecodeError> {
    let mut budget = Budget::new(source, options)?;
    budget.reference(source.len(), false)?;
    let reference = decode_reference_fields(source, &mut budget, 1)?;
    parity_reference(source, reference, &mut budget, 1)?;
    Ok(reference)
}

/// Decode one comment-storage payload and return aggregate resource usage.
pub fn decode_comment_storage_archive_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(CommentStorageSnapshot<'_>, DecodeReport), DecodeError> {
    decode_comment_storage_archive_with_visitor(source, options, &mut ())
}

/// Decode one comment-storage payload and stream every reply in source order.
pub fn decode_comment_storage_archive_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn CommentStorageVisitor,
) -> Result<(CommentStorageSnapshot<'source>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_root(source, &mut budget, 1, visitor)?;
    Ok((snapshot, budget.report()))
}

/// Compatibility alias emphasizing the visitor's reply stream.
pub fn decode_comment_storage_with_visitor<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut dyn CommentStorageVisitor,
) -> Result<(CommentStorageSnapshot<'source>, DecodeReport), DecodeError> {
    decode_comment_storage_archive_with_visitor(source, options, visitor)
}

/// Stream replies through a closure without exposing a generated collection.
pub fn visit_comment_storage_replies<'source, F>(
    source: &'source [u8],
    options: DecodeOptions,
    visitor: &mut F,
) -> Result<(CommentStorageSnapshot<'source>, DecodeReport), DecodeError>
where
    F: for<'reply> FnMut(ReferenceRecord<'reply>) -> Result<(), DecodeError>,
{
    struct ClosureVisitor<'visitor, F: ?Sized>(&'visitor mut F);
    impl<F> CommentStorageVisitor for ClosureVisitor<'_, F>
    where
        F: FnMut(ReferenceRecord<'_>) -> Result<(), DecodeError> + ?Sized,
    {
        fn visit_reply(&mut self, reply: ReferenceRecord<'_>) -> Result<(), DecodeError> {
            (self.0)(reply)
        }
    }
    let mut closure = ClosureVisitor(visitor);
    decode_comment_storage_archive_with_visitor(source, options, &mut closure)
}

fn decode_root<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
    visitor: &mut dyn CommentStorageVisitor,
) -> Result<CommentStorageSnapshot<'source>, DecodeError> {
    budget.message(source, depth)?;
    let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
    let mut text = None;
    let mut creation_date = None;
    let mut raw_creation_date = None;
    let mut author = None;
    let mut raw_author = None;
    let mut storage_uuid = None;
    let mut raw_storage_uuid = None;
    let mut remaining = source;

    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            TEXT_FIELD => {
                require_decoded_known_field(field, 2, "TSD.CommentStorageArchive.text")?;
                if text.is_some() {
                    return Err(DecodeError::duplicate("TSD.CommentStorageArchive.text"));
                }
                let value = field.bytes()?;
                text = Some(strict_utf8(
                    value,
                    budget,
                    "TSD.CommentStorageArchive.text",
                )?);
            },
            CREATION_DATE_FIELD => {
                require_decoded_known_field(field, 2, "TSD.CommentStorageArchive.creation_date")?;
                if creation_date.is_some() {
                    return Err(DecodeError::duplicate(
                        "TSD.CommentStorageArchive.creation_date",
                    ));
                }
                let raw = field.bytes()?;
                let value = decode_date(raw, budget, child_depth)?;
                creation_date = Some(value);
                raw_creation_date = Some(raw);
            },
            AUTHOR_FIELD => {
                require_decoded_known_field(field, 2, "TSD.CommentStorageArchive.author")?;
                if author.is_some() {
                    return Err(DecodeError::duplicate("TSD.CommentStorageArchive.author"));
                }
                let raw = field.bytes()?;
                budget.reference(raw.len(), false)?;
                let value = decode_reference_fields(raw, budget, child_depth)?;
                author = Some(value);
                raw_author = Some(raw);
            },
            REPLIES_FIELD => {
                require_decoded_known_field(field, 2, "TSD.CommentStorageArchive.replies")?;
                let raw = field.bytes()?;
                budget.reference(raw.len(), true)?;
                let reference = decode_reference_fields(raw, budget, child_depth)?;
                parity_reference(raw, reference, budget, child_depth)?;
                visitor.visit_reply(ReferenceRecord { raw, reference })?;
            },
            STORAGE_UUID_FIELD => {
                require_decoded_known_field(field, 2, "TSD.CommentStorageArchive.storage_uuid")?;
                if storage_uuid.is_some() {
                    return Err(DecodeError::duplicate(
                        "TSD.CommentStorageArchive.storage_uuid",
                    ));
                }
                let raw = field.bytes()?;
                let value = decode_uuid(raw, budget, child_depth)?;
                storage_uuid = Some(value);
                raw_storage_uuid = Some(raw);
            },
            _ => {},
        }
    }

    let snapshot = CommentStorageSnapshot {
        text,
        creation_date,
        author,
        storage_uuid,
    };

    // Buffa's root view is lazy. Charge and force every selected child so the
    // parity pass is covered by the same aggregate work/depth policy.
    budget.message(source, depth)?;
    let view: projection::CommentStorageArchiveLazyView<'source> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let projected = force_root_projection(
        &view,
        budget,
        child_depth,
        raw_creation_date,
        raw_author,
        raw_storage_uuid,
    )?;
    if projected != snapshot {
        return Err(DecodeError::invalid());
    }
    Ok(snapshot)
}

fn force_root_projection<'source>(
    view: &projection::CommentStorageArchiveLazyView<'source>,
    budget: &mut Budget,
    child_depth: u32,
    raw_creation_date: Option<&'source [u8]>,
    raw_author: Option<&'source [u8]>,
    raw_storage_uuid: Option<&'source [u8]>,
) -> Result<CommentStorageSnapshot<'source>, DecodeError> {
    let creation_date = match (view.creation_date.get()?, raw_creation_date) {
        (Some(date), Some(raw)) => {
            budget.message(raw, child_depth)?;
            Some(force_date_projection(&date)?)
        },
        (None, None) => None,
        _ => return Err(DecodeError::invalid()),
    };
    let author = match (view.author.get()?, raw_author) {
        (Some(author), Some(raw)) => {
            budget.message(raw, child_depth)?;
            Some(force_reference_projection(&author)?)
        },
        (None, None) => None,
        _ => return Err(DecodeError::invalid()),
    };
    let storage_uuid = match (view.storage_uuid.get()?, raw_storage_uuid) {
        (Some(uuid), Some(raw)) => {
            budget.message(raw, child_depth)?;
            Some(force_uuid_projection(&uuid)?)
        },
        (None, None) => None,
        _ => return Err(DecodeError::invalid()),
    };
    Ok(CommentStorageSnapshot {
        text: view.text,
        creation_date,
        author,
        storage_uuid,
    })
}

fn parity_reference(
    source: &[u8],
    strict: ReferenceSnapshot,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let view: projection::ReferenceLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    if force_reference_projection(&view)? != strict {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn force_date_projection(view: &projection::DateLazyView<'_>) -> Result<DateSnapshot, DecodeError> {
    if !view.has_seconds() {
        return Err(DecodeError::missing("TSP.Date.seconds"));
    }
    Ok(DateSnapshot::from_bits(view.seconds.to_bits()))
}

fn force_reference_projection(
    view: &projection::ReferenceLazyView<'_>,
) -> Result<ReferenceSnapshot, DecodeError> {
    if !view.has_identifier() {
        return Err(DecodeError::missing("TSP.Reference.identifier"));
    }
    Ok(ReferenceSnapshot {
        identifier: view.identifier,
        deprecated_type: view.deprecated_type,
        deprecated_is_external: view.deprecated_is_external,
    })
}

fn force_uuid_projection(view: &projection::UuidLazyView<'_>) -> Result<UuidSnapshot, DecodeError> {
    if !view.has_lower() {
        return Err(DecodeError::missing("TSP.UUID.lower"));
    }
    if !view.has_upper() {
        return Err(DecodeError::missing("TSP.UUID.upper"));
    }
    Ok(UuidSnapshot::from_parts(view.lower, view.upper))
}

fn decode_date(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<DateSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut seconds = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number == DATE_SECONDS_FIELD {
            require_decoded_known_field(field, 1, "TSP.Date.seconds")?;
            if seconds.is_some() {
                return Err(DecodeError::duplicate("TSP.Date.seconds"));
            }
            seconds = Some(field.fixed64()?);
        }
    }
    seconds
        .map(DateSnapshot::from_bits)
        .ok_or_else(|| DecodeError::missing("TSP.Date.seconds"))
}

fn decode_reference_fields(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ReferenceSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                require_decoded_known_field(field, 0, "TSP.Reference.identifier")?;
                if identifier.is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.identifier"));
                }
                identifier = Some(field.varint()?);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                require_decoded_known_field(field, 0, "TSP.Reference.deprecated_type")?;
                if deprecated_type.is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.deprecated_type"));
                }
                deprecated_type = Some(canonical_int32(field.varint()?)?);
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                require_decoded_known_field(field, 0, "TSP.Reference.deprecated_is_external")?;
                if deprecated_is_external.is_some() {
                    return Err(DecodeError::duplicate(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                deprecated_is_external = Some(canonical_bool(field.varint()?)?);
            },
            _ => {},
        }
    }
    Ok(ReferenceSnapshot {
        identifier: identifier.ok_or_else(|| DecodeError::missing("TSP.Reference.identifier"))?,
        deprecated_type,
        deprecated_is_external,
    })
}

fn decode_uuid(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<UuidSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let mut lower = None;
    let mut upper = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            UUID_LOWER_FIELD => {
                require_decoded_known_field(field, 0, "TSP.UUID.lower")?;
                if lower.is_some() {
                    return Err(DecodeError::duplicate("TSP.UUID.lower"));
                }
                lower = Some(field.varint()?);
            },
            UUID_UPPER_FIELD => {
                require_decoded_known_field(field, 0, "TSP.UUID.upper")?;
                if upper.is_some() {
                    return Err(DecodeError::duplicate("TSP.UUID.upper"));
                }
                upper = Some(field.varint()?);
            },
            _ => {},
        }
    }
    Ok(UuidSnapshot::from_parts(
        lower.ok_or_else(|| DecodeError::missing("TSP.UUID.lower"))?,
        upper.ok_or_else(|| DecodeError::missing("TSP.UUID.upper"))?,
    ))
}

fn strict_utf8<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    field: &'static str,
) -> Result<&'source str, DecodeError> {
    let value = str::from_utf8(source).map_err(|_error| DecodeError::utf8(field))?;
    budget.text(source.len())?;
    Ok(value)
}

pub(super) fn canonical_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::noncanonical("bool scalar is not zero or one")),
    }
}

pub(super) fn canonical_int32(value: u64) -> Result<i32, DecodeError> {
    if let Ok(value) = i32::try_from(value) {
        return Ok(value);
    }
    if value < MIN_SIGN_EXTENDED_INT32 {
        return Err(DecodeError::noncanonical(
            "int32 scalar is not a sign-extended 32-bit value",
        ));
    }
    i32::try_from(i64::from_ne_bytes(value.to_ne_bytes()))
        .map_err(|_error| DecodeError::noncanonical("int32 scalar is out of range"))
}

#[derive(Clone, Copy, Debug)]
struct Field<'source> {
    number: u32,
    wire_type: u8,
    value: Value<'source>,
    key_canonical: bool,
    value_canonical: bool,
    length_canonical: bool,
}

impl<'source> Field<'source> {
    fn varint(self) -> Result<u64, DecodeError> {
        match (self.wire_type, self.value) {
            (0, Value::Varint(value)) => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }

    fn fixed64(self) -> Result<u64, DecodeError> {
        match (self.wire_type, self.value) {
            (1, Value::Fixed64(value)) => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }

    fn bytes(self) -> Result<&'source [u8], DecodeError> {
        match (self.wire_type, self.value) {
            (2, Value::Bytes(value)) => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }
}

fn require_decoded_known_field(
    field: Field<'_>,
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

#[derive(Clone, Copy, Debug)]
enum Value<'source> {
    Varint(u64),
    Fixed64(u64),
    Bytes(&'source [u8]),
    Group,
    Fixed32,
}

enum ParseItem<'source> {
    Field(Field<'source>),
    EndGroup(u32),
}

fn next_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<Field<'source>>, DecodeError> {
    match parse_field(source, budget, depth)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(number)) => {
            Err(buffa::DecodeError::InvalidEndGroup(number).into())
        },
        None => Ok(None),
    }
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.observe_depth(depth)?;
    budget.field()?;
    let (tag, key_canonical) = take_varint(source)?;
    let raw_number = tag >> 3;
    let number =
        u32::try_from(raw_number).map_err(|_error| buffa::DecodeError::InvalidFieldNumber)?;
    if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER {
        return Err(buffa::DecodeError::InvalidFieldNumber.into());
    }
    let wire_type = u8::try_from(tag & 7).map_err(|_error| DecodeError::invalid())?;
    let mut value_canonical = true;
    let mut length_canonical = true;
    let value = match wire_type {
        0 => {
            let (value, canonical) = take_varint(source)?;
            value_canonical = canonical;
            Value::Varint(value)
        },
        1 => Value::Fixed64(u64::from_le_bytes(
            take_exact(source, 8)?
                .try_into()
                .map_err(|_error| DecodeError::invalid())?,
        )),
        2 => {
            let (length, canonical) = take_varint(source)?;
            length_canonical = canonical;
            let length =
                usize::try_from(length).map_err(|_error| buffa::DecodeError::MessageTooLarge)?;
            Value::Bytes(take_exact(source, length)?)
        },
        3 => {
            let child_depth = depth.checked_add(1).ok_or_else(DecodeError::invalid)?;
            skip_group(source, number, budget, child_depth)?;
            Value::Group
        },
        4 => return Ok(Some(ParseItem::EndGroup(number))),
        5 => {
            let _ = take_exact(source, 4)?;
            Value::Fixed32
        },
        _ => {
            return Err(buffa::DecodeError::InvalidWireType(u32::from(wire_type)).into());
        },
    };
    Ok(Some(ParseItem::Field(Field {
        number,
        wire_type,
        value,
        key_canonical,
        value_canonical,
        length_canonical,
    })))
}

fn skip_group(
    source: &mut &[u8],
    expected: u32,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    loop {
        match parse_field(source, budget, depth)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected => return Ok(()),
            Some(ParseItem::EndGroup(number)) => {
                return Err(buffa::DecodeError::InvalidEndGroup(number).into());
            },
            None => return Err(buffa::DecodeError::UnexpectedEof.into()),
        }
    }
}

fn take_exact<'source>(
    source: &mut &'source [u8],
    amount: usize,
) -> Result<&'source [u8], DecodeError> {
    if source.len() < amount {
        return Err(buffa::DecodeError::UnexpectedEof.into());
    }
    let (selected, remaining) = source.split_at(amount);
    *source = remaining;
    Ok(selected)
}

fn take_varint(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *original
            .get(index)
            .ok_or(buffa::DecodeError::UnexpectedEof)?;
        if index == 9 && byte > 1 {
            return Err(buffa::DecodeError::VarintTooLong.into());
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            let consumed = index.checked_add(1).ok_or_else(DecodeError::invalid)?;
            *source = &original[consumed..];
            return Ok((value, encoded_varint_len(value) == consumed));
        }
    }
    Err(buffa::DecodeError::VarintTooLong.into())
}

pub(super) const fn encoded_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

struct Budget {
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

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        let hard_bytes =
            usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::invalid())?;
        if options.max_message_bytes > hard_bytes {
            return Err(DecodeError::resource(DecodeLimit::Bytes {
                observed: options.max_message_bytes,
                maximum: hard_bytes,
            }));
        }
        if source.len() > options.max_message_bytes {
            return Err(DecodeError::resource(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: options.max_message_bytes,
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
        if source.len() > self.options.max_message_bytes {
            return Err(DecodeError::resource(DecodeLimit::Bytes {
                observed: source.len(),
                maximum: self.options.max_message_bytes,
            }));
        }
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
