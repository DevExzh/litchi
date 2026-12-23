use super::{
    AUTHOR_COLOR_FIELD, AUTHOR_IS_PUBLIC_FIELD, AUTHOR_NAME_FIELD, AUTHOR_PUBLIC_ID_FIELD,
    AUTHOR_PUBLIC_IDS_FIELD, AnnotationAuthorSnapshot, AnnotationAuthorStorageSnapshot,
    AuthorReferenceSnapshot, AuthorSnapshot, AuthorStorageSnapshot, COLOR_ALPHA_FIELD,
    COLOR_BLACK_FIELD, COLOR_BLUE_FIELD, COLOR_CYAN_FIELD, COLOR_GREEN_FIELD, COLOR_MAGENTA_FIELD,
    COLOR_MODEL_FIELD, COLOR_RED_FIELD, COLOR_RGBSPACE_FIELD, COLOR_WHITE_FIELD,
    COLOR_YELLOW_FIELD, ColorSnapshot, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    MAX_RECURSION_LIMIT, MIN_SIGN_EXTENDED_INT32, REFERENCE_DEPRECATED_EXTERNAL_FIELD,
    REFERENCE_DEPRECATED_TYPE_FIELD, REFERENCE_IDENTIFIER_FIELD, STORAGE_AUTHOR_FIELD, str,
};
use litchi_iwa_protos::buffa_annotation_author_generated::LitchiIwaAnnotationAuthorProjection as projection;

/// Decode one annotation-author payload.
pub fn decode_annotation_author(
    source: &[u8],
    options: DecodeOptions,
) -> Result<AnnotationAuthorSnapshot<'_>, DecodeError> {
    Ok(decode_annotation_author_with_report(source, options)?.0)
}

/// Decode one annotation-author payload and return strict resource usage.
pub fn decode_annotation_author_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(AnnotationAuthorSnapshot<'_>, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let (snapshot, raw_color) = decode_author_strict(source, &mut budget, 1)?;
    parity_author(source, &snapshot, raw_color, &mut budget)?;
    Ok((snapshot, budget.report()))
}

/// Decode one annotation-author storage payload.
pub fn decode_annotation_author_storage(
    source: &[u8],
    options: DecodeOptions,
) -> Result<AnnotationAuthorStorageSnapshot, DecodeError> {
    Ok(decode_annotation_author_storage_with_report(source, options)?.0)
}

/// Decode author storage and return strict resource usage.
pub fn decode_annotation_author_storage_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(AnnotationAuthorStorageSnapshot, DecodeReport), DecodeError> {
    let mut budget = Budget::new(source, options)?;
    let snapshot = decode_storage_strict(source, &mut budget, 1)?.0;
    parity_storage(source, &snapshot, &mut budget)?;
    Ok((snapshot, budget.report()))
}

/// Compatibility spelling for archive-oriented package owners.
pub fn decode_annotation_author_archive(
    source: &[u8],
    options: DecodeOptions,
) -> Result<AnnotationAuthorSnapshot<'_>, DecodeError> {
    decode_annotation_author(source, options)
}

/// Compatibility spelling for archive-oriented package owners.
pub fn decode_annotation_author_storage_archive(
    source: &[u8],
    options: DecodeOptions,
) -> Result<AnnotationAuthorStorageSnapshot, DecodeError> {
    decode_annotation_author_storage(source, options)
}

/// Concise neutral spelling for an author payload reader.
pub fn decode_author(
    source: &[u8],
    options: DecodeOptions,
) -> Result<AuthorSnapshot<'_>, DecodeError> {
    decode_annotation_author(source, options)
}

/// Concise neutral spelling for an author-storage reader.
pub fn decode_author_storage(
    source: &[u8],
    options: DecodeOptions,
) -> Result<AuthorStorageSnapshot, DecodeError> {
    decode_annotation_author_storage(source, options)
}

#[derive(Clone, Copy, Debug, PartialEq)]
struct ColorValues {
    model: i32,
    red: Option<f32>,
    green: Option<f32>,
    blue: Option<f32>,
    alpha: Option<f32>,
    cyan: Option<f32>,
    magenta: Option<f32>,
    yellow: Option<f32>,
    black: Option<f32>,
    white: Option<f32>,
    rgbspace: Option<i32>,
}

#[derive(Clone, Copy, Debug)]
pub(super) struct Field<'source> {
    pub(super) number: u32,
    wire_type: u8,
    value: Value<'source>,
    key_canonical: bool,
    value_canonical: bool,
    length_canonical: bool,
    pub(super) start: usize,
    pub(super) end: usize,
}

#[derive(Clone, Copy, Debug)]
enum Value<'source> {
    Varint(u64),
    Fixed64,
    Bytes(&'source [u8]),
    Group,
    Fixed32(u32),
}

enum ParseItem<'source> {
    Field(Field<'source>),
    EndGroup(u32),
}

impl<'source> Field<'source> {
    fn bytes(self) -> Result<&'source [u8], DecodeError> {
        match self.value {
            Value::Bytes(value) if self.wire_type == 2 => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }

    fn varint(self) -> Result<u64, DecodeError> {
        match self.value {
            Value::Varint(value) if self.wire_type == 0 => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }

    fn fixed32(self) -> Result<u32, DecodeError> {
        match self.value {
            Value::Fixed32(value) if self.wire_type == 5 => Ok(value),
            _ => Err(DecodeError::invalid()),
        }
    }
}

fn decode_author_strict<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(AnnotationAuthorSnapshot<'source>, Option<&'source [u8]>), DecodeError> {
    budget.message(source, depth)?;
    let fields = parse_fields(source, budget, depth)?;
    let mut name = None;
    let mut color = None;
    let mut raw_color = None;
    let mut public_id = None;
    let mut is_public_author = None;
    let mut public_ids = Vec::new();
    for field in fields {
        validate_wire_field(field)?;
        match field.number {
            AUTHOR_NAME_FIELD => {
                require_wire(field, 2, "TSK.AnnotationAuthorArchive.name")?;
                if name.is_some() {
                    return Err(DecodeError::duplicate("TSK.AnnotationAuthorArchive.name"));
                }
                name = Some(strict_string(
                    field.bytes()?,
                    budget,
                    "TSK.AnnotationAuthorArchive.name",
                )?);
            },
            AUTHOR_COLOR_FIELD => {
                require_wire(field, 2, "TSK.AnnotationAuthorArchive.color")?;
                if color.is_some() {
                    return Err(DecodeError::duplicate("TSK.AnnotationAuthorArchive.color"));
                }
                let raw = field.bytes()?;
                let value = decode_color_strict(
                    raw,
                    budget,
                    depth.checked_add(1).ok_or_else(DecodeError::invalid)?,
                )?;
                raw_color = Some(raw);
                color = Some(value);
            },
            AUTHOR_PUBLIC_ID_FIELD => {
                require_wire(field, 2, "TSK.AnnotationAuthorArchive.public_id")?;
                if public_id.is_some() {
                    return Err(DecodeError::duplicate(
                        "TSK.AnnotationAuthorArchive.public_id",
                    ));
                }
                public_id = Some(strict_string(
                    field.bytes()?,
                    budget,
                    "TSK.AnnotationAuthorArchive.public_id",
                )?);
            },
            AUTHOR_IS_PUBLIC_FIELD => {
                require_wire(field, 0, "TSK.AnnotationAuthorArchive.is_public_author")?;
                if is_public_author.is_some() {
                    return Err(DecodeError::duplicate(
                        "TSK.AnnotationAuthorArchive.is_public_author",
                    ));
                }
                is_public_author = Some(canonical_bool(field.varint()?)?);
            },
            AUTHOR_PUBLIC_IDS_FIELD => {
                require_wire(field, 2, "TSK.AnnotationAuthorArchive.public_ids")?;
                let value = strict_string(
                    field.bytes()?,
                    budget,
                    "TSK.AnnotationAuthorArchive.public_ids",
                )?;
                reserve_push(&mut public_ids, value, budget)?;
            },
            _ => {},
        }
    }
    Ok((
        AnnotationAuthorSnapshot {
            name,
            color: color.map(color_snapshot),
            public_id,
            is_public_author,
            public_ids,
        },
        raw_color,
    ))
}

fn decode_color_strict(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ColorValues, DecodeError> {
    budget.message(source, depth)?;
    let fields = parse_fields(source, budget, depth)?;
    let mut model = None;
    let mut red = None;
    let mut green = None;
    let mut blue = None;
    let mut alpha = None;
    let mut cyan = None;
    let mut magenta = None;
    let mut yellow = None;
    let mut black = None;
    let mut white = None;
    let mut rgbspace = None;
    for field in fields {
        validate_wire_field(field)?;
        match field.number {
            COLOR_MODEL_FIELD => {
                require_wire(field, 0, "TSP.Color.model")?;
                if model.replace(canonical_int32(field.varint()?)?).is_some() {
                    return Err(DecodeError::duplicate("TSP.Color.model"));
                }
            },
            COLOR_RED_FIELD => assign_color(&mut red, field, "TSP.Color.r")?,
            COLOR_GREEN_FIELD => assign_color(&mut green, field, "TSP.Color.g")?,
            COLOR_BLUE_FIELD => assign_color(&mut blue, field, "TSP.Color.b")?,
            COLOR_ALPHA_FIELD => assign_color(&mut alpha, field, "TSP.Color.a")?,
            COLOR_CYAN_FIELD => assign_color(&mut cyan, field, "TSP.Color.c")?,
            COLOR_MAGENTA_FIELD => assign_color(&mut magenta, field, "TSP.Color.m")?,
            COLOR_YELLOW_FIELD => assign_color(&mut yellow, field, "TSP.Color.y")?,
            COLOR_BLACK_FIELD => assign_color(&mut black, field, "TSP.Color.k")?,
            COLOR_WHITE_FIELD => assign_color(&mut white, field, "TSP.Color.w")?,
            COLOR_RGBSPACE_FIELD => {
                require_wire(field, 0, "TSP.Color.rgbspace")?;
                if rgbspace
                    .replace(canonical_int32(field.varint()?)?)
                    .is_some()
                {
                    return Err(DecodeError::duplicate("TSP.Color.rgbspace"));
                }
            },
            _ => {},
        }
    }
    Ok(ColorValues {
        model: model.ok_or_else(|| DecodeError::missing("TSP.Color.model"))?,
        red,
        green,
        blue,
        alpha,
        cyan,
        magenta,
        yellow,
        black,
        white,
        rgbspace,
    })
}

fn assign_color(
    destination: &mut Option<f32>,
    field: Field<'_>,
    name: &'static str,
) -> Result<(), DecodeError> {
    require_wire(field, 5, name)?;
    if destination.is_some() {
        return Err(DecodeError::duplicate(name));
    }
    let value = f32::from_bits(field.fixed32()?);
    if !value.is_finite() {
        return Err(DecodeError::nonfinite_color(name));
    }
    *destination = Some(value);
    Ok(())
}

pub(super) fn decode_storage_strict<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(AnnotationAuthorStorageSnapshot, Vec<Field<'source>>), DecodeError> {
    budget.message(source, depth)?;
    let fields = parse_fields(source, budget, depth)?;
    let mut author_refs = Vec::new();
    for field in &fields {
        validate_wire_field(*field)?;
        if field.number != STORAGE_AUTHOR_FIELD {
            continue;
        }
        require_wire(
            *field,
            2,
            "TSK.AnnotationAuthorStorageArchive.annotation_author",
        )?;
        let raw = field.bytes()?;
        budget.reference(raw.len())?;
        let reference = decode_reference_strict(
            raw,
            budget,
            depth.checked_add(1).ok_or_else(DecodeError::invalid)?,
        )?;
        reserve_push(&mut author_refs, reference, budget)?;
    }
    Ok((AnnotationAuthorStorageSnapshot { author_refs }, fields))
}

fn decode_reference_strict(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<AuthorReferenceSnapshot, DecodeError> {
    budget.message(source, depth)?;
    let fields = parse_fields(source, budget, depth)?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    for field in fields {
        validate_wire_field(field)?;
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                require_wire(field, 0, "TSP.Reference.identifier")?;
                if identifier.replace(field.varint()?).is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.identifier"));
                }
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                require_wire(field, 0, "TSP.Reference.deprecated_type")?;
                if deprecated_type
                    .replace(canonical_int32(field.varint()?)?)
                    .is_some()
                {
                    return Err(DecodeError::duplicate("TSP.Reference.deprecated_type"));
                }
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                require_wire(field, 0, "TSP.Reference.deprecated_is_external")?;
                if deprecated_is_external
                    .replace(canonical_bool(field.varint()?)?)
                    .is_some()
                {
                    return Err(DecodeError::duplicate(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
            },
            _ => {},
        }
    }
    Ok(AuthorReferenceSnapshot {
        identifier: identifier.ok_or_else(|| DecodeError::missing("TSP.Reference.identifier"))?,
        deprecated_type,
        deprecated_is_external,
    })
}

fn parity_author(
    source: &[u8],
    strict: &AnnotationAuthorSnapshot<'_>,
    raw_color: Option<&[u8]>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.message(source, 1)?;
    let view: projection::AnnotationAuthorArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let color = match (view.color.get().map_err(DecodeError::from)?, raw_color) {
        (Some(view), Some(raw)) => {
            budget.message(raw, 2)?;
            Some(parity_color(
                &view,
                strict.color.ok_or_else(DecodeError::invalid)?,
            )?)
        },
        (None, None) => None,
        _ => return Err(DecodeError::invalid()),
    };
    if view.name != strict.name
        || view.public_id != strict.public_id
        || view.is_public_author != strict.is_public_author
        || view
            .public_ids
            .iter()
            .copied()
            .ne(strict.public_ids.iter().copied())
        || color != strict.color
    {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn parity_color(
    view: &projection::ColorLazyView<'_>,
    strict: ColorSnapshot,
) -> Result<ColorSnapshot, DecodeError> {
    if !view.has_model() {
        return Err(DecodeError::missing("TSP.Color.model"));
    }
    let projected = ColorSnapshot {
        model: view.model,
        red: view.r,
        green: view.g,
        blue: view.b,
        alpha: view.a,
        cyan: view.c,
        magenta: view.m,
        yellow: view.y,
        black: view.k,
        white: view.w,
        rgbspace: view.rgbspace,
    };
    if projected != strict {
        return Err(DecodeError::invalid());
    }
    Ok(projected)
}

pub(super) fn parity_storage(
    source: &[u8],
    strict: &AnnotationAuthorStorageSnapshot,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.message(source, 1)?;
    let view: projection::AnnotationAuthorStorageArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let mut strict_iter = strict.author_refs.iter();
    for item in &view.annotation_author {
        let reference = item.map_err(DecodeError::from)?;
        let actual = force_reference(&reference)?;
        let expected = strict_iter.next().ok_or_else(DecodeError::invalid)?;
        if actual != *expected {
            return Err(DecodeError::invalid());
        }
    }
    if strict_iter.next().is_some() {
        return Err(DecodeError::invalid());
    }
    Ok(())
}

fn force_reference(
    view: &projection::ReferenceLazyView<'_>,
) -> Result<AuthorReferenceSnapshot, DecodeError> {
    if !view.has_identifier() {
        return Err(DecodeError::missing("TSP.Reference.identifier"));
    }
    Ok(AuthorReferenceSnapshot {
        identifier: view.identifier,
        deprecated_type: view.deprecated_type,
        deprecated_is_external: view.deprecated_is_external,
    })
}

fn color_snapshot(value: ColorValues) -> ColorSnapshot {
    ColorSnapshot {
        model: value.model,
        red: value.red,
        green: value.green,
        blue: value.blue,
        alpha: value.alpha,
        cyan: value.cyan,
        magenta: value.magenta,
        yellow: value.yellow,
        black: value.black,
        white: value.white,
        rgbspace: value.rgbspace,
    }
}

fn strict_string<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    field: &'static str,
) -> Result<&'source str, DecodeError> {
    let value = str::from_utf8(source).map_err(|_error| DecodeError::utf8(field))?;
    budget.text(source.len())?;
    Ok(value)
}

pub(super) fn reserve_push<T>(
    values: &mut Vec<T>,
    value: T,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    if values.try_reserve(1).is_err() {
        return Err(DecodeError::resource(DecodeLimit::Allocations {
            observed: values.len().saturating_add(1),
            maximum: budget.options.max_allocations,
        }));
    }
    budget.allocation()?;
    values.push(value);
    Ok(())
}

fn validate_wire_field(field: Field<'_>) -> Result<(), DecodeError> {
    if !field.key_canonical {
        return Err(DecodeError::noncanonical("field key"));
    }
    match field.wire_type {
        0 if !field.value_canonical => Err(DecodeError::noncanonical("varint value")),
        2 if !field.length_canonical => Err(DecodeError::noncanonical("length value")),
        0 | 1 | 2 | 3 | 5 => Ok(()),
        _ => Err(buffa::DecodeError::InvalidWireType(u32::from(field.wire_type)).into()),
    }
}

fn require_wire(field: Field<'_>, wire_type: u8, name: &'static str) -> Result<(), DecodeError> {
    if field.wire_type != wire_type {
        return Err(DecodeError::invalid());
    }
    if !field.key_canonical {
        return Err(DecodeError::noncanonical(name));
    }
    if wire_type == 0 && !field.value_canonical {
        return Err(DecodeError::noncanonical(name));
    }
    if wire_type == 2 && !field.length_canonical {
        return Err(DecodeError::noncanonical(name));
    }
    Ok(())
}

fn parse_fields<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Vec<Field<'source>>, DecodeError> {
    let mut remaining = source;
    let mut fields = Vec::new();
    while !remaining.is_empty() {
        let before = remaining.len();
        let item = parse_field(&mut remaining, budget, depth)?;
        let end = source.len().saturating_sub(remaining.len());
        let start = source.len().saturating_sub(before);
        match item {
            Some(ParseItem::Field(mut field)) => {
                field.start = start;
                field.end = end;
                reserve_push(&mut fields, field, budget)?;
            },
            Some(ParseItem::EndGroup(number)) => {
                return Err(buffa::DecodeError::InvalidEndGroup(number).into());
            },
            None => break,
        }
    }
    Ok(fields)
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<Option<ParseItem<'source>>, DecodeError> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.field()?;
    budget.observe_depth(depth)?;
    let (tag, key_canonical) = take_varint(source)?;
    let number =
        u32::try_from(tag >> 3).map_err(|_error| buffa::DecodeError::InvalidFieldNumber)?;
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
        1 => {
            take_exact(source, 8)?;
            Value::Fixed64
        },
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
        5 => Value::Fixed32(u32::from_le_bytes(
            take_exact(source, 4)?
                .try_into()
                .map_err(|_error| DecodeError::invalid())?,
        )),
        _ => return Err(buffa::DecodeError::InvalidWireType(u32::from(wire_type)).into()),
    };
    Ok(Some(ParseItem::Field(Field {
        number,
        wire_type,
        value,
        key_canonical,
        value_canonical,
        length_canonical,
        start: 0,
        end: 0,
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

const fn encoded_varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

fn canonical_bool(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::noncanonical("bool scalar is not zero or one")),
    }
}

fn canonical_int32(value: u64) -> Result<i32, DecodeError> {
    if let Ok(value) = i32::try_from(value) {
        return Ok(value);
    }
    if value < MIN_SIGN_EXTENDED_INT32 {
        return Err(DecodeError::noncanonical("int32 scalar is out of range"));
    }
    i32::try_from(i64::from_ne_bytes(value.to_ne_bytes()))
        .map_err(|_error| DecodeError::noncanonical("int32 scalar is out of range"))
}

pub(super) struct Budget {
    options: DecodeOptions,
    source_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    references: usize,
    text_bytes: usize,
    pub(super) allocations: usize,
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Result<Self, DecodeError> {
        let hard_bytes =
            usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::invalid())?;
        if options.max_message_bytes > hard_bytes || source.len() > options.max_message_bytes {
            return Err(DecodeError::resource(DecodeLimit::Bytes {
                observed: source.len().max(options.max_message_bytes),
                maximum: hard_bytes.min(options.max_message_bytes),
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
            text_bytes: 0,
            allocations: 0,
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

    fn reference(&mut self, bytes: usize) -> Result<(), DecodeError> {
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
        self.work(bytes)
    }

    fn text(&mut self, bytes: usize) -> Result<(), DecodeError> {
        // Text is charged as work as well as a separate logical ceiling so a
        // caller cannot hide a large borrowed string behind a small field.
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
        self.work(bytes)
    }

    fn allocation(&mut self) -> Result<(), DecodeError> {
        let observed = self
            .allocations
            .checked_add(1)
            .ok_or_else(DecodeError::invalid)?;
        if observed > self.options.max_allocations {
            return Err(DecodeError::resource(DecodeLimit::Allocations {
                observed,
                maximum: self.options.max_allocations,
            }));
        }
        self.allocations = observed;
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

    pub(super) const fn report(&self) -> DecodeReport {
        DecodeReport {
            source_bytes: self.source_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            references: self.references,
            text_bytes: self.text_bytes,
            allocations: self.allocations,
        }
    }
}
