use super::{
    Budget, DecodeError, DecodeOptions, FOOTER_ROWS_FIELD, HEADER_COLUMNS_FIELD,
    HEADER_COLUMNS_FROZEN_FIELD, HEADER_ROWS_FIELD, HEADER_ROWS_FROZEN_FIELD, Kind, MAX_RECURSION,
    REPEATING_HEADER_COLUMNS_FIELD, REPEATING_HEADER_ROWS_FIELD, TABLE_COLUMNS_FIELD,
    TABLE_ROWS_FIELD, TableHeaderSettingsSnapshot, WireResourceLimit, known_field,
};

pub(super) fn validate(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let hard = usize::try_from(buffa::MAX_MESSAGE_BYTES)
        .map_err(|_conversion| DecodeError(Kind::Projection))?;
    if options.bytes > hard {
        return Err(DecodeError::resource(WireResourceLimit::Bytes {
            observed: options.bytes,
            maximum: hard,
        }));
    }
    if source.len() > options.bytes {
        return Err(DecodeError::resource(WireResourceLimit::Bytes {
            observed: source.len(),
            maximum: options.bytes,
        }));
    }
    if options.recursion == 0 || options.recursion > MAX_RECURSION {
        return Err(DecodeError::resource(WireResourceLimit::Nesting {
            observed: options.recursion,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}
pub(super) fn preflight_mode(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    strict_unknown: bool,
) -> Result<TableHeaderSettingsSnapshot, DecodeError> {
    budget.charge(source.len())?;
    let mut snapshot = TableHeaderSettingsSnapshot {
        rows: 0,
        columns: 0,
        header_rows: None,
        header_columns: None,
        footer_rows: None,
        header_rows_frozen: None,
        header_columns_frozen: None,
        repeating_header_rows_enabled: None,
        repeating_header_columns_enabled: None,
    };
    let mut seen = 0u64;
    let mut remaining = source;
    while !remaining.is_empty() {
        let (tag, key_canonical) = varint(&mut remaining)?;
        let raw =
            u32::try_from(tag).map_err(|_conversion| buffa::DecodeError::InvalidFieldNumber)?;
        let field_number = raw >> 3;
        if field_number == 0 {
            return Err(buffa::DecodeError::InvalidFieldNumber.into());
        }
        if !key_canonical && (strict_unknown || known_field(field_number)) {
            return Err(DecodeError::noncanonical("protobuf field key"));
        }
        budget.field()?;
        if raw & 7 != 0 {
            skip(
                &mut remaining,
                field_number,
                raw & 7,
                options.recursion,
                budget,
                strict_unknown,
            )?;
            if known_field(field_number) {
                return Err(buffa::DecodeError::WireTypeMismatch {
                    field_number,
                    expected: 0,
                    actual: (raw & 7) as u8,
                }
                .into());
            }
            continue;
        }
        let (value, value_canonical) = varint(&mut remaining)?;
        if !value_canonical && (strict_unknown || known_field(field_number)) {
            return Err(DecodeError::noncanonical("protobuf varint value"));
        }
        let bit = 1u64.checked_shl(field_number).unwrap_or(0);
        let name = match field_number {
            TABLE_ROWS_FIELD => "TST.TableModelArchive.number_of_rows",
            TABLE_COLUMNS_FIELD => "TST.TableModelArchive.number_of_columns",
            HEADER_ROWS_FIELD => "TST.TableModelArchive.number_of_header_rows",
            HEADER_COLUMNS_FIELD => "TST.TableModelArchive.number_of_header_columns",
            FOOTER_ROWS_FIELD => "TST.TableModelArchive.number_of_footer_rows",
            HEADER_ROWS_FROZEN_FIELD => "TST.TableModelArchive.header_rows_frozen",
            HEADER_COLUMNS_FROZEN_FIELD => "TST.TableModelArchive.header_columns_frozen",
            REPEATING_HEADER_ROWS_FIELD => "TST.TableModelArchive.repeating_header_rows_enabled",
            REPEATING_HEADER_COLUMNS_FIELD => {
                "TST.TableModelArchive.repeating_header_columns_enabled"
            },
            _ => continue,
        };
        if seen & bit != 0 {
            return Err(DecodeError::duplicate(name));
        }
        seen |= bit;
        let parsed_u32 = u32::try_from(value)
            .map_err(|_conversion| DecodeError::noncanonical("uint32 scalar exceeds u32"))?;
        match field_number {
            TABLE_ROWS_FIELD => snapshot.rows = parsed_u32,
            TABLE_COLUMNS_FIELD => snapshot.columns = parsed_u32,
            HEADER_ROWS_FIELD => snapshot.header_rows = Some(parsed_u32),
            HEADER_COLUMNS_FIELD => snapshot.header_columns = Some(parsed_u32),
            FOOTER_ROWS_FIELD => snapshot.footer_rows = Some(parsed_u32),
            HEADER_ROWS_FROZEN_FIELD => snapshot.header_rows_frozen = Some(boolean(value)?),
            HEADER_COLUMNS_FROZEN_FIELD => snapshot.header_columns_frozen = Some(boolean(value)?),
            REPEATING_HEADER_ROWS_FIELD => {
                snapshot.repeating_header_rows_enabled = Some(boolean(value)?);
            },
            REPEATING_HEADER_COLUMNS_FIELD => {
                snapshot.repeating_header_columns_enabled = Some(boolean(value)?);
            },
            _ => {},
        }
    }
    if seen & (1 << TABLE_ROWS_FIELD) == 0 {
        return Err(DecodeError::missing("TST.TableModelArchive.number_of_rows"));
    }
    if seen & (1 << TABLE_COLUMNS_FIELD) == 0 {
        return Err(DecodeError::missing(
            "TST.TableModelArchive.number_of_columns",
        ));
    }
    Ok(snapshot)
}
fn boolean(value: u64) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::noncanonical("bool scalar is not zero or one")),
    }
}
pub(super) fn varint(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let original = *source;
    let mut value = 0;
    for index in 0..10 {
        let byte = *original
            .get(index)
            .ok_or(buffa::DecodeError::UnexpectedEof)?;
        if index == 9 && byte > 1 {
            return Err(buffa::DecodeError::VarintTooLong.into());
        }
        value |= u64::from(byte & 127) << (index * 7);
        if byte & 128 == 0 {
            *source = &original[index + 1..];
            let mut remaining = value;
            let mut canonical_length = 1;
            while remaining >= 128 {
                remaining >>= 7;
                canonical_length += 1;
            }
            return Ok((value, canonical_length == index + 1));
        }
    }
    Err(buffa::DecodeError::VarintTooLong.into())
}
pub(super) fn skip(
    s: &mut &[u8],
    number: u32,
    wire: u32,
    depth: u32,
    budget: &mut Budget,
    strict_unknown: bool,
) -> Result<(), DecodeError> {
    match wire {
        0 => {
            let (_, canonical) = varint(s)?;
            if strict_unknown && !canonical {
                return Err(DecodeError::noncanonical("protobuf varint value"));
            }
            Ok(())
        },
        1 => take(s, 8),
        2 => {
            let (length, canonical) = varint(s)?;
            if strict_unknown && !canonical {
                return Err(DecodeError::noncanonical("length-delimited size"));
            }
            take(
                s,
                usize::try_from(length)
                    .map_err(|_conversion| buffa::DecodeError::MessageTooLarge)?,
            )
        },
        3 => skip_group(
            s,
            number,
            depth.checked_sub(1).ok_or_else(|| budget.nesting())?,
            budget,
            strict_unknown,
        ),
        4 => Err(buffa::DecodeError::InvalidEndGroup(number).into()),
        5 => take(s, 4),
        _ => Err(buffa::DecodeError::InvalidWireType(wire).into()),
    }
}

fn skip_group(
    s: &mut &[u8],
    expected: u32,
    depth: u32,
    budget: &mut Budget,
    strict_unknown: bool,
) -> Result<(), DecodeError> {
    budget.max_depth = budget
        .max_depth
        .max(budget.max_recursion.saturating_sub(depth));
    loop {
        if s.is_empty() {
            return Err(buffa::DecodeError::UnexpectedEof.into());
        }
        let (tag, canonical) = varint(s)?;
        if strict_unknown && !canonical {
            return Err(DecodeError::noncanonical("protobuf field key"));
        }
        budget.field()?;
        let raw =
            u32::try_from(tag).map_err(|_conversion| buffa::DecodeError::InvalidFieldNumber)?;
        let number = raw >> 3;
        if number == 0 {
            return Err(buffa::DecodeError::InvalidFieldNumber.into());
        }
        let wire = raw & 7;
        if wire == 4 {
            if number == expected {
                return Ok(());
            }
            return Err(buffa::DecodeError::InvalidEndGroup(number).into());
        }
        skip(s, number, wire, depth, budget, strict_unknown)?;
    }
}
fn take(s: &mut &[u8], n: usize) -> Result<(), DecodeError> {
    if s.len() < n {
        return Err(buffa::DecodeError::UnexpectedEof.into());
    }
    *s = &s[n..];
    Ok(())
}
