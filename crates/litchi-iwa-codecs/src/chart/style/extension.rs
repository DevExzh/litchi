use super::{
    Archive, Budget, Cow, EXTENSION_FIELD, EmptyExtension, Error, Field, Limits, MAX_FIELD_NUMBER,
    Vector, WIRE_FIXED32, WIRE_LENGTH_DELIMITED, Write, allocate, check_bytes, decode,
    decode_vector, field, locate_extension, merge, push_varint, require_wire_type, singular,
    varint_len,
};

/// The candidate payload of a [`rewrite`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Rewrite<'source> {
    pub(super) bytes: Cow<'source, [u8]>,
}

impl<'source> Rewrite<'source> {
    pub(crate) const fn from_cow(bytes: Cow<'source, [u8]>) -> Self {
        Self { bytes }
    }

    /// Whether the candidate differs from the source.
    #[must_use]
    pub fn changed(&self) -> bool {
        matches!(self.bytes, Cow::Owned(_))
    }

    /// The candidate payload.
    #[must_use]
    pub fn as_bytes(&self) -> &[u8] {
        &self.bytes
    }

    /// The candidate payload, owned.
    #[must_use]
    pub fn into_bytes(self) -> Cow<'source, [u8]> {
        self.bytes
    }
}

fn validate_write(write: Write<'_>) -> Result<(), Error> {
    let number = write.field();
    if number == 0 || number == EXTENSION_FIELD || u64::from(number) > MAX_FIELD_NUMBER {
        return Err(Error::InvalidField { field: number });
    }
    if let Write::VectorDepth { denominator, .. } = write
        && denominator != field::vector::X
        && denominator != field::vector::Y
    {
        return Err(Error::InvalidField { field: denominator });
    }
    Ok(())
}

/// Apply a batch of property writes to one style payload.
///
/// Writes apply in order. When the source has no generated extension and the
/// batch writes at least one field, the extension is created with those
/// fields in field-number order (what a protobuf encoder writes) and appended
/// to the payload; a batch that writes nothing leaves the payload unchanged.
/// An extension the batch leaves empty is kept or removed as `empty` says.
///
/// # Errors
///
/// Every [`decode`] error; [`Error::InvalidField`] for a write that names an
/// unwritable field; [`Error::InvalidScale`] for a depth over an invalid
/// stored vector; [`Error::Limit`]/[`Error::Allocation`] for the candidate.
pub fn rewrite<'source>(
    source: &'source [u8],
    archive: Archive,
    writes: &[Write<'_>],
    empty: EmptyExtension,
    limits: Limits,
) -> Result<Rewrite<'source>, Error> {
    for &write in writes {
        validate_write(write)?;
    }
    let properties = decode(source, archive, limits)?;
    let mut budget = Budget::new(limits);
    let Some(extension_field) = locate_extension(source, &mut budget)? else {
        let created = create_extension(writes, limits)?;
        let Some(created) = created else {
            return Ok(Rewrite {
                bytes: Cow::Borrowed(source),
            });
        };
        let key = (u64::from(EXTENSION_FIELD) << 3) | 2;
        let capacity =
            source.len() + varint_len(key) + varint_len(created.len() as u64) + created.len();
        let mut output = allocate(capacity, limits)?;
        output.extend_from_slice(source);
        push_varint(&mut output, key);
        push_varint(&mut output, created.len() as u64);
        output.extend_from_slice(&created);
        return Ok(Rewrite {
            bytes: Cow::Owned(output),
        });
    };
    let original = properties.extension.unwrap_or_default();
    let mut extension = Cow::Borrowed(original);
    for &write in writes {
        if let Some(next) = apply_write(&extension, write, limits)? {
            extension = Cow::Owned(next);
        }
    }
    if *extension == *original {
        return Ok(Rewrite {
            bytes: Cow::Borrowed(source),
        });
    }
    let output = if extension.is_empty() && empty == EmptyExtension::Remove {
        remove_field(source, &extension_field, limits)?
    } else {
        replace_payload(source, &extension_field, &extension, limits)?
    };
    Ok(Rewrite {
        bytes: Cow::Owned(output),
    })
}

/// A write resolved against the presence of its field.
#[derive(Debug, Clone)]
enum Resolved {
    /// Nothing to do.
    Keep,
    /// Remove the field.
    Clear,
    /// Store `value` (the encoded value bytes for the field's wire type).
    Set(Vec<u8>),
    /// Replace components of the present vector.
    Components([Option<f32>; 4]),
}

fn encode_vector(vector: Vector) -> Vec<u8> {
    let mut bytes = Vec::with_capacity(20);
    for (number, component) in [
        (field::vector::X, vector.x),
        (field::vector::Y, vector.y),
        (field::vector::Z, vector.z),
        (field::vector::W, vector.w),
    ] {
        push_varint(
            &mut bytes,
            (u64::from(number) << 3) | u64::from(WIRE_FIXED32),
        );
        bytes.extend_from_slice(&component.to_le_bytes());
    }
    bytes
}

fn int32_bytes(value: i32) -> Vec<u8> {
    let mut bytes = Vec::with_capacity(10);
    push_varint(&mut bytes, i64::from(value) as u64);
    bytes
}

/// Resolve a write; `present` is the stored vector payload (for vector
/// writes) or an empty slice for any other present field.
fn resolve(
    write: Write<'_>,
    present: Option<&[u8]>,
    budget: &mut Budget,
    limits: Limits,
) -> Result<Resolved, Error> {
    let set_or_clear = |value: Option<Vec<u8>>| value.map_or(Resolved::Clear, Resolved::Set);
    Ok(match write {
        Write::Float { value, .. } => set_or_clear(value.map(|v| v.to_le_bytes().to_vec())),
        Write::Bool { value, .. } => set_or_clear(value.map(|v| vec![u8::from(v)])),
        Write::Int32 { value, .. } => set_or_clear(value.map(int32_bytes)),
        Write::Vector { value, .. } => set_or_clear(value.map(encode_vector)),
        Write::Message { value, .. } => set_or_clear(value.map(<[u8]>::to_vec)),
        Write::MergeMessage { value, schema, .. } => Resolved::Set(match present {
            Some(existing) => merge::merge(existing, value, schema, limits)?,
            None => {
                merge::validate(value, schema, limits)?;
                value.to_vec()
            },
        }),
        Write::FloatUnlessAbsentDefault { value, default, .. } => {
            if present.is_none() && value == default {
                Resolved::Keep
            } else {
                Resolved::Set(value.to_le_bytes().to_vec())
            }
        },
        Write::BoolUnlessAbsentDefault { value, default, .. } => {
            if present.is_none() && value == default {
                Resolved::Keep
            } else {
                Resolved::Set(vec![u8::from(value)])
            }
        },
        Write::VectorComponents {
            components, absent, ..
        } => match present {
            Some(_) => Resolved::Components(components),
            None => absent.map_or(Resolved::Keep, |vector| {
                Resolved::Set(encode_vector(vector))
            }),
        },
        Write::VectorDepth {
            field: number,
            ratio,
            denominator,
            absent,
        } => match present {
            Some(stored) => {
                let stored = decode_vector(stored, budget)?;
                let denominator = if denominator == field::vector::Y {
                    stored.y
                } else {
                    stored.x
                };
                if !denominator.is_finite() || denominator <= 0.0 {
                    return Err(Error::InvalidScale { field: number });
                }
                Resolved::Components([None, None, Some(ratio * denominator), None])
            },
            None => absent.map_or(Resolved::Keep, |vector| {
                Resolved::Set(encode_vector(vector))
            }),
        },
    })
}

fn create_extension(writes: &[Write<'_>], limits: Limits) -> Result<Option<Vec<u8>>, Error> {
    // Sequential application over an empty extension: later writes of the
    // same field see the earlier ones.
    let mut fields: Vec<(u32, u8, Vec<u8>)> = Vec::new();
    let mut budget = Budget::new(limits);
    for &write in writes {
        let number = write.field();
        let index = fields.iter().position(|(kept, ..)| *kept == number);
        let present = index.map(|index| fields[index].2.as_slice());
        match resolve(write, present, &mut budget, limits)? {
            Resolved::Keep => {},
            Resolved::Clear => {
                if let Some(index) = index {
                    fields.remove(index);
                }
            },
            Resolved::Set(value) => match index {
                Some(index) => fields[index].2 = value,
                None => fields.push((number, write.wire_type(), value)),
            },
            Resolved::Components(components) => {
                let Some(index) = index else {
                    continue;
                };
                let mut vector = fields[index].2.clone();
                for (component, value) in (field::vector::X..).zip(components) {
                    if let Some(value) = value
                        && let Some(next) = apply_component(&vector, component, value, limits)?
                    {
                        vector = next;
                    }
                }
                fields[index].2 = vector;
            },
        }
    }
    if fields.is_empty() {
        return Ok(None);
    }
    fields.sort_by_key(|(number, ..)| *number);
    let mut output = Vec::new();
    for (number, wire_type, value) in fields {
        push_field(&mut output, number, wire_type, &value);
        check_bytes(output.len(), limits)?;
    }
    Ok(Some(output))
}

fn push_field(output: &mut Vec<u8>, number: u32, wire_type: u8, value: &[u8]) {
    push_varint(output, (u64::from(number) << 3) | u64::from(wire_type));
    if wire_type == WIRE_LENGTH_DELIMITED {
        push_varint(output, value.len() as u64);
    }
    output.extend_from_slice(value);
}

/// Append one whole field for a value-carrying plain write (tests build
/// payloads with it).
#[cfg(test)]
pub(super) fn encode_field(output: &mut Vec<u8>, write: Write<'_>) {
    let mut budget = Budget::new(Limits::DEFAULT);
    if let Ok(Resolved::Set(value)) = resolve(write, None, &mut budget, Limits::DEFAULT) {
        push_field(output, write.field(), write.wire_type(), &value);
    }
}

/// Apply one write to an extension payload; `None` when the bytes are
/// unchanged.
fn apply_write(
    extension: &[u8],
    write: Write<'_>,
    limits: Limits,
) -> Result<Option<Vec<u8>>, Error> {
    let mut budget = Budget::new(limits);
    let existing = singular(extension, write.field(), &mut budget)?;
    if let Some(field) = &existing {
        require_wire_type(field, write.wire_type())?;
    }
    let present = existing.map(|field| field.payload(extension));
    let resolved = resolve(write, present, &mut budget, limits)?;
    match (resolved, existing) {
        (Resolved::Keep, _) | (Resolved::Clear | Resolved::Components(_), None) => Ok(None),
        (Resolved::Clear, Some(field)) => remove_field(extension, &field, limits).map(Some),
        (Resolved::Set(value), None) => {
            let mut output = allocate(extension.len() + value.len() + 15, limits)?;
            output.extend_from_slice(extension);
            push_field(&mut output, write.field(), write.wire_type(), &value);
            check_bytes(output.len(), limits)?;
            Ok(Some(output))
        },
        (Resolved::Set(value), Some(field)) => {
            if write.wire_type() == WIRE_LENGTH_DELIMITED {
                if field.payload(extension) == value.as_slice() {
                    return Ok(None);
                }
                replace_payload(extension, &field, &value, limits).map(Some)
            } else {
                replace_scalar(extension, &field, &value, limits)
            }
        },
        (Resolved::Components(components), Some(field)) => {
            let mut vector = Cow::Borrowed(field.payload(extension));
            for (component, value) in (field::vector::X..).zip(components) {
                if let Some(value) = value
                    && let Some(next) = apply_component(&vector, component, value, limits)?
                {
                    vector = Cow::Owned(next);
                }
            }
            if *vector == *field.payload(extension) {
                return Ok(None);
            }
            replace_payload(extension, &field, &vector, limits).map(Some)
        },
    }
}

/// Set one fixed32 component of a vector payload.
fn apply_component(
    vector: &[u8],
    component: u32,
    value: f32,
    limits: Limits,
) -> Result<Option<Vec<u8>>, Error> {
    let mut budget = Budget::new(limits);
    let bytes = value.to_le_bytes();
    match singular(vector, component, &mut budget)? {
        Some(field) => {
            require_wire_type(&field, WIRE_FIXED32)?;
            replace_scalar(vector, &field, &bytes, limits)
        },
        None => {
            let mut output = allocate(vector.len() + 5, limits)?;
            output.extend_from_slice(vector);
            push_field(&mut output, component, WIRE_FIXED32, &bytes);
            Ok(Some(output))
        },
    }
}

pub(crate) fn replace_scalar(
    data: &[u8],
    field: &Field,
    value: &[u8],
    limits: Limits,
) -> Result<Option<Vec<u8>>, Error> {
    if &data[field.key_end..field.end] == value {
        return Ok(None);
    }
    let capacity = data.len() - (field.end - field.key_end) + value.len();
    let mut output = allocate(capacity, limits)?;
    output.extend_from_slice(&data[..field.key_end]);
    output.extend_from_slice(value);
    output.extend_from_slice(&data[field.end..]);
    Ok(Some(output))
}

/// Replace a length-delimited field's payload, keeping its key bytes and,
/// when the length is unchanged, its length prefix.
pub(crate) fn replace_payload(
    data: &[u8],
    field: &Field,
    payload: &[u8],
    limits: Limits,
) -> Result<Vec<u8>, Error> {
    let old_length = field.end - field.payload_start;
    let keep_prefix = old_length == payload.len();
    let prefix_length = if keep_prefix {
        field.payload_start - field.key_end
    } else {
        varint_len(payload.len() as u64)
    };
    let capacity = data.len() - (field.end - field.key_end) + prefix_length + payload.len();
    let mut output = allocate(capacity, limits)?;
    output.extend_from_slice(&data[..field.key_end]);
    if keep_prefix {
        output.extend_from_slice(&data[field.key_end..field.payload_start]);
    } else {
        push_varint(&mut output, payload.len() as u64);
    }
    output.extend_from_slice(payload);
    output.extend_from_slice(&data[field.end..]);
    Ok(output)
}

pub(crate) fn remove_field(data: &[u8], field: &Field, limits: Limits) -> Result<Vec<u8>, Error> {
    let mut output = allocate(data.len() - (field.end - field.start), limits)?;
    output.extend_from_slice(&data[..field.start]);
    output.extend_from_slice(&data[field.end..]);
    Ok(output)
}
