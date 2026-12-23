use super::{
    EXTENSION_FIELD, Error, LimitKind, Limits, MAX_FIELD_NUMBER, Report, WIRE_FIXED32,
    WIRE_FIXED64, WIRE_LENGTH_DELIMITED, WIRE_VARINT,
};

/// One wire field located in a payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Field {
    pub(crate) number: u32,
    pub(crate) wire_type: u8,
    pub(crate) start: usize,
    pub(crate) key_end: usize,
    pub(crate) payload_start: usize,
    pub(crate) end: usize,
    /// The decoded varint, for wire type 0.
    pub(crate) varint: u64,
}

impl Field {
    pub(crate) fn payload<'a>(&self, data: &'a [u8]) -> &'a [u8] {
        &data[self.payload_start..self.end]
    }
}

/// Field visits charged against [`Limits::max_fields`].
pub(crate) struct Budget {
    fields: usize,
    maximum: usize,
    scanned_bytes: usize,
    allocations: usize,
}

impl Budget {
    pub(crate) const fn new(limits: Limits) -> Self {
        Self {
            fields: 0,
            maximum: limits.max_fields,
            scanned_bytes: 0,
            allocations: 0,
        }
    }

    pub(crate) fn allocation(&mut self) {
        self.allocations = self.allocations.saturating_add(1);
    }

    pub(crate) const fn report(&self) -> Report {
        Report {
            input_bytes: self.scanned_bytes,
            fields: self.fields,
            work_bytes: self.scanned_bytes,
            allocations: self.allocations,
        }
    }

    pub(crate) const fn combine(self, other: Self) -> Report {
        Report {
            input_bytes: self.scanned_bytes.saturating_add(other.scanned_bytes),
            fields: self.fields.saturating_add(other.fields),
            work_bytes: self.scanned_bytes.saturating_add(other.scanned_bytes),
            allocations: self.allocations.saturating_add(other.allocations),
        }
    }

    fn charge(&mut self) -> Result<(), Error> {
        self.fields += 1;
        if self.fields > self.maximum {
            return Err(Error::Limit {
                kind: LimitKind::Fields,
                observed: self.fields,
                maximum: self.maximum,
            });
        }
        Ok(())
    }
}

pub(crate) fn read_varint(data: &[u8], offset: &mut usize) -> Result<u64, Error> {
    let mut value = 0_u64;
    for shift in (0..64).step_by(7) {
        let Some(&byte) = data.get(*offset) else {
            return Err(Error::Malformed {
                reason: "truncated varint",
            });
        };
        *offset += 1;
        if shift == 63 && byte > 1 {
            return Err(Error::Malformed {
                reason: "varint overflows 64 bits",
            });
        }
        value |= u64::from(byte & 0x7f) << shift;
        if byte & 0x80 == 0 {
            return Ok(value);
        }
    }
    Err(Error::Malformed {
        reason: "varint longer than ten bytes",
    })
}

pub(crate) const fn varint_len(mut value: u64) -> usize {
    let mut length = 1;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(crate) fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

/// Visit every top-level field of `data` once, validating its framing.
pub(crate) fn visit_fields(
    data: &[u8],
    budget: &mut Budget,
    mut visit: impl FnMut(Field) -> Result<(), Error>,
) -> Result<(), Error> {
    budget.scanned_bytes = budget.scanned_bytes.saturating_add(data.len());
    let mut offset = 0;
    while offset < data.len() {
        budget.charge()?;
        let start = offset;
        let key = read_varint(data, &mut offset)?;
        let number = key >> 3;
        if number == 0 || number > MAX_FIELD_NUMBER {
            return Err(Error::Malformed {
                reason: "invalid field number",
            });
        }
        let wire_type = (key & 7) as u8;
        let key_end = offset;
        let mut varint = 0;
        let (payload_start, end) = match wire_type {
            WIRE_VARINT => {
                varint = read_varint(data, &mut offset)?;
                (key_end, offset)
            },
            WIRE_FIXED64 => (key_end, key_end.checked_add(8).unwrap_or(usize::MAX)),
            WIRE_LENGTH_DELIMITED => {
                let length = read_varint(data, &mut offset)?;
                let length = usize::try_from(length).map_err(|_| Error::Malformed {
                    reason: "length exceeds the address space",
                })?;
                (offset, offset.checked_add(length).unwrap_or(usize::MAX))
            },
            WIRE_FIXED32 => (key_end, key_end.checked_add(4).unwrap_or(usize::MAX)),
            _ => {
                return Err(Error::Malformed {
                    reason: "unsupported wire type",
                });
            },
        };
        if end > data.len() {
            return Err(Error::Malformed {
                reason: "field extends past the payload",
            });
        }
        offset = end;
        visit(Field {
            number: number as u32,
            wire_type,
            start,
            key_end,
            payload_start,
            end,
            varint,
        })?;
    }
    Ok(())
}

/// The unique occurrence of `number` in `data`, if any.
pub(crate) fn singular(
    data: &[u8],
    number: u32,
    budget: &mut Budget,
) -> Result<Option<Field>, Error> {
    let mut found = None;
    visit_fields(data, budget, |field| {
        if field.number == number && found.replace(field).is_some() {
            return Err(Error::DuplicateField { field: number });
        }
        Ok(())
    })?;
    Ok(found)
}

pub(crate) const fn require_wire_type(field: &Field, expected: u8) -> Result<(), Error> {
    if field.wire_type != expected {
        return Err(Error::WireType {
            field: field.number,
            expected,
            found: field.wire_type,
        });
    }
    Ok(())
}

pub(crate) fn check_bytes(observed: usize, limits: Limits) -> Result<(), Error> {
    if observed > limits.max_bytes {
        return Err(Error::Limit {
            kind: LimitKind::Bytes,
            observed,
            maximum: limits.max_bytes,
        });
    }
    Ok(())
}

pub(crate) fn allocate(capacity: usize, limits: Limits) -> Result<Vec<u8>, Error> {
    check_bytes(capacity, limits)?;
    let mut output = Vec::new();
    output
        .try_reserve_exact(capacity)
        .map_err(|_| Error::Allocation { bytes: capacity })?;
    Ok(output)
}

/// Locate the generated extension of an outer style payload, requiring it to
/// be unique, length-delimited and canonically framed.
pub(super) fn locate_extension(source: &[u8], budget: &mut Budget) -> Result<Option<Field>, Error> {
    let Some(field) = singular(source, EXTENSION_FIELD, budget)? else {
        return Ok(None);
    };
    require_wire_type(&field, WIRE_LENGTH_DELIMITED)?;
    let length = (field.end - field.payload_start) as u64;
    let canonical_key = varint_len((u64::from(EXTENSION_FIELD) << 3) | 2);
    if field.key_end - field.start != canonical_key
        || field.payload_start - field.key_end != varint_len(length)
    {
        return Err(Error::Malformed {
            reason: "the generated extension is not canonically framed",
        });
    }
    Ok(Some(field))
}
