use crate::{Error, LimitKind, Limits, Record, RecordKind, Result};
use std::collections::HashMap;

use super::model::{Anchor, Array, Id, Prop, Value};
use super::package::Props;
use super::{IS_BLIP, IS_COMPLEX, LINEAR_PROPERTIES, PROPERTY_ID_MASK};

#[derive(Debug, Clone, Copy)]
struct Descriptor {
    id: Id,
    raw_id: u16,
    blip: bool,
    complex: bool,
    raw_value: i32,
}

impl<'data> Props<'data> {
    /// Parses an Opt-family record while borrowing all complex values.
    ///
    /// Identical simple properties may repeat. Conflicting and complex duplicates are errors.
    /// All descriptors and complex extents are checked, including duplicates.
    /// Ignored identifiers are available through [`Self::duplicate_ids`].
    ///
    /// # Errors
    ///
    /// Returns an error for invalid record framing, malformed complex values,
    /// unclaimed bytes, or exceeded resource limits.
    pub fn parse(opt: &Record<'data>, limits: Limits) -> Result<Self> {
        Self::decode(opt, limits, false)
    }

    /// Read the first value for each identifier and expose every repetition
    /// through [`Self::duplicate_ids`] for the host's tolerance report.
    /// All complex extents are validated, including ignored repetitions.
    ///
    /// # Errors
    ///
    /// Returns the framing, array and resource errors of [`Self::parse`].
    pub fn parse_with_duplicate_ids(opt: &Record<'data>, limits: Limits) -> Result<Self> {
        Self::decode(opt, limits, true)
    }

    fn decode(opt: &Record<'data>, limits: Limits, keep_first: bool) -> Result<Self> {
        if opt.len() > limits.max_record_bytes {
            return Err(Error::LimitExceeded {
                limit: LimitKind::RecordBytes,
                observed: u64::from(opt.len()),
                maximum: limits.max_record_bytes,
            });
        }
        if !matches!(
            opt.kind(),
            RecordKind::Opt | RecordKind::SecondaryOpt | RecordKind::TertiaryOpt
        ) {
            return Err(Error::MalformedProperties {
                reason: "record is not an Opt-family property table",
            });
        }
        if opt.version() != 3 {
            return Err(Error::MalformedProperties {
                reason: "Opt-family property table must have recVer 3",
            });
        }

        let count = usize::from(opt.instance());
        if u64::try_from(count).unwrap_or(u64::MAX) > u64::from(limits.max_records) {
            return Err(Error::LimitExceeded {
                limit: LimitKind::Records,
                observed: u64::try_from(count).unwrap_or(u64::MAX),
                maximum: limits.max_records,
            });
        }
        let data = opt.data();
        let header_size = count.checked_mul(6).ok_or(Error::ArithmeticOverflow {
            context: "property-header table length",
        })?;
        if header_size > data.len() {
            return Err(Error::MalformedProperties {
                reason: "property-header table exceeds recLen",
            });
        }

        let mut properties: Vec<Prop<'data>> = Vec::with_capacity(count);
        let mut duplicates = Vec::new();
        let mut complex_offset = header_size;
        let linear = count <= LINEAR_PROPERTIES;
        let mut by_id = HashMap::with_capacity(if linear { 0 } else { count });
        for index in 0..count {
            let offset = index.checked_mul(6).ok_or(Error::ArithmeticOverflow {
                context: "property-header offset",
            })?;
            let end = offset.checked_add(6).ok_or(Error::ArithmeticOverflow {
                context: "property-header extent",
            })?;
            let header = data.get(offset..end).ok_or(Error::MalformedProperties {
                reason: "truncated property header",
            })?;
            let raw_opid = u16::from_le_bytes([header[0], header[1]]);
            let raw_id = raw_opid & PROPERTY_ID_MASK;
            let id = Id::from(raw_id);
            let descriptor = Descriptor {
                id,
                raw_id,
                blip: raw_opid & IS_BLIP != 0,
                complex: raw_opid & IS_COMPLEX != 0,
                raw_value: i32::from_le_bytes([header[2], header[3], header[4], header[5]]),
            };
            let value = if descriptor.complex {
                let mut complex_len = usize::try_from(descriptor.raw_value).map_err(|_err| {
                    Error::MalformedProperties {
                        reason: "negative complex-property length",
                    }
                })?;
                if descriptor.id.is_array()
                    && let Some(extent) = header_excluded_array_extent(
                        data.get(complex_offset..).unwrap_or_default(),
                        complex_len,
                    )
                {
                    complex_len = extent;
                }
                let complex_end =
                    complex_offset
                        .checked_add(complex_len)
                        .ok_or(Error::ArithmeticOverflow {
                            context: "complex-property extent",
                        })?;
                let complex =
                    data.get(complex_offset..complex_end)
                        .ok_or(Error::MalformedProperties {
                            reason: "complex property exceeds recLen",
                        })?;
                complex_offset = complex_end;

                if descriptor.id.is_array() {
                    Value::Array(Array::new(complex)?)
                } else {
                    Value::Complex(complex)
                }
            } else {
                Value::Simple(descriptor.raw_value)
            };
            let previous = if linear {
                properties.iter().position(|earlier| earlier.id == id)
            } else {
                match by_id.entry(id) {
                    std::collections::hash_map::Entry::Occupied(entry) => Some(*entry.get()),
                    std::collections::hash_map::Entry::Vacant(entry) => {
                        entry.insert(properties.len());
                        None
                    },
                }
            };
            if let Some(index) = previous {
                let first = &properties[index];
                if !keep_first
                    && (first.is_complex()
                        || descriptor.complex
                        || first.raw_opid() != raw_opid
                        || first.raw_value() != descriptor.raw_value)
                {
                    return Err(Error::MalformedProperties {
                        reason: "duplicate property identifier",
                    });
                }
                duplicates.push(raw_id);
                continue;
            }
            properties.push(Prop {
                id: descriptor.id,
                raw_id: descriptor.raw_id,
                blip: descriptor.blip,
                complex: descriptor.complex,
                raw_value: descriptor.raw_value,
                value,
            });
        }

        if complex_offset != data.len() {
            return Err(Error::MalformedProperties {
                reason: "unclaimed bytes follow the property table",
            });
        }
        Ok(Self {
            properties,
            by_id,
            duplicates,
        })
    }
}

/// The extent of an array property whose `op` counts only its elements.
///
/// [MS-ODRAW] 2.2.9 counts the six-byte `IMsoArray` header in a complex
/// property's `op`, but PowerPoint writes some arrays (for example
/// `pVertices` with the 0xFFF0 element size) with `op` equal to the element
/// bytes alone, the header following it unaccounted for. When `op` is
/// exactly the elements the header at `rest` declares and the header and
/// elements fit in `rest`, the array's extent is `op + 6`; otherwise `None`
/// (the declared `op` stands).
fn header_excluded_array_extent(rest: &[u8], op: usize) -> Option<usize> {
    let header = rest.get(..6)?;
    let count = usize::from(u16::from_le_bytes([header[0], header[1]]));
    let size = match u16::from_le_bytes([header[4], header[5]]) {
        0xFFF0 => 4,
        size => usize::from(size),
    };
    let elements = count.checked_mul(size)?;
    let extent = elements.checked_add(6)?;
    (elements > 0 && op == elements && extent <= rest.len()).then_some(extent)
}

impl Anchor {
    #[must_use]
    pub fn from_child_anchor(anchor: &Record<'_>) -> Option<Self> {
        if anchor.kind() != RecordKind::ChildAnchor || anchor.data().len() != 16 {
            return None;
        }

        let left = i32::from_le_bytes([
            anchor.data()[0],
            anchor.data()[1],
            anchor.data()[2],
            anchor.data()[3],
        ]);
        let top = i32::from_le_bytes([
            anchor.data()[4],
            anchor.data()[5],
            anchor.data()[6],
            anchor.data()[7],
        ]);
        let right = i32::from_le_bytes([
            anchor.data()[8],
            anchor.data()[9],
            anchor.data()[10],
            anchor.data()[11],
        ]);
        let bottom = i32::from_le_bytes([
            anchor.data()[12],
            anchor.data()[13],
            anchor.data()[14],
            anchor.data()[15],
        ]);

        Some(Self::new(left, top, right, bottom))
    }
}
