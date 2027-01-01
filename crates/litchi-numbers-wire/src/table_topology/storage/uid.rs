//! Read the three ordered columns of an axis identity map in one pass.

use litchi_iwa_common::wire::{RawWireFields, RawWireLimits};

use super::{Error, Result, UidAxis, decode_uuid, reserve, varint};

// The native map stores all UUIDs, then the two inverse permutations.
// Each list has one field per axis member. Scan the lists independently
// so a large table needs no per-field index of the entire message.
pub(super) fn read(rest: &mut &[u8], first: u32, length: u32) -> Result<UidAxis> {
    let mut axis = UidAxis {
        sorted: Vec::new(),
        index_for_uid: Vec::new(),
        uid_for_index: Vec::new(),
    };
    for number in first..first + 3 {
        let mut fields = RawWireFields::new(rest, RawWireLimits::default());
        let mut end = 0;
        for _ in 0..length {
            let field = fields
                .next()
                .map_err(|e| match e {
                    litchi_iwa_common::Error::LimitExceeded {
                        observed, limit, ..
                    } => Error::IdentityLimit {
                        observed,
                        maximum: limit,
                    },
                    _ => Error::from_wire(&e),
                })?
                .ok_or(Error::Unsupported)?;
            if field.number() != number {
                return Err(Error::Unsupported);
            }
            end = field.end();
            if number == first && field.wire_type() == 2 {
                reserve(&mut axis.sorted, 1)?;
                axis.sorted.push(decode_uuid(field.payload())?);
            } else if number != first && field.wire_type() == 0 {
                let indices = if number == first + 1 {
                    &mut axis.index_for_uid
                } else {
                    &mut axis.uid_for_index
                };
                reserve(indices, 1)?;
                indices.push(varint(field.payload())?);
            } else {
                return Err(Error::Unsupported);
            }
        }
        *rest = &rest[end..];
    }
    Ok(axis)
}
