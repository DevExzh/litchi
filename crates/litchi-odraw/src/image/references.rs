//! Count the simple fBid properties that actually name picture store slots.

use crate::{Children, Error, Limits, RecordKind, Result};

/// Add the picture references in an OfficeArt record sequence to `counts`.
/// A host can pass successive drawings sharing a store. Index zero is
/// unused. IDs beyond the supplied slots do not refer to a stored picture.
///
/// # Errors
///
/// Returns an error for malformed framing, a truncated property table or
/// a traversal limit. Discard partial counts in that case.
pub fn count_references(bytes: &[u8], counts: &mut [u32]) -> Result<()> {
    count(bytes, counts, &mut Limits::default())
}

fn count(bytes: &[u8], counts: &mut [u32], limits: &mut Limits) -> Result<()> {
    for record in Children::new(bytes, *limits) {
        let record = record?;
        limits.max_records = limits
            .max_records
            .checked_sub(1)
            .ok_or(Error::MalformedImage {
                reason: "too many drawing records to count picture references",
            })?;
        match record.kind() {
            RecordKind::Opt | RecordKind::SecondaryOpt | RecordKind::TertiaryOpt => {
                let n = usize::from(record.instance());
                let fields = record.data().get(..6 * n).ok_or(Error::MalformedImage {
                    reason: "picture reference table is truncated",
                })?;
                for &[_, flags, a, b, c, d] in fields.as_chunks::<6>().0 {
                    let id = u32::from_le_bytes([a, b, c, d]) as usize;
                    if flags & 0xc0 == 0x40
                        && id != 0
                        && let Some(slot) = counts.get_mut(id)
                    {
                        *slot = slot.saturating_add(1);
                    }
                }
            },
            RecordKind::BStoreContainer => {},
            _ if record.is_container() => {
                limits.max_depth =
                    limits
                        .max_depth
                        .checked_sub(1)
                        .ok_or(Error::MalformedImage {
                            reason: "drawing nesting is too deep to count picture references",
                        })?;
                count(record.data(), counts, limits)?;
                limits.max_depth += 1;
            },
            _ => {},
        }
    }
    Ok(())
}
