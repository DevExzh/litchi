//! Admission for the optional table text in Pages and Keynote.
//! Inspect only model and root envelopes, before resolving any segments.
//! Focused reads, editing and Numbers do not use this policy.

use litchi_iwa_common::{
    Error, Result, WireLimits, decode_varint_from_bytes,
    wire::{RawWireFields, RawWireLimits, visit_wire_fields},
};
use std::collections::HashMap;

use super::{Message, SidecarKind, table_data_list};

const MAX_SEGMENTS: usize = 8;

fn allocation(amount: usize) -> Error {
    Error::Allocation {
        resource: "inline table list references",
        amount,
    }
}

// The full decoder remains authoritative for malformed or missing edges.
fn identifier(bytes: &[u8]) -> Result<Option<u64>> {
    if let Some(payload) = bytes.strip_prefix(&[8]) {
        return varint(payload).map(Some);
    }
    let mut fields = RawWireFields::new(bytes, RawWireLimits::default());
    while let Some(field) = fields.next()? {
        if field.number() == 1 && field.wire_type() == 0 {
            return varint(field.payload()).map(Some);
        }
    }
    Ok(None)
}

fn varint(bytes: &[u8]) -> Result<u64> {
    decode_varint_from_bytes(bytes)
        .map(|(value, _)| value)
        .map_err(|_| Error::InvalidFormat("invalid table reference".into()))
}

const ROLES: [SidecarKind; 5] = [
    SidecarKind::Strings,
    SidecarKind::Formulas,
    SidecarKind::FormulaErrors,
    SidecarKind::RichTextPayloads,
    SidecarKind::Comments,
];

fn list_ids(model: &[u8]) -> Result<[Option<u64>; 5]> {
    let mut ids = [None; 5];
    // Only the singular base data store matters. Models can carry
    // extension groups and large unrelated fields after it.
    let mut fields = RawWireFields::new(model, RawWireLimits::default());
    while let Some(field) = fields.next()? {
        if field.number() != 4 || field.wire_type() != 2 {
            continue;
        }
        let store = field.payload();
        visit_wire_fields(store, WireLimits::DEFAULT, |edge| {
            let i = match edge.number() {
                4 => 0,
                6 => 1,
                12 => 2,
                17 => 3,
                19 => 4,
                _ => return Ok(()),
            };
            if edge.wire_type() == 2 {
                if ids[i].is_some() {
                    return Err(Error::InvalidFormat(
                        "duplicate table list reference".into(),
                    ));
                }
                ids[i] = identifier(edge.payload(store)?)?;
            }
            Ok(())
        })?;
        break;
    }
    Ok(ids)
}

// Only the type and segment references participate in admission. Protobuf
// permits arbitrary ordering, so skip inline values by their encoded lengths
// even when the producer placed a segment after them.
fn segments(mut bytes: &[u8], mut visit: impl FnMut(u64) -> bool) -> Result<()> {
    use litchi_iwa_common::LimitKind;
    if bytes.len() > WireLimits::MAX_INPUT_BYTES {
        return Err(Error::LimitExceeded {
            kind: LimitKind::InputBytes,
            observed: bytes.len(),
            limit: WireLimits::MAX_INPUT_BYTES,
        });
    }
    let mut remaining = WireLimits::MAX_FIELDS;
    // No offsets are stored for repeated messages. Jump over field 3
    // by length alone. Never construct field views for its entries.
    while let Some((&tag, rest)) = bytes.split_first() {
        if remaining == 0 {
            return Err(Error::LimitExceeded {
                kind: LimitKind::Fields,
                observed: WireLimits::MAX_FIELDS + 1,
                limit: WireLimits::MAX_FIELDS,
            });
        }
        match tag {
            0x08 | 0x10 => {
                let (_, width) = decode_varint_from_bytes(rest)
                    .map_err(|_| Error::InvalidFormat("invalid table list scalar".into()))?;
                bytes = &rest[width..];
            },
            0x1a | 0x22 => {
                let (size, width) = decode_varint_from_bytes(rest)
                    .map_err(|_| Error::InvalidFormat("invalid table list length".into()))?;
                let (payload, tail) = usize::try_from(size)
                    .ok()
                    .and_then(|n| rest[width..].split_at_checked(n))
                    .ok_or_else(|| Error::InvalidFormat("truncated table list field".into()))?;
                if tag == 0x22
                    && let Some(id) = identifier(payload)?
                    && !visit(id)
                {
                    break;
                }
                bytes = tail;
            },
            // Unknown fields and extended encodings use the general scanner.
            _ => {
                let limits = RawWireLimits::default().with_fields(remaining)?;
                let mut fields = RawWireFields::new(bytes, limits);
                while let Some(field) = fields.next()? {
                    if field.number() == 4
                        && field.wire_type() == 2
                        && let Some(id) = identifier(field.payload())?
                        && !visit(id)
                    {
                        break;
                    }
                }
                return Ok(());
            },
        }
        remaining -= 1;
    }
    Ok(())
}

/// Determine which tables may contribute text to a document projection.
/// Each table has at most eight private segment references. A repeated
/// segment excludes both tables, independently of traversal order.
pub fn eligible_tables<'a, E, R>(
    models: impl IntoIterator<Item = &'a [u8]>,
    mut resolve: impl FnMut(u64) -> std::result::Result<R, E>,
    map_error: impl Fn(Error) -> E,
) -> std::result::Result<Vec<bool>, E>
where
    R: IntoIterator<Item = Message<'a>>,
{
    let mut roots = HashMap::<(u64, SidecarKind), Option<usize>>::new();
    let mut owners = HashMap::<u64, usize>::new();
    let mut eligible = Vec::new();
    let mut wide = Vec::new();
    let models = models.into_iter();
    let size = models.size_hint().0;
    eligible
        .try_reserve_exact(size)
        .map_err(|_| map_error(allocation(size)))?;
    for model in models {
        let owner = eligible.len();
        eligible
            .try_reserve(1)
            .map_err(|_| map_error(allocation(1)))?;
        eligible.push(true);
        let mut count = 0;
        for (kind, id) in ROLES.into_iter().zip(list_ids(model).map_err(&map_error)?) {
            let Some(id) = id else { continue };
            if let Some(first) = roots.get(&(id, kind)) {
                if let Some(first) = first
                    && *first != owner
                {
                    eligible[*first] = false;
                    eligible[owner] = false;
                }
                continue;
            }
            let mut segmented = false;
            for message in resolve(id)? {
                if !matches!(
                    message.kind,
                    table_data_list::TABLE_DATA_LIST_MESSAGE_KIND
                        | table_data_list::NATIVE_TABLE_DATA_LIST_MESSAGE_KIND
                ) || identifier(message.data).map_err(&map_error)?
                    != Some(kind.list_type() as u64)
                {
                    continue;
                }
                // Only narrow lists need entries in the ownership map.
                let mut ids = [0; MAX_SEGMENTS];
                let start = count;
                segments(message.data, |id| {
                    if count < MAX_SEGMENTS {
                        ids[count] = id;
                    }
                    count += 1;
                    // Once the owner is excluded, the tail can only
                    // matter to a different, still eligible owner.
                    count <= MAX_SEGMENTS
                })
                .map_err(&map_error)?;
                if count == start {
                    continue;
                }
                segmented = true;
                if count > MAX_SEGMENTS {
                    eligible[owner] = false;
                    wide.try_reserve(1).map_err(|_| map_error(allocation(1)))?;
                    wide.push(message.data);
                } else {
                    owners
                        .try_reserve(count - start)
                        .map_err(|_| map_error(allocation(count - start)))?;
                    for &segment in &ids[start..count] {
                        let first = *owners.entry(segment).or_insert(owner);
                        if first != owner {
                            eligible[first] = false;
                            eligible[owner] = false;
                        }
                    }
                }
            }
            roots.try_reserve(1).map_err(|_| map_error(allocation(1)))?;
            roots.insert((id, kind), segmented.then_some(owner));
        }
    }
    // A narrow table may reference the tail of a wide one. Only revisit
    // wide envelopes if any segmented candidate remains.
    if !wide.is_empty() && owners.values().any(|&owner| eligible[owner]) {
        for bytes in wide {
            segments(bytes, |id| {
                if let Some(&first) = owners.get(&id) {
                    eligible[first] = false;
                }
                true
            })
            .map_err(&map_error)?;
        }
    }
    Ok(eligible)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn admission_stops_at_the_first_excess_segment() -> Result<()> {
        for width in [64, 256, 1024] {
            // Both ordinary and extended envelopes obey the same early stop.
            for header in [&[8, 1][..], &[8, 1, 0x28, 1][..]] {
                let mut root = header.to_vec();
                root.extend([0x22, 2, 8, 1].repeat(width));
                let mut count = 0;
                segments(&root, |_| {
                    count += 1;
                    count <= MAX_SEGMENTS
                })?;
                assert_eq!(count, MAX_SEGMENTS + 1);
            }
        }
        Ok(())
    }
}
