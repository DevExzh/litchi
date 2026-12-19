//! Direct construction for single-message headers in iWork files.
//!
//! The wire preflight runs first, including all nesting, field, reference
//! and memory charges. Only the exact canonical spelling qualifies here.
//! Anything else needs the general codec and source-preservation check.

use super::{ArchiveInfo, MessageInfo, decode_varint, u64_varint_length};
use crate::{Error, Limits, Result};

fn number(data: &[u8]) -> Option<(u64, &[u8])> {
    let (value, bytes) = decode_varint(data).ok()?;
    (bytes == u64_varint_length(value)).then(|| (value, &data[bytes..]))
}

struct Single<'a> {
    id: u64,
    kind: u32,
    versions: [u32; 3],
    length: u32,
    references: &'a [u8],
}

fn recognize(data: &[u8]) -> Option<Single<'_>> {
    // ArchiveInfo.identifier, followed by exactly one message_infos entry.
    let (id, remaining) = number(data.strip_prefix(&[0x08])?)?;
    let [0x12, size @ 0..=127, message @ ..] = remaining else {
        return None;
    };
    if message.len() != usize::from(*size) {
        return None;
    }
    // MessageInfo.type, three packed one-byte version values and length.
    let (kind, remaining) = number(message.strip_prefix(&[0x08])?)?;
    let [0x12, 3, a, b, c, 0x18, rest @ ..] = remaining else {
        return None;
    };
    if a | b | c >= 128 {
        return None;
    }
    let (length, tail) = number(rest)?;
    let references = match tail {
        [] => &[][..],
        [0x2a, len @ 1..=127, packed @ ..] if packed.len() == usize::from(*len) => packed,
        _ => return None,
    };
    Some(Single {
        id,
        kind: u32::try_from(kind).ok()?,
        versions: [*a, *b, *c].map(u32::from),
        length: u32::try_from(length).ok()?,
        references,
    })
}

pub(super) fn decode(data: &[u8], limits: Limits) -> Result<Option<ArchiveInfo>> {
    // Keep the general decoder's diagnostics under tightened header limits.
    if limits.max_header_fields() < Limits::MAX_HEADER_FIELDS
        || limits.max_header_bytes() < Limits::MAX_HEADER_BYTES
        || limits.max_metadata_items() < Limits::MAX_METADATA_ITEMS
        || limits.max_header_nesting() < Limits::DEFAULT_HEADER_NESTING
        || limits.max_header_memory_bytes() < Limits::DEFAULT_HEADER_MEMORY_BYTES
    {
        return Ok(None);
    }
    let Some(single) = recognize(data) else {
        return Ok(None);
    };
    if single.length as usize > limits.max_message_bytes() {
        return Ok(None);
    }
    let mut message = MessageInfo::conventional(single.kind, single.length);
    message.versions = smallvec::SmallVec::from_buf(single.versions);
    let mut refs = single.references;
    if !refs.is_empty() {
        let count = refs.iter().filter(|&&byte| byte < 128).count();
        message
            .object_references
            .try_reserve_exact(count)
            .map_err(|_| Error::allocation("IWA message references", count))?;
        while !refs.is_empty() {
            let Some((value, rest)) = number(refs) else {
                return Ok(None);
            };
            message.object_references.push(value);
            refs = rest;
        }
    }
    let mut message_infos = Vec::new();
    message_infos
        .try_reserve_exact(1)
        .map_err(|_| Error::allocation("IWA neutral message metadata", 1))?;
    message_infos.push(message);
    let info = ArchiveInfo {
        identifier: Some(single.id),
        message_infos,
        should_merge: None,
    };
    info.validate(limits)?;
    Ok(Some(info))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::archive::encode_archive_info;

    #[test]
    fn compact_headers_match_the_general_codec() -> Result<()> {
        let limits = Limits::default();
        for id in [1, 127, 128, 1 << 42, u64::MAX] {
            for length in [0, 127, 128, 1 << 16] {
                for refs in [vec![], vec![1], vec![127, 128, 1 << 31, u64::MAX]] {
                    let mut message = MessageInfo::conventional(6001, length);
                    message.versions = smallvec::SmallVec::from_buf([10, 1, 0]);
                    message.object_references = refs;
                    let info = ArchiveInfo::new(id, vec![message], limits)?;
                    let bytes = encode_archive_info(&info, limits)?;
                    let decoded = ArchiveInfo::decode(&bytes, limits)?;
                    assert_eq!(decode(&bytes, limits)?, Some(decoded));
                    for end in 0..bytes.len() {
                        assert!(decode(&bytes[..end], limits)?.is_none());
                    }
                }
            }
        }
        Ok(())
    }

    #[test]
    fn alternate_wire_spellings_must_keep_their_source_headers() -> Result<()> {
        for bytes in [
            // Overlong identifier, type, packed version, length or reference.
            &[8, 129, 0, 18, 9, 8, 1, 18, 3, 1, 0, 5, 24, 0][..],
            &[8, 1, 18, 10, 8, 129, 0, 18, 3, 1, 0, 5, 24, 0],
            &[8, 1, 18, 9, 8, 1, 18, 3, 129, 0, 5, 24, 0],
            &[8, 1, 18, 10, 8, 1, 18, 3, 1, 0, 5, 24, 128, 0],
            &[8, 1, 18, 13, 8, 1, 18, 3, 1, 0, 5, 24, 0, 42, 2, 129, 0],
            // Empty packed references or an extra unknown field.
            &[8, 1, 18, 11, 8, 1, 18, 3, 1, 0, 5, 24, 0, 42, 0],
            &[8, 1, 18, 9, 8, 1, 18, 3, 1, 0, 5, 24, 0, 32, 1],
        ] {
            assert!(decode(bytes, Limits::default())?.is_none());
        }
        Ok(())
    }

    #[test]
    fn tight_limits_still_use_the_full_header_decoder() -> Result<()> {
        let data = &[8, 1, 18, 9, 8, 1, 18, 3, 1, 0, 5, 24, 3];
        let default = Limits::default();
        assert!(decode(data, default)?.is_some());
        for limits in [
            default.with_metadata_items(2)?,
            default.with_header_fields(3)?,
            default.with_header_memory_bytes(1)?,
            default.with_message_bytes(1)?,
        ] {
            assert!(decode(data, limits)?.is_none());
            let mut framed = vec![data.len() as u8];
            framed.extend_from_slice(data);
            framed.extend_from_slice(b"abc");
            assert!(crate::Archive::parse(&framed, limits).is_err());
            assert!(crate::Archive::parse_objects_with_identifier(&framed, 2, limits).is_err());
        }
        Ok(())
    }
}
