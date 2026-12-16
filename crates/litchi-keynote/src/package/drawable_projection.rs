//! Read-only Keynote drawable references and ownership.

use litchi_iwa_common::{
    WireLimits, decode_varint_from_bytes,
    wire::{RawWireFields, RawWireLimits},
};

// A local TSP.Reference may retain an old type tag, an explicit false
// external flag and opaque extensions. Editors have a narrower wire profile.
pub(super) fn local_reference(source: &[u8], limits: WireLimits) -> litchi_iwa_common::Result<u64> {
    let invalid =
        || litchi_iwa_common::Error::InvalidFormat("invalid Keynote local reference".into());
    let raw = RawWireLimits::new(
        limits.max_input_bytes(),
        limits.max_fields(),
        limits.max_nesting(),
        limits.max_rewrite_work().min(RawWireLimits::MAX_WORK),
    )?;
    let mut fields = RawWireFields::new(source, raw);
    let mut id = None;
    let mut kind = None;
    let mut external = None;
    while let Some(field) = fields.next()? {
        if !matches!(field.number(), 1..=3) {
            continue;
        }
        if field.wire_type() != 0 || !field.key_is_canonical() || !field.value_is_canonical() {
            return Err(invalid());
        }
        let (value, _) = decode_varint_from_bytes(field.payload()).map_err(|_| invalid())?;
        match field.number() {
            1 if id.is_none() && value != 0 => id = Some(value),
            2 if kind.is_none()
                && (value <= i32::MAX as u64 || value >= i32::MIN as i64 as u64) =>
            {
                kind = Some(value)
            },
            3 if external.is_none() && value == 0 => external = Some(false),
            _ => return Err(invalid()),
        }
    }
    id.ok_or_else(invalid)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn local_edges_accept_extensions_and_reject_external_or_ambiguous_routes() {
        for extra in [
            &[0x10, 5, 0x18, 0][..],
            &[0x20, 1, 0x2b, 0x08, 9, 0x2c],
            &[
                0x10, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 1,
            ],
        ] {
            let bytes = [&[8, 7], extra].concat();
            assert_eq!(local_reference(&bytes, WireLimits::DEFAULT).unwrap(), 7);
        }
        for invalid in [
            &[8, 0][..],
            &[8, 7, 8, 7],
            &[8, 7, 24, 1],
            &[8, 7, 24, 0, 24, 0],
            &[8, 7, 16, 1, 16, 1],
            &[8, 7, 16, 0x80],
            &[8, 7, 0x2b, 8, 9],
        ] {
            assert!(local_reference(invalid, WireLimits::DEFAULT).is_err());
        }
    }
}
