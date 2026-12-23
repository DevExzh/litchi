#![expect(
    clippy::duplicate_mod,
    reason = "Movie geometry and media properties use distinct decode error types."
)]

use super::DecodeError;

pub(super) fn read_varint(
    source: &[u8],
    mut offset: usize,
    end: usize,
) -> Result<(u64, usize), DecodeError> {
    let mut value = 0u64;
    for index in 0..10 {
        if offset >= end {
            return Err(DecodeError::plain("truncated protobuf varint"));
        }
        let byte = source[offset];
        offset += 1;
        if index == 9 && byte > 1 {
            return Err(DecodeError::plain("protobuf varint overflow"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            return Ok((value, offset));
        }
    }
    Err(DecodeError::plain("protobuf varint too long"))
}

pub(super) fn varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        ((64 - value.leading_zeros()).div_ceil(7)) as usize
    }
}
