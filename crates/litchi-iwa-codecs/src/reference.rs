#![expect(
    clippy::duplicate_mod,
    reason = "Sheet and title references use their own decode errors."
)]

use super::DecodeError;

const MIN_SIGN_EXTENDED_I32: u64 = 0xffff_ffff_8000_0000;

pub(super) fn canonical_int32(value: u64) -> Result<i32, DecodeError> {
    if let Ok(positive) = i32::try_from(value) {
        return Ok(positive);
    }
    if value < MIN_SIGN_EXTENDED_I32 {
        return Err(DecodeError::invalid());
    }
    i32::try_from(i64::from_ne_bytes(value.to_ne_bytes()))
        .map_err(|_conversion| DecodeError::invalid())
}
