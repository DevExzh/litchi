//! How much of a native cell patch one staged change fills.
//!
//! A native XLS patch stores its operations as JSON of bounded size. A run
//! closes before it reaches that bound, so long texts continue in a new run
//! instead of failing the batch.

use super::NativeValue;

/// The payload bound of one native cell patch.
pub(super) const MAX_RUN_BYTES: usize = 4 * 1024 * 1024;

/// The names, target, fingerprints and scalar states of one change, for both
/// directions of the patch.
const CHANGE_BYTES: usize = 1024;

/// How often a patch repeats each text: the state before and after a change,
/// or the shared string it adds, in the forward and the inverse operation.
const TEXT_COPIES: usize = 4;

/// An upper estimate for a change from `before` to `after`.
pub(super) fn change(after: Option<&NativeValue>, before: Option<&NativeValue>) -> usize {
    [after, before]
        .into_iter()
        .flatten()
        .map(text_bytes)
        .fold(0_usize, usize::saturating_add)
        .saturating_mul(TEXT_COPIES)
        .saturating_add(CHANGE_BYTES)
}

/// The length of a text inside a JSON string.
fn text_bytes(value: &NativeValue) -> usize {
    let NativeValue::Text(text) = value else {
        return 0;
    };
    text.bytes()
        .map(|byte| match byte {
            b'"' | b'\\' | b'\n' | b'\r' | b'\t' | 0x08 | 0x0c => 2,
            0..=0x1f => 6,
            _ => 1,
        })
        .fold(0_usize, usize::saturating_add)
}
