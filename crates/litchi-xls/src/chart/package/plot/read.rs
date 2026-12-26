//! Shared access to chart records and the text of extended streams.
use super::{Color, Range};

/// The payload of a record.
#[inline(never)]
pub(super) fn body<'a>(input: &'a [u8], r: &Range) -> &'a [u8] {
    input.get(r.body_start..r.end).unwrap_or_default()
}

/// The byte at an offset that the caller checked.
#[inline(never)]
pub(super) fn byte(input: &[u8], at: usize) -> u8 {
    input.get(at).copied().unwrap_or_default()
}

/// The text before and after the first occurrence of `mark`.
#[inline(never)]
pub(super) fn split<'a>(text: &'a str, mark: &str) -> Option<(&'a str, &'a str)> {
    text.split_once(mark)
}

/// Append a direct solid fill.
#[inline(never)]
pub(super) fn push_solid(text: &mut String, color: Color) {
    let color = u32::from_be_bytes([0, color.red(), color.green(), color.blue()]);
    text.push_str(&format!(
        "<a:solidFill><a:srgbClr val=\"{color:06X}\"/></a:solidFill>"
    ));
}

/// The parts as one text.
#[inline(never)]
pub(super) fn join(parts: &[&str]) -> String {
    parts.concat()
}
