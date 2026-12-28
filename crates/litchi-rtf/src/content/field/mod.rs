#![cfg_attr(not(test), deny(clippy::indexing_slicing))]

//! Safe, structured RTF field-code support.

/// Maximum UTF-8 byte length of a field instruction, including its switches.
pub const MAX_INSTRUCTION_LEN: usize = 65_536;
/// Maximum UTF-8 byte length of a cached field result.
pub const MAX_RESULT_LEN: usize = crate::form_field::MAX_FORM_FIELD_STRING_BYTES;
const MAX_TOKENS: usize = 256;
pub(crate) const MAX_GENERIC_FIELDS: usize = 65_536;

mod codec;
mod model;
mod validation;

#[cfg(test)]
mod tests;

// Field::parsed_code is the public record-level projection.  The parser
// itself is crate-private because it consumes an already retained field
// instruction and uses the fixed, bounded field-code profile below rather
// than accepting a caller-selected source ingress profile.
#[cfg(test)]
pub(crate) use codec::parse_field_code;
pub(crate) use codec::quoted_field_operand;
pub use model::*;
pub(crate) use validation::{push_story_page_break, validate_story_events};

/// Ranges of the URL and location in a parsed link instruction. An absent
/// operand has an empty range where its quoted value or switch belongs.
pub(crate) fn link_operands(code: &str) -> Option<[std::ops::Range<usize>; 2]> {
    let mut spans = Vec::new();
    let tokens = codec::token_ranges(code, Some(&mut spans)).ok()?;
    let mut positions = [None; 2];
    codec::parse_hyperlink(tokens.get(1..)?, &mut positions).ok()?;
    let [address, location] = positions.map(|i| i.and_then(|n| spans.get(n + 1)).cloned());
    let end = spans.first()?.end;
    let address = address.unwrap_or(end..end);
    let location = location.unwrap_or(address.end..address.end);
    Some([address, location])
}
