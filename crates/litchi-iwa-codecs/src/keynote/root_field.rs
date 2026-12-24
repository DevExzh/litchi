#![expect(
    clippy::duplicate_mod,
    reason = "Show and document use distinct field representations and budgets."
)]

use super::{Budget, DecodeError, ParseItem, StrictField, parse_strict_field};

pub(super) fn next_strict_field<'source>(
    source: &mut &'source [u8],
    recursion_limit: u32,
    budget: &mut Budget,
) -> Result<Option<StrictField<'source>>, DecodeError> {
    match parse_strict_field(source, recursion_limit, budget)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(number)) => {
            Err(buffa::DecodeError::InvalidEndGroup(number).into())
        },
        None => Ok(None),
    }
}
