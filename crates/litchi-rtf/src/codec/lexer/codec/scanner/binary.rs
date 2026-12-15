//! Bounded `\\binN` payload consumption.

use super::super::lexer::Lexer;
use super::super::model::Token;

use std::borrow::Cow;

impl<'a> Lexer<'a> {
    /// Consume the exact byte payload declared by `\\binN`.
    pub(super) fn parse_binary_payload(&mut self, declared_size: i32) -> crate::Result<Token<'a>> {
        let size = usize::try_from(declared_size).map_err(|_err| {
            crate::Error::MalformedDocument("RTF binary length cannot be negative".to_string())
        })?;
        let binary_limit = self.binary_destination_limit();
        if size > binary_limit {
            return Err(crate::Error::Limit {
                kind: crate::SourceLimitKind::BinaryBytes,
                observed: size,
                maximum: binary_limit,
            });
        }
        let total_binary_bytes =
            self.total_binary_bytes
                .checked_add(size)
                .ok_or(crate::Error::Limit {
                    kind: crate::SourceLimitKind::AggregateBinaryBytes,
                    observed: usize::MAX,
                    maximum: self.limits.max_aggregate_binary_bytes(),
                })?;
        if total_binary_bytes > self.limits.max_aggregate_binary_bytes() {
            return Err(crate::Error::Limit {
                kind: crate::SourceLimitKind::AggregateBinaryBytes,
                observed: total_binary_bytes,
                maximum: self.limits.max_aggregate_binary_bytes(),
            });
        }

        if let Some((bytes, offset)) = self.transport {
            // Each scalar represents one source byte. Count only the gap
            // since the last payload, so repeated pictures stay linear.
            let gap = self.source_range(offset, self.pos)?.chars().count();
            let (payload, remaining) = bytes
                .get(gap..)
                .and_then(|rest| rest.split_at_checked(size))
                .ok_or(crate::Error::UnexpectedEof)?;
            // In the UTF-8 view each non-ASCII byte occupies two bytes.
            let extra = payload.iter().filter(|byte| !byte.is_ascii()).count();
            self.pos += size + extra;
            self.transport = Some((remaining, self.pos));
            self.total_binary_bytes = total_binary_bytes;
            return Ok(Token::Binary(Cow::Borrowed(payload)));
        }

        // Validate the entire declared payload before allocating it. A corrupt
        // `bin2147483647` near EOF must report truncation instead of first
        // requesting a multi-gigabyte allocation.
        let payload_start = self.pos;
        let mut payload_end = payload_start;
        for _ in 0..size {
            let ch = self
                .input
                .get(payload_end..)
                .and_then(|remaining| remaining.chars().next())
                .ok_or(crate::Error::UnexpectedEof)?;
            u8::try_from(u32::from(ch)).map_err(|_err| {
                crate::Error::MalformedDocument(
                    "RTF binary payload is not byte-preserving".to_string(),
                )
            })?;
            payload_end += ch.len_utf8();
        }

        let payload = self.source_range(payload_start, payload_end)?;
        let allocated = self.arena.alloc_slice_fill_copy(size, 0u8);
        for (slot, ch) in allocated.iter_mut().zip(payload.chars()) {
            *slot = u8::try_from(u32::from(ch)).map_err(|_err| {
                crate::Error::MalformedDocument(
                    "RTF binary payload is not byte-preserving".to_string(),
                )
            })?;
        }
        self.pos = payload_end;
        self.total_binary_bytes = total_binary_bytes;
        Ok(Token::Binary(Cow::Borrowed(allocated)))
    }
}
