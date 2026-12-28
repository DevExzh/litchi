//! Locate position-sensitive arguments while decoding a formula for a shift.
//! Keep the start of each operand in the token stream alongside the decoder's
//! stack. In ROW(A1)+B5, moving B5 alone must not discard the cached result.

use super::{
    Formula3dSpan, FormulaDecoder, FormulaReferenceSpan, MAX_FORMULA_TOKEN_BYTES, NumberSpelling,
    ReferenceScan,
};
use std::ops::Range;

#[derive(Default)]
pub(crate) struct ShiftFormula {
    pub same: Vec<FormulaReferenceSpan>,
    pub offsets: Vec<FormulaReferenceSpan>,
    pub three: Vec<Formula3dSpan>,
    pub origin: bool,
    pub addresses: Vec<Range<usize>>,
}

impl ShiftFormula {
    pub(crate) fn scan(tokens: &[u8], vertical: bool) -> Option<Self> {
        if tokens.len() > MAX_FORMULA_TOKEN_BYTES {
            return None;
        }
        let mut decoder = FormulaDecoder::new(tokens, None, Some((0, 0)));
        decoder.scan = ReferenceScan::Workbook;
        let mut previous = NumberSpelling::default();
        let mut starts = Vec::new();
        let mut result = Self::default();
        while decoder.pos < tokens.len() {
            let at = decoder.pos;
            decoder.decode_next(&mut previous).ok()?;
            let token = &tokens[at..decoder.pos];
            if token[0] >= 0x20 && matches!(token[0] & 31, 1 | 2) {
                let id = u16::from_le_bytes(token.last_chunk().copied()?);
                let count = starts.len() + 1 - decoder.operands.len();
                let first = starts.len() - count;
                // ROW and COLUMN with no argument read the formula cell.
                // CELL, GET.CELL, OFFSET and INDIRECT can depend on it too.
                let axis = matches!((vertical, id), (true, 8 | 76) | (false, 9 | 77));
                result.origin |= (axis && count == 0) || matches!(id, 78 | 125 | 148 | 185);
                let arg = match id {
                    78 => Some(first), // OFFSET's base, not the scalar offsets
                    125 | 185 if count == 2 => Some(first + 1),
                    _ if axis && count == 1 => Some(first),
                    _ => None,
                };
                if let Some(i) = arg {
                    result
                        .addresses
                        .push(*starts.get(i)?..starts.get(i + 1).copied().unwrap_or(at));
                }
            }
            // A call or operator leaves its result in its first operand's
            // slot. A literal or a zero-argument call creates a new slot.
            starts.resize(decoder.operands.len(), at);
        }
        if decoder.operands.len() != 1 {
            return None;
        }
        // An address argument can itself contain calls. Collapse overlapping
        // intervals before querying each reference or visiting named inputs.
        result.addresses.sort_unstable_by_key(|r| r.start);
        result.addresses.dedup_by(|next, prior| {
            if next.start >= prior.end {
                return false;
            }
            prior.end = prior.end.max(next.end);
            true
        });
        result.same = decoder.references;
        result.offsets = decoder.references_relative;
        result.three = decoder.references_3d;
        Some(result)
    }

    pub(crate) fn positional(&self, span: FormulaReferenceSpan) -> bool {
        let at = match span {
            FormulaReferenceSpan::Cell { row, .. } => row,
            FormulaReferenceSpan::Area { first_row, .. } => first_row,
        };
        self.addresses
            .get(self.addresses.partition_point(|r| r.end <= at))
            .is_some_and(|range| range.contains(&at))
    }
}
