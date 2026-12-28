//! Locate position-sensitive arguments while decoding a formula for a shift.
//! Keep the start of each operand in the token stream alongside the decoder's
//! stack. In ROW(A1)+B5, moving B5 alone must not discard the cached result.

use super::{
    Formula3dSpan, FormulaDecoder, FormulaReferenceSpan, MAX_FORMULA_TOKEN_BYTES, NumberSpelling,
    ReferenceScan,
};
use litchi_core::sheet::shift::{Sensitivity, sensitivity};
use std::ops::Range;

#[derive(Default)]
pub(crate) struct ShiftFormula {
    pub same: Vec<FormulaReferenceSpan>,
    pub offsets: Vec<FormulaReferenceSpan>,
    pub three: Vec<Formula3dSpan>,
    pub origin: bool,
    pub dynamic: bool,
    pub names: Vec<(usize, Option<u16>, u32)>,
    addresses: Vec<Range<usize>>,
    aggregates: Vec<Range<usize>>,
    pub alias: bool,
    pub indirect: bool,
}

impl ShiftFormula {
    pub(crate) fn scan(tokens: &[u8], vertical: bool, origin: Option<(u16, u16)>) -> Option<Self> {
        if tokens.len() > MAX_FORMULA_TOKEN_BYTES {
            return None;
        }
        let mut decoder = FormulaDecoder::new(tokens, None, origin);
        decoder.scan = ReferenceScan::Workbook;
        let mut previous = NumberSpelling::default();
        let mut starts = Vec::new();
        let mut result = Self::default();
        while decoder.pos < tokens.len() {
            let at = decoder.pos;
            decoder.decode_next(&mut previous).ok()?;
            let token = &tokens[at..decoder.pos];
            let base = if token[0] < 0x20 {
                token[0]
            } else {
                token[0] & 31 | 0x20
            };
            if matches!(base, 0x23 | 0x39) {
                let xti = (base == 0x39).then(|| u16::from_le_bytes([token[1], token[2]]));
                result
                    .names
                    .push((at, xti, u32::from_le_bytes(*token.last_chunk()?)));
            }
            let sum = base == 0x19 && token[1] & 0x10 != 0;
            if sum || matches!(base, 0x21 | 0x22) {
                let id = if sum {
                    4
                } else {
                    u16::from_le_bytes(*token.last_chunk()?)
                };
                let count = starts.len() + 1 - decoder.operands.len();
                let first = starts.len() - count;
                // Only *direct* arguments ignore new blanks. In
                // SUM(INDEX(A1:A6,4)) the inner call still observes them.
                let kind = super::function_metadata(id)
                    .map_or(Sensitivity::General, |f| sensitivity(f.name, vertical));
                if matches!(kind, Sensitivity::OtherAxis | Sensitivity::Aggregate) {
                    for i in first..starts.len() {
                        let arg = starts[i]..starts.get(i + 1).copied().unwrap_or(at);
                        if direct_reference(&tokens[arg.clone()]) {
                            result.aggregates.push(arg);
                        }
                    }
                }
                // ROW and COLUMN with no argument read the formula cell.
                // CELL, GET.CELL, OFFSET and INDIRECT can depend on it too.
                let axis = matches!(kind, Sensitivity::Position | Sensitivity::Length);
                result.origin |= (axis && count == 0)
                    || matches!(kind, Sensitivity::Dynamic | Sensitivity::Cell);
                // OFFSET can reach past its base and INDIRECT can select
                // any cell, even when none of their operands moved.
                result.dynamic |= kind == Sensitivity::Dynamic;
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
        result.alias = direct_reference(tokens);
        result.aggregates.sort_unstable_by_key(|r| r.start);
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
        result.indirect = decoder.indirect;
        result.same = decoder.references;
        result.offsets = decoder.references_relative;
        result.three = decoder.references_3d;
        Some(result)
    }

    pub(crate) fn positional(&self, at: usize) -> bool {
        contains(&self.addresses, at)
    }

    pub(crate) fn aggregate(&self, at: usize) -> bool {
        contains(&self.aggregates, at)
    }
}

fn contains(ranges: &[Range<usize>], at: usize) -> bool {
    ranges
        .get(ranges.partition_point(|r| r.end <= at))
        .is_some_and(|range| range.contains(&at))
}

// PtgName, PtgNameX, PtgArea, PtgAreaN or PtgArea3d with optional parentheses.
fn direct_reference(tokens: &[u8]) -> bool {
    let Some(&op) = tokens.first() else {
        return false;
    };
    let len = match op & 0x1f {
        3 => 5,
        25 => 7,
        5 | 13 => 9,
        27 => 11,
        _ => return false,
    };
    op >= 0x20
        && tokens
            .get(len..)
            .is_some_and(|tail| tail.iter().all(|&b| b == 0x15))
}
