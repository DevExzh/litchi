//! Locate position-sensitive arguments while decoding a formula for a shift.
//! Keep the start of each operand in the token stream alongside the decoder's
//! stack. In ROW(A1)+B5, moving B5 alone must not discard the cached result.

use super::{
    Formula3dSpan, FormulaDecoder, FormulaReferenceSpan, MAX_FORMULA_TOKEN_BYTES, NumberSpelling,
    ReferenceScan,
};
use litchi_core::sheet::shift::{Sensitivity, sensitivity};
use litchi_sheet::formula::functions::{Class, biff8_by_index};
use std::ops::Range;

#[derive(Default)]
pub(crate) struct ShiftFormula {
    pub same: Vec<FormulaReferenceSpan>,
    pub offsets: Vec<FormulaReferenceSpan>,
    pub three: Vec<Formula3dSpan>,
    pub origin: bool,
    pub dynamic: bool,
    // A direct OFFSET base is local or supplies an EXTERNSHEET index.
    pub offset_bases: Vec<(Option<u16>, Option<usize>)>,
    pub names: Vec<(usize, Option<u16>, u32)>,
    addresses: Vec<Range<usize>>,
    aggregates: Vec<Range<usize>>,
    returned: Vec<usize>,
    implicit: Vec<usize>,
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
        let mut matches = Vec::new();
        let mut scalar_end = 0;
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
            // Union and intersection have no class bits. PtgMemFunc
            // supplies the consumer's class for the enclosed expression.
            if base == 0x29 && token[0] & 0x60 == 0x40 {
                let len = usize::from(u16::from_le_bytes([token[1], token[2]]));
                scalar_end = scalar_end.max(decoder.pos + len);
            }
            if matches!(base, 0x23 | 0x25 | 0x2d | 0x39 | 0x3b) && token[0] & 0x60 != 0x40 {
                result.returned.push(at);
            }
            if matches!(base, 0x0f..=0x11) && decoder.pos <= scalar_end {
                result.consume(starts[starts.len() - 2], true);
            }
            // A computed colon range can reach cells not listed at either end.
            result.dynamic |= base == 0x11;
            let sum = base == 0x19 && token[1] & 0x10 != 0;
            if sum || matches!(base, 0x21 | 0x22) {
                let id = if sum {
                    4
                } else {
                    u16::from_le_bytes(*token.last_chunk()?)
                };
                let count = starts.len() + 1 - decoder.operands.len();
                let first = starts.len() - count;
                let args = &starts[first..];
                if id == 64 {
                    matches.push(args[0]..decoder.pos);
                }
                let function = biff8_by_index(id);
                let kind = function.map_or(Sensitivity::General, |f| sensitivity(f.name, vertical));
                if kind == Sensitivity::Offset {
                    result.offset(tokens, args, at, vertical);
                }
                if let Some(&start) = args.first()
                    && result.returned.last().is_some_and(|&pos| pos >= start)
                {
                    let returns = function.is_none_or(|f| f.returns == Class::Reference);
                    if !returns || id == 29 && selects_one(tokens, args, at, vertical, &matches) {
                        result.consume(start, false);
                    } else if token[0] & 0x60 == 0x40 {
                        result.consume(start, true);
                    }
                }
                // Only *direct* arguments ignore new blanks. In
                // SUM(INDEX(A1:A6,4)) the inner call still observes them.
                if matches!(kind, Sensitivity::OtherAxis | Sensitivity::Aggregate) {
                    for i in first..starts.len() {
                        let arg = starts[i]..starts.get(i + 1).copied().unwrap_or(at);
                        if direct_reference(&tokens[arg.clone()]) {
                            result.aggregates.push(arg);
                        }
                    }
                }
                // ROW and COLUMN with no argument read the formula cell.
                // CELL, GET.CELL and INDIRECT can depend on it too.
                let axis = matches!(kind, Sensitivity::Position | Sensitivity::Length);
                result.origin |= (axis && count == 0)
                    || matches!(kind, Sensitivity::Indirect | Sensitivity::Cell);
                result.dynamic |= kind == Sensitivity::Indirect;
                let arg = match kind {
                    Sensitivity::Offset => Some(first), // OFFSET's base, not the scalar offsets
                    Sensitivity::Cell if count == 2 => Some(first + 1),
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
        result.implicit.sort_unstable();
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

    // Only operands still contributing a reference can be intersected
    // by an outer call. A scalar INDEX buried in IF has already consumed
    // its inputs, while an INDEX returning a range passes them on.
    fn consume(&mut self, start: usize, intersect: bool) {
        let from = self.returned.partition_point(|&pos| pos < start);
        if intersect {
            self.implicit.extend_from_slice(&self.returned[from..]);
        }
        self.returned.truncate(from);
    }

    fn offset(&mut self, tokens: &[u8], args: &[usize], at: usize, vertical: bool) {
        let base = &tokens[args[0]..args[1]];
        let len = match base[0] & 31 {
            4 | 12 => 5,
            5 | 13 => 9,
            26 => 7,
            27 => 11,
            _ => 0,
        };
        if len == 0 || base[0] < 0x20 || !base.get(len..).is_some_and(parentheses) {
            self.dynamic = true;
            return;
        }
        let xti = matches!(len, 7 | 11).then(|| u16::from_le_bytes([base[1], base[2]]));
        // OFFSET can return a range even with a single-cell base.
        let dimension = if vertical { 3 } else { 4 };
        let multiple = match args.get(dimension) {
            Some(&start) => {
                tokens[start..args.get(dimension + 1).copied().unwrap_or(at)] != [0x1e, 1, 0]
            },
            None => matches!(len, 9 | 11),
        };
        if multiple {
            self.returned.push(at);
        }
        self.offset_bases.push((xti, multiple.then_some(at)));
    }

    pub(crate) fn implicit(&self, at: usize) -> bool {
        self.implicit.binary_search(&at).is_ok()
    }

    pub(crate) fn returned(&self, at: usize) -> bool {
        self.returned.binary_search(&at).is_ok()
    }

    pub(crate) fn positional(&self, at: usize) -> bool {
        contains(&self.addresses, at)
    }

    pub(crate) fn aggregate(&self, at: usize) -> bool {
        contains(&self.aggregates, at)
    }
}

// A literal nonzero index or MATCH selects one position. Missing,
// zero and unproven selectors may return a whole row or column.
fn selects_one(
    tokens: &[u8],
    args: &[usize],
    end: usize,
    vertical: bool,
    matches: &[Range<usize>],
) -> bool {
    let selector = if vertical { 1 } else { 2 };
    let Some(&start) = args.get(selector) else {
        return false;
    };
    let arg = start..args.get(selector + 1).copied().unwrap_or(end);
    match &tokens[arg.clone()] {
        [0x1e, a, b] => *a != 0 || *b != 0,
        [0x1f, bytes @ ..] => bytes.try_into().is_ok_and(|n| f64::from_le_bytes(n) != 0.),
        _ => matches
            .binary_search_by_key(&arg.end, |m| m.end)
            .is_ok_and(|i| matches[i] == arg),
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
    op >= 0x20 && tokens.get(len..).is_some_and(parentheses)
}

fn parentheses(tail: &[u8]) -> bool {
    tail.iter().all(|&b| b == 0x15)
}
