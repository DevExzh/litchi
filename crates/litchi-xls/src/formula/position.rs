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
    pub date_sensitive: bool,
    // OFFSET and implied ranges have a local base or an EXTERNSHEET index.
    pub offset_bases: Vec<(Option<u16>, Option<usize>)>,
    pub names: Vec<(usize, Option<u16>, u32)>,
    addresses: Vec<Range<usize>>,
    aggregates: Vec<Range<usize>>,
    returned: Vec<usize>,
    implicit: Vec<usize>,
    pub alias: bool,
    pub indirect: bool,
    // Direct operands of FORMULATEXT and ISFORMULA read the expression,
    // not its cached value. A computed reference can select any formula.
    pub text: Vec<(usize, bool)>,
    pub computed_text: bool,
    pub coordinates: Vec<usize>,
    pub visible: Vec<Range<usize>>,
}

impl ShiftFormula {
    pub(crate) fn scan(
        tokens: &[u8],
        vertical: bool,
        origin: Option<(u16, u16)>,
        average_if: &dyn Fn(Option<u16>, u32) -> bool,
        observer: &dyn Fn(Option<u16>, u32) -> Option<bool>,
    ) -> Option<Self> {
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
                if id == 344
                    && let [selector, first, ..] = args
                    && !matches!(tokens[*selector..*first], [0x1e, 1..=11, 0])
                {
                    // SUBTOTAL codes 101 through 111 omit manually hidden
                    // rows. A computed selector may choose any of them.
                    result.visible.push(*first..at);
                }
                if id == 64 {
                    matches.push(args[0]..decoder.pos);
                }
                // Calendar functions interpret or return serial dates. An
                // add-in such as EOMONTH can use the date system as well.
                result.date_sensitive |= matches!(id, 33 | 48 | 65 | 67..=70 | 74 | 140 | 220 | 221 | 255 | 351 | 429..=442 | 449..=472);
                let function = biff8_by_index(id);
                let kind = function.map_or(Sensitivity::General, |f| sensitivity(f.name, vertical));
                match (id, args) {
                    _ if kind == Sensitivity::Offset => result.offset(tokens, args, at, vertical),
                    (255, &[name, arg]) => {
                        if let Ok(i) = result.names.binary_search_by_key(&name, |n| n.0)
                            && let (_, xti, n) = result.names[i]
                            && let Some(presence) = observer(xti, n)
                        {
                            if direct_base(&tokens[arg..at]).is_some() {
                                result.text.push((arg, presence));
                            } else {
                                result.computed_text = true;
                            }
                        }
                    },
                    // The formula and formula-presence forms of GET.CELL.
                    (185, &[info, arg]) if matches!(tokens[info..arg], [0x1e, 6 | 48, 0]) => {
                        if direct_base(&tokens[arg..at]).is_some() {
                            result.text.push((arg, tokens[info + 1] == 48));
                        } else {
                            result.computed_text = true;
                        }
                    },
                    // SUMIF takes its shape from the criteria, LOOKUP from
                    // the search vector. AVERAGEIF starts with a name operand.
                    (28, &[_, start, base]) => {
                        result.implied(&tokens[start..base], &tokens[base..at])
                    },
                    (345, &[start, end, base]) => {
                        result.implied(&tokens[start..end], &tokens[base..at]);
                    },
                    (255, &[name, start, end, base])
                        if result
                            .names
                            .binary_search_by_key(&name, |n| n.0)
                            .is_ok_and(|i| {
                                let (_, xti, n) = result.names[i];
                                average_if(xti, n)
                            }) =>
                    {
                        result.implied(&tokens[start..end], &tokens[base..at]);
                    },
                    _ => {},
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
                if (axis || kind == Sensitivity::OtherAxis)
                    && let &[arg] = args
                    && direct_base(&tokens[arg..at]).is_some()
                {
                    result.coordinates.push(arg);
                }
                result.origin |= (axis && count == 0)
                    || matches!(kind, Sensitivity::Indirect | Sensitivity::Cell);
                // OFFSET with a known base is already tracked on that sheet.
                // The other volatile functions can change on any calculation.
                result.dynamic |= kind == Sensitivity::Indirect
                    || function.is_some_and(|f| f.volatile && kind != Sensitivity::Offset);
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
        // Excel can mark a function volatile even without a built-in
        // function ID. Preserve the narrower dependency of a direct OFFSET.
        result.dynamic |= tokens.starts_with(&[0x19, 1]) && result.offset_bases.is_empty();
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

    fn implied(&mut self, range: &[u8], base: &[u8]) {
        let Some((xti, coords)) = direct_base(base) else {
            self.dynamic = true;
            return;
        };
        if !direct_base(range).is_some_and(|(_, other)| extent(other) == extent(coords)) {
            self.offset_bases.push((xti, None));
        }
    }

    fn offset(&mut self, tokens: &[u8], args: &[usize], at: usize, vertical: bool) {
        let Some((xti, coords)) = direct_base(&tokens[args[0]..args[1]]) else {
            self.dynamic = true;
            return;
        };
        // OFFSET can return a range even with a single-cell base.
        let dimension = if vertical { 3 } else { 4 };
        let multiple = match args.get(dimension) {
            Some(&start) => {
                tokens[start..args.get(dimension + 1).copied().unwrap_or(at)] != [0x1e, 1, 0]
            },
            None => coords.len() == 8,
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

// A direct cell or area, optionally qualified by a sheet and parenthesized.
fn direct_base(tokens: &[u8]) -> Option<(Option<u16>, &[u8])> {
    let op = *tokens.first()?;
    let len = match op & 31 {
        4 | 12 => 5,
        5 | 13 => 9,
        26 => 7,
        27 => 11,
        _ => return None,
    };
    if op < 0x20 || !parentheses(tokens.get(len..)?) {
        return None;
    }
    if matches!(len, 7 | 11) {
        Some((
            Some(u16::from_le_bytes([tokens[1], tokens[2]])),
            &tokens[3..len],
        ))
    } else {
        Some((None, &tokens[1..len]))
    }
}

// Distances between endpoints, ignoring the relative flags in the column words.
fn extent(coords: &[u8]) -> (u16, u8) {
    match *coords {
        [a, b, c, d, x, _, y, _] => (
            u16::from_le_bytes([a, b]).abs_diff(u16::from_le_bytes([c, d])),
            x.abs_diff(y),
        ),
        _ => (0, 0),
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
        25 | 26 => 7,
        5 | 13 => 9,
        27 => 11,
        _ => return false,
    };
    op >= 0x20 && tokens.get(len..).is_some_and(parentheses)
}

fn parentheses(tail: &[u8]) -> bool {
    tail.iter().all(|&b| b == 0x15)
}
