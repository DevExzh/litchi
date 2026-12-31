//! Before building the reverse graph for one value, look for a possible
//! first edge. Without one there cannot be a transitive dependent either.
//! A table, a dynamic input or an unrecognised expression always goes
//! through the full scan. No addresses or cell results are kept here.

use super::*;
use litchi_sheet::formula::functions::BIFF8;

// Index the existing signatures once. An inverted argument range sends
// unknown and volatile calls, and calls with implied ranges, to the graph.
static ARITY: [(u8, u8); 368] = {
    let mut slots = [(1, 0); 368];
    let mut i = 0;
    while i < BIFF8.len() {
        let f = BIFF8[i];
        if f.index == 78 || (!f.volatile && !matches!(f.index, 28 | 148 | 185 | 345)) {
            slots[f.index as usize] = (f.min, f.max);
        }
        i += 1;
    }
    slots
};

pub(super) fn single(bytes: &[u8], tab: usize, cell: Reference) -> Option<()> {
    let mut target = None;
    let mut found = false;
    let mut index = 0;
    let mut local = true;
    let mut tabs = None;
    let mut self_book = None;
    let mut book = 0;
    let mut inside = false;
    let mut rest = bytes;
    // The edit inventory has already framed the stream. Walk borrowed
    // payloads so the common miss doesn't allocate a RawRecord per cell.
    while !rest.is_empty() {
        let start = bytes.len() - rest.len();
        let &[a, b, c, d] = rest.first_chunk()?;
        let (p, next) = rest[4..].split_at_checked(u16::from_le_bytes([c, d]) as usize)?;
        rest = next;
        let kind = u16::from_le_bytes([a, b]);
        let (at, len) = match kind {
            BOUND_SHEET => {
                if index == tab {
                    target = Some(u32::from_le_bytes(*p.first_chunk()?) as usize);
                }
                index += 1;
                continue;
            },
            SUP_BOOK => {
                if p.len() == 4 && p[2..] == [1, 4] {
                    self_book.get_or_insert(book);
                }
                book += 1;
                continue;
            },
            EXTERN_SHEET if tabs.is_none() => {
                let n = usize::from(u16::from_le_bytes(*p.first_chunk()?));
                if p.len() != 2 + n * 6 || rest.starts_with(&CONTINUE.to_le_bytes()) {
                    return None;
                }
                tabs = Some(p[2..].as_chunks::<6>().0);
                continue;
            },
            EXTERN_SHEET | TABLE => return None,
            0x0809 => {
                if inside {
                    return None;
                }
                inside = true;
                local = Some(start) == target;
                found |= local;
                continue;
            },
            EOF => {
                inside = false;
                continue;
            },
            LBL => (
                15 + usize::from(*p.get(3)?) * usize::from(1 + (*p.get(14)? & 1)),
                4,
            ),
            SHARED_FORMULA => (10, 8),
            ARRAY => (14, 12),
            FORMULA if p.len() == 27 && p[20..23] == [5, 0, 1] => continue, // PtgExp: scan its owner once.
            FORMULA => (22, 20),
            _ => continue,
        };
        let n = usize::from(u16::from_le_bytes(*p.get(len..)?.first_chunk()?));
        let tokens = p.get(at..at + n)?;
        Input {
            tabs: tabs.unwrap_or_default(),
            self_book,
            tab,
            cell,
            count: index,
        }
        .independent(tokens, kind, local)?;
    }
    (found && !inside).then_some(())
}

struct Input<'a> {
    count: usize,
    tabs: &'a [[u8; 6]],
    self_book: Option<usize>,
    tab: usize,
    cell: Reference,
}

impl Input<'_> {
    fn independent(&self, mut tokens: &[u8], kind: u16, local: bool) -> Option<()> {
        // Only two operands need a type: an OFFSET base on another sheet
        // and the function name in an add-in call. Everything else is opaque.
        const OTHER: u8 = 1;
        const NAME: u8 = 2;
        let mut stack = [0; 32];
        let mut depth = 0usize;
        let mut volatile = tokens.starts_with(&[0x19, 1]);
        while let Some(&op) = tokens.first() {
            if op >= 0x80 {
                return None;
            }
            let base = if op < 0x20 { op } else { (op & 0x1f) | 0x20 };
            let mut operand = 0;
            let mut args = 0;
            let size = match base {
                0x03..=0x10 => {
                    args = 2;
                    1
                },
                0x12..=0x15 => {
                    args = 1;
                    1
                },
                0x16 => 1,
                0x17 if *tokens.get(2)? <= 1 => {
                    let n = 3 + (usize::from(tokens[1]) << tokens[2]);
                    if tokens[2] != 0
                        && tokens
                            .get(3..n)?
                            .chunks_exact(2)
                            .any(|u| u[1] & 0xf8 == 0xd8)
                    {
                        return None;
                    }
                    n
                },
                0x19 => match *tokens.get(1)? {
                    0x10 => {
                        args = 1;
                        4
                    },
                    0 | 1 | 2 | 8 | 0x40 => {
                        if depth != 0 {
                            stack[depth - 1] = 0;
                        }
                        tokens = tokens.get(4..)?;
                        continue;
                    },
                    _ => return None,
                },
                0x1d if *tokens.get(1)? <= 1 => 2,
                0x1e => 3,
                0x1f if f64::from_le_bytes(*tokens[1..].first_chunk()?).is_finite() => 9,
                0x21 | 0x22 => {
                    let n = if base == 0x21 { 3 } else { 4 };
                    let id = u16::from_le_bytes(*tokens.get(..n)?.last_chunk()?);
                    if id == 255 && n == 4 {
                        args = usize::from(tokens[1]);
                        // AVERAGEIF can read a larger range than its last
                        // argument names. It has four operands including the name.
                        if args == 0 || args == 4 || stack[depth.checked_sub(args)?] != NAME {
                            return None;
                        }
                    } else {
                        let &(min, max) = ARITY.get(usize::from(id))?;
                        let count = if n == 4 {
                            tokens[1]
                        } else if min == max {
                            min
                        } else {
                            return None;
                        };
                        args = usize::from(count);
                        if !(min..=max).contains(&count) {
                            return None;
                        }
                        if id == 78 {
                            if stack[depth.checked_sub(args)?] != OTHER {
                                return None;
                            }
                            volatile = false;
                        }
                    }
                    n
                },
                0x23 | 0x39 if kind != LBL => {
                    operand = NAME;
                    if base == 0x23 {
                        5
                    } else if tokens.get(5..7)? == [0, 0] {
                        7
                    } else {
                        return None;
                    }
                },
                0x24 | 0x25 | 0x2c | 0x2d | 0x3a | 0x3b => {
                    let (prefix, on_sheet) = if base >= 0x3a {
                        let i = u16::from_le_bytes(*tokens[1..].first_chunk()?);
                        let &[x, y, a, b, c, d] = self.tabs.get(usize::from(i))?;
                        let first = u16::from_le_bytes([a, b]) as usize;
                        let last = u16::from_le_bytes([c, d]) as usize;
                        // OFFSET needs a known base on one other local sheet.
                        if first == last
                            && first != self.tab
                            && first < self.count
                            && self.self_book == Some(u16::from_le_bytes([x, y]) as usize)
                        {
                            operand = OTHER;
                        }
                        (3, (first.min(last)..=first.max(last)).contains(&self.tab))
                    } else {
                        if kind == LBL || (kind == FORMULA && base >= 0x2c) {
                            return None;
                        }
                        if !local {
                            operand = OTHER;
                        }
                        (1, local)
                    };
                    let n = prefix + if base & 1 == 0 { 4 } else { 8 };
                    let v = tokens.get(prefix..n)?;
                    if on_sheet {
                        // Relative templates, including those in names, can
                        // be evaluated at more than one caller.
                        if kind != FORMULA && (v[v.len() - 1] | v[v.len() / 2 + 1]) & 0xc0 != 0 {
                            return None;
                        }
                        let first = u16::from_le_bytes([v[0], v[1]]);
                        let last = if v.len() == 4 {
                            first
                        } else {
                            u16::from_le_bytes([v[2], v[3]])
                        };
                        let a = v[v.len() / 2];
                        let b = v[v.len() - 2];
                        if (first.min(last)..=first.max(last)).contains(&self.cell.row())
                            && (a.min(b)..=a.max(b)).contains(&self.cell.column())
                        {
                            return None;
                        }
                    }
                    n
                },
                _ => return None,
            };
            tokens = tokens.get(size..)?;
            depth = depth.checked_sub(args)?;
            *stack.get_mut(depth)? = operand;
            depth += 1;
        }
        (depth == 1 && !volatile).then_some(())
    }
}

#[test]
fn check_first_edge_for_ranges_names_and_dynamic_inputs() {
    let input = Input {
        count: 3,
        tabs: &[[0, 0, 0, 0, 2, 0], [0, 0, 2, 0, 2, 0]],
        self_book: Some(0),
        tab: 1,
        cell: Reference::new(2, 0).unwrap(),
    };
    let graph = |tokens: &[u8], kind, local| input.independent(tokens, kind, local).is_none();
    // A single reference and a 3-D area containing the edit.
    assert!(graph(&[0x44, 2, 0, 0, 0], FORMULA, true));
    assert!(graph(&[0x3b, 0, 0, 1, 0, 3, 0, 0, 0, 2, 0], LBL, false));
    // Relative members of a shared group can reach the edited row.
    assert!(graph(&[0x4c, 0, 0, 0, 0x80], SHARED_FORMULA, true));
    // OFFSET is confined to another sheet only with a known direct base.
    let mut offset = [0x24, 0, 0, 0, 0, 0x1e, 2, 0, 0x1e, 0, 0, 0x42, 3, 78, 0];
    assert!(!graph(&offset, FORMULA, false));
    assert!(graph(&offset, FORMULA, true));
    offset[0] = 0x23;
    assert!(graph(&offset, FORMULA, false));
    for tokens in [&[0x41, 74, 0][..], &[0x41, 0xff, 0xff], &[0x44, 1]] {
        assert!(graph(tokens, FORMULA, false));
    }
}
