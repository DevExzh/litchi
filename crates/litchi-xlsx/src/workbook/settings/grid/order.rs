//! A cut followed by insertion at the final index. Only the cut line and,
//! for a swap, its partner have to change places in the XML stream.

use super::{GridResult, INVALID, Shift, body::Edits, splice};
use std::ops::Range;

#[derive(Clone, Copy)]
pub(super) struct Order {
    pub from: u32,
    pub to: u32,
    pub swap: bool,
}

impl Shift<'_> {
    pub(super) fn is_cut(self) -> bool {
        self.band.is_some() || self.order().is_some()
    }

    pub(super) fn order(self) -> Option<Order> {
        self.context.and_then(|ctx| ctx.order)
    }
}

impl Order {
    pub(super) fn limits(self) -> (u32, u32) {
        (self.from.min(self.to), self.from.max(self.to))
    }

    // Excel follows an endpoint on the far side of the cut. A range
    // extending through the cut instead contracts or expands with the
    // intervening lines. A swap is two cuts, lower index first.
    pub(super) fn reference(self, a: u32, b: u32) -> (u32, u32) {
        fn cut(a: u32, b: u32, from: u32, to: u32) -> (u32, u32) {
            if from < to {
                let map = |n| n - u32::from(n > from && n <= to);
                if b == from {
                    (if a == b { to } else { a }, to)
                } else {
                    (map(a), map(b))
                }
            } else {
                let map = |n| n + u32::from(n >= to && n < from);
                if a == from {
                    (to, if b == a { to } else { b })
                } else {
                    (map(a), map(b))
                }
            }
        }
        if !self.swap {
            return cut(a, b, self.from, self.to);
        }
        let (lo, hi) = self.limits();
        let (a, b) = cut(a, b, lo, hi);
        cut(a, b, hi - 1, lo)
    }

    // A pane or manual break marks the gap between lines. It follows
    // the insertion and removal, never the contents of the cut line.
    pub(super) fn boundary(self, n: u32) -> u32 {
        let cut = |n: u32, from, to| {
            let after = n - u32::from(n > from);
            after + u32::from(after > to)
        };
        if self.swap {
            let (lo, hi) = self.limits();
            cut(cut(n, lo, hi), hi - 1, lo)
        } else {
            cut(n, self.from, self.to)
        }
    }

    // Excel cuts a drawing as a unit when both its markers are within
    // one line of the cut. Wider drawings resize across the two edges.
    pub(super) fn markers(
        self,
        mut start: u32,
        mut end: u32,
        mut near: u32,
        mut far: u32,
        fixed_size: bool,
    ) -> GridResult<[u32; 4]> {
        let mut cut = |from: u32, to: u32| {
            let boundary = |n: u32, offset: &mut u32, trailing: bool| {
                if n == from {
                    *offset = 0;
                }
                let after = n - u32::from(n > from);
                after + u32::from(after > to || after == to && (!trailing || *offset != 0))
            };
            let size = end.checked_sub(start).ok_or(INVALID)?;
            let last = end - u32::from(far == 0 && end > start);
            if (start..=last).contains(&from) && from - start <= 1 && last - from <= 1 {
                start = to.checked_sub(from - start).ok_or(INVALID)?;
                end = start.checked_add(size).ok_or(INVALID)?;
            } else {
                start = boundary(start, &mut near, false);
                end = if fixed_size {
                    start.checked_add(size).ok_or(INVALID)?
                } else {
                    boundary(end, &mut far, true)
                };
            }
            if end < start || end == start && far <= near {
                return Err("move would collapse a drawing. Move the drawing first");
            }
            Ok(())
        };
        if self.swap {
            let (lo, hi) = self.limits();
            cut(lo, hi)?;
            if hi > lo + 1 {
                cut(hi - 1, lo)?;
            }
        } else {
            cut(self.from, self.to)?;
        }
        Ok([start, end, near, far])
    }

    pub(super) fn point(self, n: u32) -> u32 {
        self.reference(n, n).0
    }

    pub(super) fn translation(self, a: u32, b: u32) -> Option<i64> {
        let (lo, hi) = self.limits();
        if a != b
            && b >= lo
            && a <= hi
            && ((a..=b).contains(&self.from)
                || self.swap && (a..=b).contains(&self.to)
                || !self.swap && (a < lo || b > hi))
        {
            return None;
        }
        Some(i64::from(self.point(a)) - i64::from(a))
    }

    pub(super) fn pieces(self, mut a: u32, b: u32, visit: &mut dyn FnMut(u32, u32)) {
        let (lo, hi) = self.limits();
        if a <= lo && b >= hi {
            visit(a, b);
            return;
        }
        if self.translation(a, b).is_some() {
            visit(self.point(a), self.point(b));
            return;
        }
        for bound in [lo, lo + 1, hi, hi + 1, b + 1] {
            let end = bound.min(b + 1);
            if a < end {
                visit(self.point(a), self.point(end - 1));
                a = end;
            }
        }
    }
}

/// The two records travelling past their siblings, including edits to
/// their addresses and formulas. Gaps have no record to move.
#[derive(Default)]
pub(super) struct Records {
    first: Option<usize>,
    end: usize,
    pending: Option<(usize, u32)>,
    head: Option<(Range<usize>, String)>,
    tail: Option<(Range<usize>, String)>,
    columns: Vec<(u32, String)>,
}

impl Records {
    pub(super) fn start(&mut self, order: Order, n: u32, start: usize) {
        let (lo, hi) = order.limits();
        if (lo..=hi).contains(&n) {
            self.first.get_or_insert(start);
            self.pending = Some((start, n));
        }
    }

    pub(super) fn end(
        &mut self,
        order: Order,
        xml: &str,
        end: usize,
        edits: &mut Edits,
    ) -> GridResult<()> {
        let Some((start, n)) = self.pending.take() else {
            return Ok(());
        };
        self.end = end;
        if n != order.from && !(order.swap && n == order.to) {
            return Ok(());
        }
        let mut inner = edits.0.split_off(
            edits.0.len()
                - edits
                    .0
                    .iter()
                    .rev()
                    .take_while(|(r, _)| r.start >= start)
                    .count(),
        );
        for (span, _) in &mut inner {
            *span = span.start - start..span.end - start;
        }
        let range = start..end;
        let bytes = splice(&xml.as_bytes()[range.clone()], inner).map_err(|_| INVALID)?;
        let slot = if n == order.limits().1 {
            &mut self.head
        } else {
            &mut self.tail
        };
        *slot = Some((range, String::from_utf8(bytes).map_err(|_| INVALID)?));
        Ok(())
    }

    pub(super) fn finish(&mut self, edits: &mut Edits) {
        let Some(first) = self.first.take() else {
            return;
        };
        if let Some((span, text)) = self.head.take() {
            edits.push((first..first, text));
            edits.remove(span);
        }
        if let Some((span, text)) = self.tail.take() {
            edits.push((self.end..self.end, text));
            edits.remove(span);
        }
    }

    // Column properties cover inclusive runs. Keep all attributes on
    // each surviving piece, editing only the two numeric bounds.
    pub(super) fn column(
        &mut self,
        order: Order,
        xml: &str,
        span: Range<usize>,
        [min, max]: [Range<usize>; 2],
        (a, b): (u32, u32),
        edits: &mut Edits,
    ) -> GridResult<()> {
        let (lo, hi) = order.limits();
        if b < lo || a > hi || a <= lo && b >= hi {
            return Ok(());
        }
        let tag = &xml[span.clone()];
        if !tag.ends_with("/>") {
            return Err(
                "a column with child content cannot be split. Simplify the column in Excel first",
            );
        }
        let local = |r: Range<usize>| r.start - span.start..r.end - span.start;
        let (min, max) = (local(min), local(max));
        let mut pieces = Vec::new();
        order.pieces(a, b, &mut |x, y| pieces.push((x, y)));
        for (x, y) in pieces {
            let mut inner = Edits::default();
            inner.number(min.clone(), x);
            inner.number(max.clone(), y);
            let part = splice(tag.as_bytes(), inner.0).map_err(|_| INVALID)?;
            self.columns
                .push((x, String::from_utf8(part).map_err(|_| INVALID)?));
        }
        self.end = span.end;
        edits.remove(span);
        Ok(())
    }

    pub(super) fn finish_columns(&mut self, edits: &mut Edits) {
        self.columns.sort_unstable_by_key(|(a, _)| *a);
        for (_, text) in self.columns.drain(..) {
            edits.push((self.end..self.end, text));
        }
    }
}

#[test]
fn a_cut_affects_references_and_view_boundaries_differently() {
    let down = Order {
        from: 1,
        to: 4,
        swap: false,
    };
    assert_eq!(down.reference(0, 1), (0, 4));
    assert_eq!(down.reference(1, 3), (1, 2));
    assert_eq!(down.reference(0, 3), (0, 2));
    assert_eq!(down.reference(1, 7), (1, 7));
    assert_eq!(down.boundary(2), 1);
    let up = Order {
        from: 4,
        to: 1,
        swap: false,
    };
    assert_eq!(up.reference(4, 5), (1, 5));
    assert_eq!(up.reference(1, 4), (2, 4));
    assert_eq!(up.boundary(2), 3);
}
