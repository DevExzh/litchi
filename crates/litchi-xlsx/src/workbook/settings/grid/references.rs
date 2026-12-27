//! The same interval transformation applies to absolute and relative references.
//! A partly deleted area contracts to its surviving cells.

use super::{Change, GridResult, INVALID, Shift};
use litchi_sheet::Rect;
use litchi_sheet::formula::{CellRef, ErrorValue, Expr, SheetScope, Target, text};

pub(super) type Step<'a> = (Shift<'a>, super::rules::Offsets);

impl Shift<'_> {
    #[inline(never)]
    pub(super) fn interval(self, a: u32, b: u32) -> Option<(u32, u32)> {
        if b < self.at {
            return Some((a, b));
        }
        if self.insert {
            return Some((if a < self.at { a } else { a + self.count }, b + self.count));
        }
        let start = self.boundary(a);
        let end = self.boundary(b + 1);
        (start < end).then(|| (start, end - 1))
    }

    pub(super) fn boundary(self, at: u32) -> u32 {
        if self.live.is_empty() {
            at - (at.saturating_sub(self.at)).min(self.count)
        } else {
            self.live
                .get(at as usize)
                .copied()
                .unwrap_or_else(|| at.saturating_sub(self.count))
        }
    }

    pub(super) fn survivor(self, start: u32) -> u32 {
        if self.point(start).is_some() {
            return start;
        }
        if self.live.is_empty() {
            return self.at + self.count;
        }
        let rank = self.boundary(start);
        self.live.partition_point(|&n| n <= rank) as u32 - 1
    }

    #[inline(never)]
    pub(super) fn point(self, value: u32) -> Option<u32> {
        self.interval(value, value).map(|(v, _)| v)
    }

    fn axis(self, cell: &mut CellRef) -> &mut u32 {
        if self.rows {
            &mut cell.row
        } else {
            &mut cell.column
        }
    }

    /// Excel keeps the far end of an area reference on the last line.
    /// A reference spanning the entire axis also keeps the first line.
    pub(super) fn reference(self, a: u32, b: u32) -> Option<(u32, u32)> {
        if b == self.limit() - 1 {
            if a == 0 {
                return Some((a, b));
            }
            // A one-line area on the last line disappears only if the
            // first cut removes that line. An earlier cut expands it to
            // two lines, so it survives even if no original cells do.
            if !self.live.is_empty() && (a < b || self.first_cut < b) {
                return Some((self.boundary(a), b));
            }
            return self.interval(a, b).map(|(first, _)| (first, b));
        }
        self.interval(a, b)
    }

    pub(super) fn merge(
        self,
        rect: Rect,
        change: Option<Change<'_>>,
        minima: &mut Vec<u32>,
    ) -> GridResult<Option<Rect>> {
        let (r, c) = (rect.start().row().get(), rect.start().column().get());
        let (bottom, right) = rect.end();
        let (first, end, narrow) = if self.rows {
            (r, bottom, rect.columns() == 1)
        } else {
            (c, right, rect.rows() == 1)
        };
        if self.insert && end > self.at && end + self.count > self.limit() {
            return Err("insertion would push a merged range outside the worksheet");
        }
        let (a, b) = if end == self.limit() && first + 1 < end {
            // Interior cuts keep the merge anchored until a cut before
            // it moves both ends. In a batch, index that first cut once
            // for all merges using the running minimum of the positions.
            let pinned = if let Some(Change::DeleteLines { positions, .. }) = change {
                if minima.is_empty() {
                    let mut low = end;
                    for &at in positions {
                        low = low.min(at);
                        minima.push(low);
                    }
                }
                if narrow && end - first == 2 && self.first_cut >= first {
                    return Ok(None);
                }
                minima.partition_point(|&at| at >= first) as u32
            } else if self.at >= first {
                if self.count >= end - first || (narrow && self.count == end - first - 1) {
                    return Ok(None);
                }
                self.count
            } else {
                0
            };
            (self.boundary(first), end - self.count + pinned)
        } else if let Some((lo, hi)) = self.interval(first, end - 1) {
            (lo, hi + 1)
        } else {
            return Ok(None);
        };
        if a >= b || (narrow && b - a == 1) {
            return Ok(None);
        }
        let out = if self.rows {
            Rect::at(a, c, b, right)
        } else {
            Rect::at(r, a, bottom, b)
        };
        out.map(Some).map_err(|_| INVALID)
    }

    fn adjust(self, target: &mut Target) -> bool {
        let (a, b) = match target {
            Target::Cell(c) => {
                let v = self.axis(c);
                if let Some(n) = self.point(*v).filter(|&n| n < self.limit()) {
                    *v = n;
                    return true;
                }
                return false;
            },
            Target::Rows(..) if !self.rows => return true,
            Target::Columns(..) if self.rows => return true,
            Target::Columns(a, b) | Target::Rows(a, b) | Target::Area(a, b) => {
                (self.axis(a), self.axis(b))
            },
            Target::Error => return true,
        };
        let (lo, hi) = if a <= b { (a, b) } else { (b, a) };
        let Some((first, last)) = self.reference(*lo, *hi) else {
            return false;
        };
        *lo = first;
        *hi = last.min(self.limit() - 1);
        first <= *hi
    }

    pub(super) fn formula(
        input: &str,
        sheet: &str,
        local: Option<bool>,
        steps: &[Step<'_>],
    ) -> GridResult<Option<String>> {
        let invalid = "cannot shift this formula or defined name safely";
        // Bound the expression tree, including flat binary chains.
        if input.len() > 8192
            || input
                .bytes()
                .filter(|b| b"+-*/&^%=<>:,() ".contains(b))
                .count()
                > 512
        {
            return Err(invalid);
        }
        let mut expr = text::parse(input).map_err(|_| invalid)?;
        let mut changed = false;
        let mut blocked = false;
        let mut ambiguous = false;
        expr.walk_mut(&mut |expr| {
            let Expr::Reference(reference) = expr else {
                return;
            };
            let applies = match &reference.scope {
                SheetScope::Sheet(name) => crate::sheet::equivalent(name, sheet),
                SheetScope::Local => local.unwrap_or_else(|| {
                    blocked = true;
                    false
                }),
                SheetScope::Span(..) | SheetScope::External { book: 0, .. } => {
                    blocked = true;
                    false
                },
                _ => false,
            };
            let old = reference.target;
            for &(shift, offset) in steps {
                let apply = |delta| {
                    let mut t = reference.target;
                    (translate(&mut t, delta) && (!applies || shift.adjust(&mut t))).then_some(t)
                };
                let adjusted = apply(offset.corner);
                if offset.first != offset.corner && adjusted != apply(offset.first) {
                    ambiguous = true;
                    return;
                }
                let Some(target) = adjusted else {
                    *expr = Expr::Error(ErrorValue::Ref);
                    changed = true;
                    return;
                };
                reference.target = target;
            }
            changed |= reference.target != old;
        });
        if ambiguous {
            return Err("ambiguous relative data validation formula across multiple areas");
        }
        if blocked {
            return Err(invalid);
        }
        Ok(changed.then(|| text::print(&expr)))
    }
}

// Rebase relative axes at the new rule origin in the original grid.
// Structural adjustment then moves absolute and relative axes together.
fn translate(target: &mut Target, (dr, dc): (i32, i32)) -> bool {
    if (dr, dc) == (0, 0) {
        return true;
    }
    let row = !matches!(target, Target::Columns(..));
    let col = !matches!(target, Target::Rows(..));
    let move_end = |c: &mut CellRef| {
        if row && !c.row_absolute {
            c.row = c.row.wrapping_add_signed(dr);
        }
        if col && !c.column_absolute {
            c.column = c.column.wrapping_add_signed(dc);
        }
        c.row < litchi_sheet::ROWS && c.column < litchi_sheet::COLUMNS
    };
    match target {
        Target::Cell(c) => move_end(c),
        Target::Area(a, b) | Target::Rows(a, b) | Target::Columns(a, b) => {
            move_end(a) && move_end(b)
        },
        Target::Error => true,
    }
}
