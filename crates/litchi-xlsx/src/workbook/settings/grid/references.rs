//! The same interval transformation applies to absolute and relative references.
//! A partly deleted area contracts to its surviving cells.

use super::{GridResult, Shift};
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
        let Some((first, last)) = self.interval(*lo, *hi) else {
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
        rule: bool,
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
        if changed
            && rule
            && let Some(reason) =
                litchi_sheet::formula::rule::refusal(litchi_core::FileFormat::Xlsx, &expr)
        {
            return Err(reason);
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
