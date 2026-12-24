//! The same interval transformation applies to absolute and relative references.
//! A partly deleted area contracts to its surviving cells.

use super::{GridResult, Shift};
use litchi_sheet::formula::{CellRef, ErrorValue, Expr, SheetScope, Target, text};

impl Shift {
    #[inline(never)]
    pub(super) fn interval(self, a: u32, b: u32) -> Option<(u32, u32)> {
        if b < self.at {
            return Some((a, b));
        }
        if self.insert {
            return Some((if a < self.at { a } else { a + self.count }, b + self.count));
        }
        let end = self.at + self.count;
        if a >= self.at && b < end {
            return None;
        }
        Some((
            if a < self.at {
                a
            } else {
                a.max(end) - self.count
            },
            if b < end { self.at - 1 } else { b - self.count },
        ))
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
        self,
        input: &str,
        sheet: &str,
        local: Option<bool>,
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
            if applies {
                let old = reference.target;
                if !self.adjust(&mut reference.target) {
                    *expr = Expr::Error(ErrorValue::Ref);
                    changed = true;
                } else {
                    changed |= reference.target != old;
                }
            }
        });
        if blocked {
            return Err(invalid);
        }
        Ok(changed.then(|| text::print(&expr)))
    }
}
