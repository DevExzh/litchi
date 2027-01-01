//! The same interval transformation applies to absolute and relative references.
//! A partly deleted area contracts to its surviving cells.

use super::{Change, GridResult, INVALID, Shift};
use litchi_sheet::Rect;
use litchi_sheet::formula::{CellRef, ErrorValue, Expr, SheetScope, Target, text};

pub(super) type Step<'a> = (Shift<'a>, super::rules::Offsets<'a>);

impl Shift<'_> {
    pub(super) fn interval(self, a: u32, b: u32) -> Option<(u32, u32)> {
        if let Some(order) = self.order() {
            return Some(order.reference(a, b));
        }
        litchi_sheet::grid::interval((a, b), self.at, self.count, self.insert, self.live)
    }

    /// Whether an area given by its first and last row and column gets another
    /// address.
    pub(super) fn moves(self, (top, left, bottom, right): (u32, u32, u32, u32)) -> bool {
        let (a, b) = if self.rows {
            (top, bottom)
        } else {
            (left, right)
        };
        if !self.inside(top, left, bottom, right) {
            return false;
        }
        let whole = a == 0 && b == self.limit() - 1;
        !whole && self.interval(a, b) != Some((a, b))
    }

    pub(super) fn boundary(self, at: u32) -> u32 {
        litchi_sheet::grid::boundary(at, self.at, self.count, self.live)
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
        if self.order().is_some() {
            return self.interval(a, b);
        }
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
        let (a, b) = if self.order().is_none() && end == self.limit() && first + 1 < end {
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
                if !self.inside(c.row, c.column, c.row, c.column) {
                    return true;
                }
                let v = self.axis(c);
                if let Some(n) = self.point(*v).filter(|&n| n < self.limit()) {
                    *v = n;
                    return true;
                }
                return false;
            },
            Target::Area(a, b) if !self.inside(a.row, a.column, b.row, b.column) => {
                self.trim_side(a, b);
                return true;
            },
            Target::Rows(..) | Target::Columns(..) if self.band.is_some() => return true,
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
        let context = steps[0].0.context;
        // An unqualified expression on a different sheet cannot address
        // the edit. For unsupported syntax, also check quoted and 3-D names.
        let remote = local == Some(false) && context.is_some() && !steps[0].1.strict;
        if remote && !input.contains('!') {
            return Ok(None);
        }
        // Bound the expression tree, including flat binary chains.
        let large = input.len() > 8192
            || input
                .bytes()
                .filter(|b| b"+-*/&^%=<>:,() ".contains(b))
                .count()
                > 512;
        let Some(mut expr) = (!large).then(|| text::parse(input).ok()).flatten() else {
            if remote
                && let Some(ctx) = context
                && !crate::raw::formula::depends_on_sheet(input, sheet, ctx.index, &ctx.catalog)
            {
                return Ok(None);
            }
            return Err(invalid);
        };
        let mut changed = false;
        let mut blocked = false;
        let mut ambiguous = None;
        expr.walk_mut(&mut |expr| {
            let Expr::Reference(reference) = expr else {
                return;
            };
            if let SheetScope::Span(a, b) = &reference.scope
                && let Some(ctx) = context
            {
                let known = |name: &str| {
                    ctx.catalog
                        .iter()
                        .any(|s| crate::sheet::equivalent(s, name))
                };
                // A span cannot have one new address on only one sheet.
                // Test the operand itself before refusing an unrelated cut.
                let includes = super::markup::references_sheet(
                    &reference.scope,
                    &ctx.book.inner.sheets,
                    ctx.index,
                );
                blocked |= !known(a)
                    || !known(b)
                    || includes
                        && steps.iter().any(|(shift, offset)| {
                            let mut probe = reference.target;
                            offset.rule.is_some()
                                || !shift.adjust(&mut probe)
                                || probe != reference.target
                        });
                return;
            }
            // A relative defined name denotes an offset at its caller, not a
            // fixed cell on the sheet. Excel retains mixed offsets as well.
            if steps[0].1.defined && steps[0].0.is_cut() {
                let absolute = |c: CellRef| c.row_absolute && c.column_absolute;
                if !match reference.target {
                    Target::Cell(c) => absolute(c),
                    Target::Area(a, b) => absolute(a) && absolute(b),
                    Target::Rows(a, b) => a.row_absolute && b.row_absolute,
                    Target::Columns(a, b) => a.column_absolute && b.column_absolute,
                    Target::Error => false,
                } {
                    return;
                }
            }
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
                    ambiguous =
                        Some("ambiguous relative data validation formula across multiple areas");
                    return;
                }
                if let Some(rule) = offset.rule
                    && !shift.uniform(rule, reference.target, adjusted, applies)
                {
                    ambiguous = Some(if rule.validation {
                        "cell shift would split a relative data validation"
                    } else {
                        "cell shift would split a relative conditional format"
                    });
                    return;
                }
                let Some(target) = adjusted else {
                    // Excel retains the explicit sheet on broken control links.
                    if (shift.band.is_some() || offset.strict)
                        && matches!(reference.scope, SheetScope::Sheet(_))
                    {
                        reference.target = Target::Error;
                    } else {
                        *expr = Expr::Error(ErrorValue::Ref);
                    }
                    changed = true;
                    return;
                };
                reference.target = target;
            }
            changed |= reference.target != old;
        });
        if let Some(reason) = ambiguous {
            return Err(reason);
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

impl Shift<'_> {
    /// Check that each survivor would evaluate the same relative references
    /// as the rewritten rule. Displacement changes only at the edges of the
    /// cut, or where an operand crosses one of those edges.
    fn uniform(
        self,
        rule: &super::rules::Coverage,
        target: Target,
        dest: Option<Target>,
        local: bool,
    ) -> bool {
        if rule.stationary && !local {
            return true;
        }
        let (r0, c0) = rule.before;
        let (r1, c1) = rule.after;
        let order = self.order();
        let (low, high) = self.bounds().unwrap_or_default();
        let (a, b) = match target {
            Target::Cell(c) => (c, c),
            Target::Area(a, b) => (a, b),
            _ => return true,
        };
        if [a, b].iter().all(|c| c.row_absolute && c.column_absolute) {
            return true;
        }
        let probes = |start: u32, end: u32, vertical: bool| {
            let (lo, hi) = if vertical == self.rows {
                order.map_or((self.at, self.at + self.count), super::order::Order::limits)
            } else {
                (low, high + 1)
            };
            let mut positions = [start; 20];
            let mut count = 2;
            if order.is_some() && vertical != self.rows {
                return positions.into_iter().take(1);
            }
            positions[1] = end;
            for delta in if vertical {
                [0, a.row as i32 - r0, b.row as i32 - r0]
            } else {
                [0, a.column as i32 - c0, b.column as i32 - c0]
            } {
                let (x, y) = (lo as i32 - delta, hi as i32 - delta);
                for n in [x - 1, x, y - 1, y, x + 1, y + 1]
                    .into_iter()
                    .take(if order.is_some() { 6 } else { 4 })
                {
                    positions[count] = n.clamp(start as i32, end as i32) as u32;
                    count += 1;
                }
            }
            positions.into_iter().take(count)
        };
        for &(r, c, s, d) in &rule.parts {
            for row in probes(r, s, true) {
                for col in probes(c, d, false) {
                    let (mut nr, mut nc) = (row, col);
                    if !rule.stationary && self.inside(row, col, row, col) {
                        let axis = if self.rows { &mut nr } else { &mut nc };
                        let Some(n) = self.point(*axis) else { continue };
                        *axis = n;
                    }
                    let mut t = target;
                    let before = (translate(&mut t, (row as i32 - r0, col as i32 - c0))
                        && (!local || self.adjust(&mut t)))
                    .then_some(t);
                    let after = dest.and_then(|mut t| {
                        translate(&mut t, (nr as i32 - r1, nc as i32 - c1)).then_some(t)
                    });
                    if before != after {
                        return false;
                    }
                }
            }
        }
        true
    }
}
