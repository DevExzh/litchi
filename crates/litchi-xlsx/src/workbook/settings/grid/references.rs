//! The same interval transformation applies to absolute and relative references.
//! A partly deleted area contracts to its surviving cells.

use super::{Change, GridResult, INVALID, Shift};
use litchi_sheet::Rect;
use litchi_sheet::formula::{CellRef, ErrorValue, Expr, SheetScope, Target, text};

pub(super) type Step<'a> = (Shift<'a>, super::rules::Offsets);

impl Shift<'_> {
    pub(super) fn interval(self, a: u32, b: u32) -> Option<(u32, u32)> {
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
            // A relative defined name denotes an offset at its caller, not a
            // fixed cell on the sheet. Excel retains mixed offsets as well.
            if steps[0].1.defined && steps[0].0.band.is_some() {
                let absolute = |c: CellRef| c.row_absolute && c.column_absolute;
                if !match reference.target {
                    Target::Cell(c) => absolute(c),
                    Target::Area(a, b) => absolute(a) && absolute(b),
                    _ => false,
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
                    ambiguous = true;
                    return;
                }
                let Some(target) = adjusted else {
                    if shift.band.is_some() && matches!(reference.scope, SheetScope::Sheet(_)) {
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

impl Shift<'_> {
    /// Check that each survivor would evaluate the same relative references
    /// as the rewritten rule. Displacement changes only at the edges of the
    /// cut, or where an operand crosses one of those edges.
    pub(super) fn uniform(
        self,
        old: &str,
        new: &str,
        sheet: &str,
        input: &str,
        output: &str,
    ) -> GridResult<bool> {
        let parse = |s: &str| {
            let expr = text::parse(&quick_xml::escape::unescape(s).map_err(|_| INVALID)?)
                .map_err(|_| INVALID)?;
            let mut refs = Vec::new();
            expr.walk(&mut |e| {
                if let Expr::Reference(r) = e {
                    refs.push((
                        r.target,
                        match &r.scope {
                            SheetScope::Local => true,
                            SheetScope::Sheet(s) => crate::sheet::equivalent(s, sheet),
                            _ => false,
                        },
                    ));
                }
            });
            Ok::<_, &'static str>(refs)
        };
        let refs = parse(input)?;
        if refs.is_empty() {
            return Ok(true);
        }
        let mapped = parse(output)?;
        let areas = |s: &str| {
            s.split_ascii_whitespace()
                .map(|s| text::parse_range(s).ok_or(INVALID))
                .collect::<GridResult<Vec<_>>>()
        };
        let parts = areas(old)?;
        let corner = |areas: &[(u32, u32, u32, u32)]| {
            areas
                .iter()
                .fold((i32::MAX, i32::MAX), |(a, b), &(r, c, ..)| {
                    (a.min(r as i32), b.min(c as i32))
                })
        };
        let (r0, c0) = corner(&parts);
        let (r1, c1) = corner(&areas(new)?);
        let (low, high) = self.bounds().ok_or(INVALID)?;
        for (i, (target, local)) in refs.into_iter().enumerate() {
            let cell = match target {
                Target::Cell(c) => c,
                _ => continue,
            };
            if cell.row_absolute && cell.column_absolute {
                continue;
            }
            let Some(&(dest, _)) = mapped.get(i) else {
                return Ok(false);
            };
            let probes = |a: u32, b: u32, vertical: bool, delta: i32| {
                let (lo, hi) = if vertical == self.rows {
                    (self.at, self.at + self.count)
                } else {
                    (low, high + 1)
                };
                let clip = |n: i32| (n.clamp(a as i32, b as i32)) as u32;
                let (x, y) = (lo as i32 - delta, hi as i32 - delta);
                [
                    a,
                    b,
                    lo.clamp(a, b),
                    hi.clamp(a, b),
                    clip(x - 1),
                    clip(x),
                    clip(y - 1),
                    clip(y),
                ]
            };
            for &(r, c, s, d) in &parts {
                for row in probes(r, s, true, cell.row as i32 - r0) {
                    for col in probes(c, d, false, cell.column as i32 - c0) {
                        let (mut nr, mut nc) = (row, col);
                        if self.inside(row, col, row, col) {
                            let axis = if self.rows { &mut nr } else { &mut nc };
                            let Some(n) = self.point(*axis) else { continue };
                            *axis = n;
                        }
                        let (mut before, mut after) = (target, dest);
                        if !translate(&mut before, (row as i32 - r0, col as i32 - c0))
                            || (local && !self.adjust(&mut before))
                            || !translate(&mut after, (nr as i32 - r1, nc as i32 - c1))
                            || before != after
                        {
                            return Ok(false);
                        }
                    }
                }
            }
        }
        Ok(true)
    }
}
