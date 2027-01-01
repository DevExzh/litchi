//! Conditional formats and validations share an anchor across all of their
//! formulas. Extension rules put the range *after* the formulas.

use super::{
    Change, GridResult, INVALID, Shift,
    body::{Edits, RangeKind},
};
use std::ops::Range;

type Cell = (i32, i32);

#[derive(Default)]
pub(super) struct Origins {
    first: Option<Cell>,
    corner: Cell,
}

impl Origins {
    pub(super) fn include(&mut self, row: u32, column: u32) {
        let cell = (row as i32, column as i32);
        self.corner = if self.first.is_none() {
            self.first = Some(cell);
            cell
        } else {
            (self.corner.0.min(cell.0), self.corner.1.min(cell.1))
        };
    }

    // A moving strip can overtake the other strips. Find the bounding
    // corner in the new grid first, then map it back to the original.
    pub(super) fn rebase(&mut self, shift: Shift<'_>) {
        let Some(first) = &mut self.first else { return };
        for (r, c) in [first, &mut self.corner] {
            if shift.inside(*r as u32, *c as u32, *r as u32, *c as u32) {
                let axis = if shift.rows { r } else { c };
                if let Some(mut order) = shift.order() {
                    std::mem::swap(&mut order.from, &mut order.to);
                    *axis = order.point(*axis as u32) as i32;
                } else if *axis >= shift.at as i32 {
                    *axis += shift.count as i32;
                }
            }
        }
    }

    pub(super) fn offsets(self, after: Self) -> Offsets<'static> {
        let difference = |a: Cell, b: Cell| (b.0 - a.0, b.1 - a.1);
        match (self.first, after.first) {
            (Some(a), Some(b)) => Offsets {
                corner: difference(self.corner, after.corner),
                first: difference(a, b),
                ..Offsets::default()
            },
            _ => Offsets::default(),
        }
    }
}

#[derive(Clone, Copy, Default)]
pub(super) struct Offsets<'a> {
    pub rule: Option<&'a Coverage>,
    pub corner: Cell,
    pub first: Cell,
    pub defined: bool,
    pub strict: bool,
}

pub(super) struct Coverage {
    pub before: Cell,
    pub after: Cell,
    pub parts: Vec<(u32, u32, u32, u32)>,
    pub validation: bool,
    pub stationary: bool,
}

impl Coverage {
    fn new(old: &str, new: Option<&str>, validation: bool) -> GridResult<Self> {
        let mut before = Origins::default();
        let mut after = Origins::default();
        let mut parts = Vec::new();
        for range in old.split_ascii_whitespace() {
            let part = litchi_sheet::formula::text::parse_range(range).ok_or(INVALID)?;
            before.include(part.0, part.1);
            parts.push(part);
        }
        for range in new.unwrap_or_default().split_ascii_whitespace() {
            let (r, c, ..) = litchi_sheet::formula::text::parse_range(range).ok_or(INVALID)?;
            after.include(r, c);
        }
        if parts.is_empty() {
            return Err("missing rule range");
        }
        Ok(Self {
            before: before.corner,
            after: if new.is_some() {
                after.corner
            } else {
                before.corner
            },
            stationary: new.is_none(),
            parts,
            validation,
        })
    }
}

pub(super) struct Rule {
    pub validation: bool,
    pub start: usize,
    pub area: Range<usize>,
    pub formulas: Vec<Range<usize>>,
}

impl Rule {
    pub(super) fn finish(
        self,
        xml: &str,
        end: usize,
        shift: Shift<'_>,
        sheet: &str,
        change: Option<Change<'_>>,
        edits: &mut Edits,
    ) -> GridResult<bool> {
        let area = xml.get(self.area.clone()).ok_or(INVALID)?;
        // Other sheets keep every cell of the original rule, even at
        // coordinates that would be removed on the edited sheet.
        if change.is_none() {
            if !self
                .formulas
                .iter()
                .any(|r| xml[r.clone()].contains(['!', '&']))
            {
                return Ok(true);
            }
            if !shift.live.is_empty() {
                return Err("worksheet metadata needs individual shifts");
            }
            let coverage = Coverage::new(area, None, self.validation)?;
            let step = [(
                shift,
                Offsets {
                    rule: Some(&coverage),
                    ..Offsets::default()
                },
            )];
            for range in self.formulas {
                edits.formula(xml, range, &step, sheet, Some(false))?;
            }
            return Ok(true);
        }
        if area.trim().is_empty() {
            return Err("missing rule range");
        }
        let strips;
        let area = if shift.band.is_some() {
            strips = shift.split(area, true)?;
            &strips
        } else {
            area
        };
        let (new, delta) = shift.ranges(
            area,
            if shift.order().is_some() || shift.insert {
                RangeKind::Coverage
            } else {
                RangeKind::Reference
            },
        )?;
        let coverage = if shift.context.is_some() && !self.formulas.is_empty() && !new.is_empty() {
            Some(Coverage::new(area, Some(&new), self.validation)?)
        } else {
            None
        };
        let mut steps = Vec::new();
        // A previous cut may remove a reference before the anchor moves.
        // Check intermediate validation origins even if the last cut drops
        // the entire rule, so a grouped edit has the same failing item.
        if let Some(Change::DeleteLines { positions, .. }) = change
            && !self.formulas.is_empty()
            && (delta.corner != (0, 0)
                || (self.validation && (delta.first != (0, 0) || new.is_empty())))
        {
            let mut current = area.to_owned();
            for &at in positions {
                let step = Shift {
                    at,
                    count: 1,
                    live: &[],
                    ..shift
                };
                let (next, offset) = step.ranges(&current, RangeKind::Reference)?;
                if next.is_empty() {
                    break;
                }
                current = next;
                steps.push((step, offset));
            }
        } else if !new.is_empty() {
            steps.push((
                shift,
                Offsets {
                    rule: coverage.as_ref(),
                    ..delta
                },
            ));
        }
        if !self.validation || shift.context.is_some() {
            for (_, offset) in &mut steps {
                offset.first = offset.corner;
            }
        }
        let checkpoint = edits.0.len();
        if !steps.is_empty() {
            for range in self.formulas {
                edits.formula(xml, range, &steps, sheet, Some(true))?;
            }
        }
        if new.is_empty() {
            edits.0.truncate(checkpoint);
            edits.remove(self.start..end);
            return Ok(false);
        }
        edits.replace(xml, self.area, new);
        Ok(true)
    }
}
