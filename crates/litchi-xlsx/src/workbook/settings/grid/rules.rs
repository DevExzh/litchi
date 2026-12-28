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
                if *axis >= shift.at as i32 {
                    *axis += shift.count as i32;
                }
            }
        }
    }

    pub(super) fn offsets(self, after: Self) -> Offsets {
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
pub(super) struct Offsets {
    pub corner: Cell,
    pub first: Cell,
    pub defined: bool,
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
        if area.trim().is_empty() {
            return Err("missing rule range");
        }
        let strips;
        let area = if shift.band.is_some() {
            strips = shift.split(area)?;
            &strips
        } else {
            area
        };
        let (new, delta) = shift.ranges(area, RangeKind::Reference)?;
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
            steps.push((shift, delta));
        }
        if !self.validation || shift.band.is_some() {
            for (_, offset) in &mut steps {
                offset.first = offset.corner;
            }
        }
        let checkpoint = edits.0.len();
        if !steps.is_empty() {
            for range in self.formulas {
                let checkpoint = edits.0.len();
                edits.formula(xml, range.clone(), &steps, sheet, Some(true))?;
                if shift.band.is_some() {
                    let original = &xml[range];
                    let result = edits
                        .0
                        .get(checkpoint)
                        .map_or(original, |(_, s)| s.as_str());
                    if !shift.uniform(area, &new, sheet, original, result)? {
                        return Err(if self.validation {
                            "cell shift would split a relative data validation"
                        } else {
                            "cell shift would split a relative conditional format"
                        });
                    }
                }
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
