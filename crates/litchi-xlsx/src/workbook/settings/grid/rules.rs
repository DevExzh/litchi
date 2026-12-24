//! Conditional formats and validations share an anchor across all of their
//! formulas. Extension rules put the range *after* the formulas.

use super::{Change, GridResult, INVALID, Shift, body::Edits};
use std::ops::Range;

pub(super) struct Rule {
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
        let (new, delta) = shift.ranges(area, false)?;
        if new.is_empty() {
            edits.push((self.start..end, String::new()));
            return Ok(false);
        }
        if area != new {
            edits.push((self.area, new));
        }
        // A prior cut can delete the operand *before* a subsequent cut
        // moves the anchor. Only such rules need the individual steps.
        let mut steps = Vec::new();
        if let Some(Change::DeleteLines { positions, .. }) = change
            && delta != (0, 0)
            && !self.formulas.is_empty()
        {
            let mut current = area.to_owned();
            for &at in positions {
                let step = Shift {
                    at,
                    count: 1,
                    live: &[],
                    ..shift
                };
                let (next, offset) = step.ranges(&current, false)?;
                current = next;
                steps.push((step, offset));
            }
        } else {
            steps.push((shift, delta));
        }
        for range in self.formulas {
            edits.formula(xml, range, &steps, sheet, Some(true))?;
        }
        Ok(true)
    }
}
