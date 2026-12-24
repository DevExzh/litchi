//! Conditional formats and validations share an anchor across all of their
//! formulas. Extension rules put the range *after* the formulas.

use super::{GridResult, INVALID, Shift, body::Edits};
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
        for range in self.formulas {
            edits.formula(xml, range, shift, sheet, Some(true), delta)?;
        }
        Ok(true)
    }
}
