//! Only scalar replacements that leave the other inputs in place can
//! share a best-effort publication. Let the ordinary command handle the rest.
use super::{Action, NativeValue, Plan, Run};

impl Plan {
    pub(crate) fn stored_scalar(&self) -> bool {
        self.target.present && !self.target.formula
    }
}

impl Run {
    pub(crate) fn stage_input(&mut self, mut plan: Plan, index: usize) -> Option<bool> {
        if !plan.stored_scalar() || self.requires_barrier(&plan, &self.limits) {
            return None;
        }
        let cell = self
            .edit
            .source_cell(plan.target.sheet, plan.target.reference)
            .ok()??;
        // Use the native number comparison, including the sign of zero.
        // Text replacements can change the order of the shared strings.
        plan.changed = match (cell.value(), &plan.action) {
            (NativeValue::Number(a), Action::Set(NativeValue::Number(b))) => {
                a.to_bits() != b.to_bits()
            },
            (NativeValue::Boolean(a), Action::Set(NativeValue::Boolean(b))) => a != b,
            _ => return None,
        };
        self.stage(plan, index).ok()
    }
}
