//! Serialize the row and cell conditional region mask with matching named flags.
use super::{Change, Kind, Refusal, field, leaf, optional, value};
use crate::properties::{ConditionalStyle, conditional::FLAGS};

pub(super) fn conditional(
    changes: &mut Vec<Change>,
    current: Option<ConditionalStyle>,
    target: Option<ConditionalStyle>,
    strict: bool,
) -> Result<(), Refusal> {
    field(changes, "cnfStyle", &current, &target, |style| {
        let mask = style.mask();
        let mut plan = leaf([optional(
            "val",
            Kind::Exact,
            (!strict).then(|| format!("{mask:012b}")),
        )]);
        for (i, name) in FLAGS.iter().enumerate() {
            let bit = (mask >> (11 - i)) & 1;
            plan.attributes
                .push(value(name, Kind::OnOff, bit.to_string()));
        }
        Ok(plan)
    })
}
