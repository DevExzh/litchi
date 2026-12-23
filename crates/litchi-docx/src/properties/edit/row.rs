//! Direct row dimensions, independent of any table-property exceptions.
use super::{Change, Kind, Refusal, Row, field, layout, single_value};
use crate::properties::{Twips, Width};

pub(super) fn dimensions(
    current: &Row,
    target: &Row,
    strict: bool,
    changes: &mut Vec<Change>,
) -> Result<(), Refusal> {
    super::conditional(
        changes,
        current.conditional_style,
        target.conditional_style,
        strict,
    )?;
    for (name, old, new) in [
        ("gridBefore", current.grid_before, &target.grid_before),
        ("gridAfter", current.grid_after, &target.grid_after),
    ] {
        field(changes, name, &old, new, |n| {
            Ok(single_value(Kind::Integer, n.to_string()))
        })?;
    }
    for (name, old, new) in [
        ("wBefore", current.width_before, &target.width_before),
        ("wAfter", current.width_after, &target.width_after),
    ] {
        field(changes, name, &old, new, |w| {
            if matches!(w, Width::Percent(..0) | Width::Twips(Twips(..0))) {
                return Err(Refusal::InvalidPropertyValue);
            }
            Ok(layout::width_plan(*w, strict))
        })?;
    }
    Ok(())
}
