//! The wire flag hides the arrow when set. inCellDropdown uses the opposite polarity.
use super::{Arg, Code, Operation, Props, Result, ValidationKey, Xls, admit, error, features};

pub(super) fn admit_fields(
    file: &Xls,
    sheet: usize,
    props: &Props<'_>,
    operation: Operation,
) -> Result<Vec<(ValidationKey, &'static str, Arg)>> {
    let admitted = admit(&features::VALIDATION_TABLE, operation, props)?;
    if let Some((wire, _)) = props
        .iter()
        .find(|(key, _)| key.eq_ignore_ascii_case("showDropDown"))
    {
        if let Some(handle) = super::super::owner::SheetHandle::at(file, sheet)?
            && handle.eager_worksheet()?.protection().is_protected()
        {
            return Err(error(
                Code::UnsupportedProperty,
                "the worksheet protects the validation dropdown",
            )
            .with_property_wire(wire.as_str()));
        }
        let flag = |key| admitted.iter().find(|e| e.0 == key).map(|e| e.2.flag());
        if let Some(visible) = flag(ValidationKey::InCellDropdown)
            && flag(ValidationKey::ShowDropDown) == Some(visible)
        {
            return Err(error(
                Code::UnsupportedProperty,
                "showDropDown must be the inverse of inCellDropdown",
            )
            .with_property_wire(wire.as_str()));
        }
    }
    Ok(admitted)
}
