//! `showDropDown` of a data validation: the stored flag, which hides the
//! in-cell arrow when it is true. `inCellDropdown` is its inverse.

use super::{Arg, Code, Operation, Props, Result, ValidationKey, error, features, native, xlsb};

fn raw_key<'p>(props: &'p Props<'_>) -> Option<&'p str> {
    props
        .iter()
        .map(|(key, _)| key.as_str())
        .find(|key| key.eq_ignore_ascii_case("showDropDown"))
}

pub(super) fn admit(
    operation: Operation,
    props: &Props<'_>,
) -> Result<Vec<(ValidationKey, &'static str, Arg)>> {
    let raw = raw_key(props);
    let admitted =
        super::admit(&features::VALIDATION_TABLE, operation, props).map_err(|err| match raw {
            Some(key) if err.property_wire() == Some("showDropDown") => err.with_property_wire(key),
            _ => err,
        })?;
    let flag = |key| {
        admitted
            .iter()
            .find(|entry| entry.0 == key)
            .map(|entry| entry.2.flag())
    };
    if let Some(key) = raw
        && let Some(visible) = flag(ValidationKey::InCellDropdown)
        && flag(ValidationKey::ShowDropDown) == Some(visible)
    {
        return Err(error(
            Code::UnsupportedProperty,
            "showDropDown must be the inverse of inCellDropdown",
        )
        .with_property_wire(key));
    }
    Ok(admitted)
}

/// A protected worksheet keeps its validation arrows, as in XLSX.
pub(super) fn check(editor: &xlsb::Package, sheet: usize, props: &Props<'_>) -> Result<()> {
    if let Some(key) = raw_key(props)
        && editor
            .workbook()
            .map_err(native)?
            .sheet_features(sheet, xlsb::sheet::FeatureSet::PROTECTION)
            .map_err(native)?
            .protection
            .is_some_and(|protection| protection.locked)
    {
        return Err(error(
            Code::UnsupportedProperty,
            "the worksheet protects the validation dropdown",
        )
        .with_property_wire(key));
    }
    Ok(())
}
