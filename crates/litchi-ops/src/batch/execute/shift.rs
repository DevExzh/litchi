//! Cell removal with a direction on a worksheet.

use super::{BatchItem, Edit, Result};

pub(super) fn shift(edit: &mut Edit, item: &BatchItem<'_>, props: &crate::Props<'_>) -> Result<()> {
    use super::{Code, Error, PathArg, fields, invalid, required};
    item.validate()?;
    fields(item, &["path", "props"])?;
    let path = PathArg::parse(required(item.path.as_deref(), "remove requires path")?)?;
    let [(key, value)] = props.as_slice() else {
        return Err(invalid(
            "XLSX cell removal accepts only one shift direction",
        ));
    };
    if !key.as_str().eq_ignore_ascii_case("shift") {
        return Err(
            invalid("XLSX cell removal accepts only shift").with_property_wire(key.as_str())
        );
    }
    let up = match value.as_text() {
        Some(v) if v.eq_ignore_ascii_case("up") => true,
        Some(v) if v.eq_ignore_ascii_case("left") => false,
        _ => {
            return Err(Error::new(Code::InvalidValue, "shift must be left or up")
                .with_property_wire(key.as_str()));
        },
    };
    edit.shift_cells(path, up)?;
    Ok(())
}
