//! Excel cell deletion accepts one direction on a cell or range.
use super::{BatchItem, Edit, FileFormat, Result};

pub(super) fn remove(
    format: FileFormat,
    edit: &mut Edit,
    item: &BatchItem<'_>,
    props: &crate::Props<'_>,
) -> Result<()> {
    use super::{Code, Error, PathArg, fields, invalid, required};
    item.validate()?;
    fields(item, &["path", "props"])?;
    let path = PathArg::parse(required(item.path.as_deref(), "remove requires path")?)?;
    if format == FileFormat::Xlsx
        && let Some((key, _)) = props.iter().find(|(k, _)| !k.eq_ignore_ascii_case("shift"))
    {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "XLSX cell removal accepts only shift",
        )
        .with_format(format)
        .with_property_wire(key.as_str()));
    }
    let [(key, value)] = props.as_slice() else {
        return Err(invalid(if format == FileFormat::Xls {
            "XLS cell removal accepts only one shift direction"
        } else {
            "XLSX cell removal accepts only one shift direction"
        }));
    };
    if !key.as_str().eq_ignore_ascii_case("shift") {
        return Err(invalid("XLS cell removal accepts only shift").with_property_wire(key.as_str()));
    }
    let up = match value.as_text() {
        Some(v) if v.eq_ignore_ascii_case("up") => true,
        Some(v) if v.eq_ignore_ascii_case("left") => false,
        _ => {
            return Err(Error::new(Code::InvalidValue, "shift must be left or up")
                .with_property_wire(key.as_str()));
        },
    };
    match format {
        #[cfg(feature = "xls")]
        FileFormat::Xls => edit.shift_xls_cells(path, up, key.as_str()),
        #[cfg(feature = "xlsx")]
        FileFormat::Xlsx => edit.shift_cells(path, up).map_err(|error| {
            if error.code() == Code::UnsupportedProperty {
                error.with_property_wire(key.as_str())
            } else {
                error
            }
        }),
        _ => Err(super::pending("shift requires a spreadsheet")),
    }
}
