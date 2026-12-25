//! Which refusals of shape styles name a key that warning mode can skip.
use super::{native_error, request};
use crate::Error;
use crate::format::pptx::spec::{CELL_WRITE_TABLE, Kind, SHAPE_WRITE_TABLE, ShapeKey};
use crate::target::TargetArg;

fn is_style(key: &str) -> bool {
    SHAPE_WRITE_TABLE.lookup(key).is_some_and(|(i, _)| {
        (ShapeKey::Opacity as usize..=ShapeKey::SourceRect as usize).contains(&i)
    })
}

/// Whether the caller's spelling `name` is the shape style `key`.
pub(crate) fn names_style(name: &str, key: &str) -> bool {
    is_style(key)
        && [
            SHAPE_WRITE_TABLE.lookup(name).map(|(_, entry)| entry.spec),
            CELL_WRITE_TABLE.lookup(name).map(|(_, entry)| entry.spec),
        ]
        .iter()
        .any(|spec| spec.is_some_and(|spec| spec.name == key))
}

/// In warning mode a shape style whose value isn't supported can be
/// skipped without discarding the other fields of the shape. A value that
/// is wrong on its own (`invalid`) stays an error on a table cell.
pub(crate) fn style_warning(item: &crate::BatchItem<'_>, key: &str, invalid: bool) -> bool {
    if !is_style(key) {
        return false;
    }
    if let Some(kind) = item.kind.as_deref() {
        return ["shape", "textbox", "title"]
            .iter()
            .any(|s| kind.eq_ignore_ascii_case(s));
    }
    match item
        .path
        .as_deref()
        .and_then(|s| TargetArg::parse(s).ok())
        .as_ref()
        .and_then(request::target_kind)
    {
        Some(Kind::Shape | Kind::Placeholder) => true,
        Some(Kind::Cell) => !invalid,
        _ => false,
    }
}

// Shape-specific refusals identify the assignment that warning mode can remove.
pub(in crate::format::pptx) fn shape_error(source: litchi_pptx::Error) -> Error {
    let key = source.refusal().map(|r| r.operation());
    let err = native_error(source);
    if let Some(k) = key
        && is_style(k)
    {
        err.with_property_wire(k)
    } else {
        err
    }
}
