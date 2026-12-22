//! Excel cell insertion addresses shared by XLSX and XLSB.

use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::placement::Placement;
use crate::props::{PropValue, Props};
use litchi_core::selector::{CellRef, Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_sheet::Cell as Address;

/// An omitted address outside a cell parent selects the row's first free slot.
pub(crate) fn resolve(
    format: FileFormat,
    reference: Option<Address>,
    parent: Option<Address>,
    row: Option<u32>,
) -> Result<Option<Address>> {
    if let Some(at) = reference {
        if parent.is_some_and(|cell| cell != at) {
            return Err(disagree(
                format,
                "`ref` names another cell than the parent path",
            ));
        }
        if row.is_some_and(|row| row != at.row().get()) {
            return Err(disagree(
                format,
                "`ref` names a cell in another row than the parent",
            ));
        }
    }
    Ok(reference.or(parent))
}

fn disagree(format: FileFormat, message: &'static str) -> Error {
    Error::new(Code::InvalidArgument, message)
        .with_property_wire("ref")
        .with_format(format)
}

/// `ref` (or `address`) and the other properties.
pub(crate) fn split_ref<'a>(
    format: FileFormat,
    node: &'a NewNode<'_>,
) -> Result<(Option<Address>, Props<'a>)> {
    if matches!(node.placement(), Some(Placement::Position(_))) {
        return Err(
            Error::new(Code::InvalidArgument, "a cell cannot be placed by index")
                .with_format(format)
                .with_suggestion("use `ref` or a cell path to specify the address"),
        );
    }
    let mut reference = None;
    let mut rest = Props::new();
    for (key, value) in node.props().iter() {
        if key.as_str().eq_ignore_ascii_case("ref") || key.as_str().eq_ignore_ascii_case("address")
        {
            if reference.is_some() {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "the cell address was given more than once",
                )
                .with_property_wire("ref")
                .with_format(format));
            }
            let PropValue::Text(text) = value else {
                return Err(bad_ref(format));
            };
            let cell = CellRef::parse(text.trim()).ok_or_else(|| bad_ref(format))?;
            reference = Some(Address::at(cell.row(), cell.column()).map_err(|_| bad_ref(format))?);
            continue;
        }
        rest.push(key.reborrow(), value.reborrow());
    }
    Ok((reference, rest))
}

fn bad_ref(format: FileFormat) -> Error {
    Error::new(Code::InvalidValue, "ref is one A1 cell reference, e.g. B2")
        .with_property_wire("ref")
        .with_format(format)
}

pub(crate) fn cell_path(sheet: usize, at: Address) -> Path<'static> {
    Path::from_steps([
        Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
        Step::new(at.a1()),
    ])
}
