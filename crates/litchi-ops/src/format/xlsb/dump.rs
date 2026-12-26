//! Select cell style properties that a fresh XLSB workbook can replay.

use super::{
    Node,
    node::{CellState, Item},
};
use crate::error::Result;
use crate::node::{Prop, Value};
use crate::{Key, Props};

impl Node<'_> {
    pub(crate) fn dump_omits_tables(&self) -> bool {
        let Item::Sheet(sheet) = self.item() else {
            return false;
        };
        sheet.handle.has_tables()
    }

    pub(crate) fn dump_omits_pivots(&self) -> bool {
        use super::node::SheetHandle;
        let Item::Sheet(sheet) = self.item() else {
            return false;
        };
        match &sheet.handle {
            SheetHandle::Source { sheet, .. } => sheet.has_pivot_tables(),
            SheetHandle::Eager { .. } => sheet.handle.eager().is_ok_and(|book| {
                book.pivot_views()
                    .iter()
                    .any(|v| v.sheet_index() == sheet.handle.position().get())
            }),
        }
    }

    pub(crate) fn omit_dump_property(
        &self,
        prop: &Prop<'_>,
        props: &Props<'_>,
        dropped: &mut Vec<&'static str>,
        omitted_default_lock: &mut bool,
        omitted_number_format: &mut bool,
    ) -> Result<bool> {
        let key = prop.key();
        // Repeating the workbook defaults on each value would split a
        // scalar batch into a separate workbook edit for every cell.
        match (key, prop.value()) {
            ("alignment.horizontal", Value::Token("general"))
            | ("alignment.vertical", Value::Token("bottom"))
            | ("protection.locked", Value::Bool(false)) => return Ok(true),
            ("protection.locked", _) => {
                // The format iterator has already checked the source and
                // pinned this cell. Read its header from the same grid.
                let Item::Cell(cell) = self.item() else {
                    return Ok(false);
                };
                let default_xf =
                    matches!(cell.state()?, CellState::Stored(record) if record.style_id() == 0);
                *omitted_default_lock |= default_xf;
                return Ok(default_xf);
            },
            ("numberformat", Value::Text(code))
                if litchi_xlsb::cell_values::validate_number_format(code).is_err() =>
            {
                *omitted_number_format = true;
                return Ok(true);
            },
            // A partial source style may lack a writable line or pattern.
            ("border.diagonalUp" | "border.diagonalDown", _)
                if props.get(Key::wire("border.diagonal")).is_none() => {},
            ("fillBg", _) if props.get(Key::wire("fillPattern")).is_none() => {},
            _ => return Ok(false),
        }
        dropped.push(key);
        Ok(true)
    }
}
