//! Storage policies for the worksheet walker. Neither sink dispatches on
//! BIFF12 record types or controls worksheet parsing.

use std::ops::ControlFlow;

use super::payload::{Scalar, shared_value};
use crate::binary_index::CellOffset;
use crate::package::cell::{Cell, CellHeader};
use crate::package::error::Result;
use crate::package::formula::Context;
use crate::package::shared_strings::SharedString;
use crate::raw::Limits;

pub(crate) trait FormulaContext {
    fn get(&self) -> Result<&Context>;
}

impl FormulaContext for Context {
    fn get(&self) -> Result<&Context> {
        Ok(self)
    }
}

/// The default storage policy keeps complete cells. A scalar sink can
/// instead hold the compact scalar and defer expanding a shared string.
pub(crate) trait CellSink {
    type Break;
    const KEEP_ROWS: bool = true;

    fn scalar(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        value: Scalar,
    ) -> Result<ControlFlow<Self::Break>> {
        self.cell(at, Cell::new_styled(at.row, header, value.into()))
    }

    fn shared(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        index: u32,
        strings: &[SharedString],
        limits: Limits,
    ) -> Result<ControlFlow<Self::Break>> {
        let value = shared_value(strings, index, limits)?;
        self.cell(
            at,
            Cell::new_styled(at.row, header, value).with_string_index(index),
        )
    }

    fn cell(&mut self, at: CellOffset, cell: Cell) -> Result<ControlFlow<Self::Break>>;

    fn finish_row(
        &mut self,
        _strings: &[SharedString],
        _limits: Limits,
    ) -> Result<ControlFlow<Self::Break>> {
        Ok(ControlFlow::Continue(()))
    }

    fn worksheet(&mut self) -> Option<&mut crate::sheet::Worksheet> {
        None
    }
}

impl CellSink for crate::sheet::Worksheet {
    type Break = std::convert::Infallible;

    fn cell(&mut self, _at: CellOffset, cell: Cell) -> Result<ControlFlow<Self::Break>> {
        self.add_cell(cell);
        Ok(ControlFlow::Continue(()))
    }

    fn worksheet(&mut self) -> Option<&mut crate::sheet::Worksheet> {
        Some(self)
    }
}

/// Stop the same walk after a single cell for the bounded cursor.
pub(super) struct NextCell;

impl CellSink for NextCell {
    type Break = Cell;
    fn cell(&mut self, _at: CellOffset, cell: Cell) -> Result<ControlFlow<Cell>> {
        Ok(ControlFlow::Break(cell))
    }
}
