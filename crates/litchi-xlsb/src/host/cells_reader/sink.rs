//! Storage policies for the worksheet walker. Neither sink dispatches on
//! BIFF12 record types or controls worksheet parsing.

use std::ops::ControlFlow;

use super::payload::{Scalar, shared_value};
use crate::binary_index::CellOffset;
use crate::formula::{FormulaStreams, Group, ParsedFormula};
use crate::package::cell::{Cell, CellHeader, CheckedFormula};
use crate::package::error::Result;
use crate::package::formula::Context;
use crate::package::shared_strings::SharedString;
use crate::raw::Limits;
use std::sync::Arc;

pub(crate) trait FormulaContext {
    fn get(&self) -> Result<&Context>;
}

impl FormulaContext for Context {
    fn get(&self) -> Result<&Context> {
        Ok(self)
    }
}

/// Formula storage survives lookahead only when a sink needs the wire bytes.
pub(crate) trait CellSink {
    type Break;
    type Formula;
    const KEEP_ROWS: bool;

    fn scalar(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        value: Scalar,
    ) -> Result<ControlFlow<Self::Break>>;
    fn shared(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        index: u32,
        strings: &[SharedString],
        limits: Limits,
    ) -> Result<ControlFlow<Self::Break>>;
    fn rich(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        value: SharedString,
    ) -> Result<ControlFlow<Self::Break>>;
    fn retain(streams: FormulaStreams<'_>) -> Self::Formula;
    fn formula(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        cached: Scalar,
        original: Self::Formula,
        flags: u16,
        group: Option<Arc<Group>>,
        checked: CheckedFormula,
    ) -> Result<ControlFlow<Self::Break>>;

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

pub(crate) trait FullCells {
    type Stop;
    fn cell(&mut self, at: CellOffset, cell: Cell) -> Result<ControlFlow<Self::Stop>>;
    fn target(&mut self) -> Option<&mut crate::sheet::Worksheet> {
        None
    }
}

impl<T: FullCells> CellSink for T {
    type Break = T::Stop;
    type Formula = ParsedFormula;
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

    fn rich(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        value: SharedString,
    ) -> Result<ControlFlow<Self::Break>> {
        self.cell(at, Cell::new_rich_string(at.row, header, value))
    }

    fn retain(streams: FormulaStreams<'_>) -> ParsedFormula {
        streams.into_owned()
    }

    fn formula(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        cached: Scalar,
        original: ParsedFormula,
        flags: u16,
        group: Option<Arc<Group>>,
        checked: CheckedFormula,
    ) -> Result<ControlFlow<Self::Break>> {
        self.cell(
            at,
            Cell::checked_formula(
                at.row,
                header,
                cached.into(),
                original,
                flags,
                group,
                checked,
            ),
        )
    }

    fn worksheet(&mut self) -> Option<&mut crate::sheet::Worksheet> {
        self.target()
    }
}

impl FullCells for crate::sheet::Worksheet {
    type Stop = std::convert::Infallible;

    fn cell(&mut self, _at: CellOffset, cell: Cell) -> Result<ControlFlow<Self::Stop>> {
        self.add_cell(cell);
        Ok(ControlFlow::Continue(()))
    }

    fn target(&mut self) -> Option<&mut crate::sheet::Worksheet> {
        Some(self)
    }
}

/// Stop the same walk after a single cell for the bounded cursor.
pub(super) struct NextCell;

impl FullCells for NextCell {
    type Stop = Cell;
    fn cell(&mut self, _at: CellOffset, cell: Cell) -> Result<ControlFlow<Cell>> {
        Ok(ControlFlow::Break(cell))
    }
}
