//! Row-major scalar storage for the shared worksheet record walker.

use std::ops::ControlFlow;

use super::{CellValue, Error, Result};
use crate::binary_index::{CellOffset, MAX_COLUMN_INDEX};
use crate::formula::{FormulaStreams, Group};
use crate::package::cell::{CellHeader, CheckedFormula};
use crate::package::cells_reader::{CellSink, Scalar, shared_value};
use crate::package::shared_strings::SharedString;
use crate::raw::Limits;
use std::sync::Arc;

/// Defer SST expansion until delivery. Repeated references to a long string
/// must not multiply the memory held by a single row.
enum Value {
    Scalar(Scalar),
    Shared(u32),
}

#[derive(Default)]
struct Row {
    cells: Vec<(CellOffset, Value)>,
    unordered: bool,
}

impl Row {
    #[inline(always)]
    fn push(&mut self, offset: CellOffset, value: Value) -> Result<()> {
        // The checked view of the complete grid ends at XFD.
        if offset.column > MAX_COLUMN_INDEX {
            return Ok(());
        }
        if self
            .cells
            .last()
            .is_some_and(|(prev, _)| prev.column >= offset.column)
        {
            self.unordered = true;
        }
        self.cells
            .try_reserve(1)
            .map_err(|source| Error::Allocation {
                resource: "worksheet scalar row",
                source,
            })?;
        self.cells.push((offset, value));
        Ok(())
    }

    fn flush<B>(
        &mut self,
        visit: &mut impl FnMut(CellOffset, Value) -> Result<ControlFlow<B>>,
    ) -> Result<ControlFlow<B>> {
        if self.unordered {
            // The grid inserts into a coordinate map. For equal columns the
            // last record wins, including an explicit blank.
            self.cells
                .sort_unstable_by_key(|(at, _)| (at.column, std::cmp::Reverse(at.offset)));
            self.cells.dedup_by_key(|(at, _)| at.column);
            self.unordered = false;
        }
        for (offset, value) in self.cells.drain(..) {
            if let ControlFlow::Break(result) = visit(offset, value)? {
                return Ok(ControlFlow::Break(result));
            }
        }
        Ok(ControlFlow::Continue(()))
    }
}

pub(super) struct Values<F> {
    row: Row,
    visit: F,
}

impl<F> Values<F> {
    pub(super) fn new(visit: F) -> Self {
        Self {
            row: Row::default(),
            visit,
        }
    }
}

impl<B, F: FnMut(CellOffset, CellValue) -> ControlFlow<B>> CellSink for Values<F> {
    type Break = B;
    type Formula = ();
    const KEEP_ROWS: bool = false;

    #[inline(always)]
    fn scalar(
        &mut self,
        at: CellOffset,
        _header: CellHeader,
        value: Scalar,
    ) -> Result<ControlFlow<B>> {
        self.row.push(at, Value::Scalar(value))?;
        Ok(ControlFlow::Continue(()))
    }

    #[inline(always)]
    fn shared(
        &mut self,
        at: CellOffset,
        _header: CellHeader,
        index: u32,
        _strings: &[SharedString],
        _limits: Limits,
    ) -> Result<ControlFlow<B>> {
        self.row.push(at, Value::Shared(index))?;
        Ok(ControlFlow::Continue(()))
    }

    fn rich(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        value: SharedString,
    ) -> Result<ControlFlow<B>> {
        self.scalar(at, header, Scalar::String(value.text))
    }

    fn retain(_streams: FormulaStreams<'_>) {}

    fn formula(
        &mut self,
        at: CellOffset,
        header: CellHeader,
        cached: Scalar,
        _original: (),
        _flags: u16,
        _group: Option<Arc<Group>>,
        _checked: CheckedFormula,
    ) -> Result<ControlFlow<B>> {
        self.scalar(at, header, cached)
    }

    fn finish_row(&mut self, strings: &[SharedString], limits: Limits) -> Result<ControlFlow<B>> {
        self.row.flush(&mut |offset, value| {
            let value = match value {
                Value::Scalar(value) => value.into(),
                Value::Shared(index) => shared_value(strings, index, limits)?,
            };
            Ok((self.visit)(offset, value))
        })
    }
}
