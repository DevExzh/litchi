//! Source-relative sheet ordering for the workbook transaction.

use super::{Edit, Error, Operation, Result, Workbook, apply_sheet_order, push_usize};
use litchi_core::Position;
use std::sync::Arc;

/// The same exchange of neighbours can be a move of either endpoint or a swap.
/// Keep that distinction through patch comparison, serialization and replay.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum Order {
    Permutation(Arc<[usize]>),
    Move { from: usize, to: usize },
}

impl Order {
    pub(super) fn wire_len(&self) -> Option<usize> {
        match self {
            Self::Permutation(order) => order.len().checked_mul(8)?.checked_add(9),
            Self::Move { .. } => Some(17),
        }
    }

    pub(super) fn encode(&self, output: &mut Vec<u8>) -> Result<()> {
        match self {
            Self::Permutation(order) => {
                output.push(8);
                push_usize(output, order.len())?;
                for &position in order.iter() {
                    push_usize(output, position)?;
                }
            },
            Self::Move { from, to } => {
                output.push(13);
                push_usize(output, *from)?;
                push_usize(output, *to)?;
            },
        }
        Ok(())
    }

    pub(super) fn apply(&self, workbook: &mut Workbook) -> Result<bool> {
        match *self {
            Self::Permutation(ref order) => apply_sheet_order(workbook, order, None),
            Self::Move { from, to } => {
                let count = workbook.sheets().len();
                validate_move(count, from, to)?;
                let mut order = Vec::new();
                order
                    .try_reserve_exact(count)
                    .map_err(|source| Error::Allocation {
                        resource: "XLSB sheet move permutation",
                        source,
                    })?;
                order.extend(0..count);
                order.remove(from);
                order.insert(to, from);
                apply_sheet_order(workbook, &order, Some(from))
            },
        }
    }
}

fn validate_move(count: usize, from: usize, to: usize) -> Result<()> {
    if from >= count || to >= count {
        return Err(Error::InvalidFormat(
            "sheet move is outside the workbook catalog",
        ));
    }
    Ok(())
}

impl Edit {
    /// Move one tab to a final zero-based position in the complete sheet catalog.
    ///
    /// Both positions refer to the source catalog. This replaces any previous
    /// staged order. When an endpoint crosses the other end of a 3-D range,
    /// the next tab inside the range becomes the boundary.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid position or an incompatible staged edit.
    pub fn move_sheet(&mut self, from: Position, to: Position) -> Result<bool> {
        self.ensure_prepared()?;
        let (from, to) = (from.get(), to.get());
        validate_move(self.catalog()?.len(), from, to)?;
        self.stage_order(Order::Move { from, to })
    }

    pub(super) fn stage_order(&mut self, order: Order) -> Result<bool> {
        match self.operations.as_mut_slice() {
            [] => {
                let changed = match &order {
                    Order::Permutation(entries) => entries.iter().copied().ne(0..entries.len()),
                    Order::Move { from, to } => from != to,
                };
                self.stage(Operation::ReorderSheets { order })?;
                Ok(changed)
            },
            [Operation::ReorderSheets { order: previous }] => {
                let changed = *previous != order;
                *previous = order;
                Ok(changed)
            },
            _ => Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "edit",
                "sheet reordering cannot be combined with other workbook operations",
            )),
        }
    }
}
