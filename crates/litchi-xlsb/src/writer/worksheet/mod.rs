//! Layered XLSB worksheet writer.

mod codec;
mod model;
mod package;

#[cfg(test)]
mod tests;

pub use model::{CellData, ColumnSpan, SheetProtection, Worksheet};

pub(super) const BINARY_INDEX_ERROR: crate::package::error::Error =
    crate::package::error::Error::InvalidFormat("unable to generate worksheet binary index");

/// Supplied for a single build. Coordinates and bounds are zero-based.
pub(crate) struct CellStream<'a> {
    pub last_row: u32,
    pub last_column: u32,
    pub cells: Box<dyn Iterator<Item = (u32, u32, CellData)> + 'a>,
}
