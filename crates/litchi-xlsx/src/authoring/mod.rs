//! Typed authoring of a new SpreadsheetML workbook.

pub mod formula;
pub mod model;
#[allow(
    dead_code,
    reason = "the authoring model shares format helpers with future typed writers"
)]
mod numfmt;
mod opc;
mod pivots;
mod visual;
mod write;

pub use model::*;
pub use pivots::PivotParts;
pub use write::{Options, write, write_to, write_to_with_pivots};
