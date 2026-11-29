//! Typed authoring of a new SpreadsheetML workbook.

pub mod formula;
pub mod model;
#[allow(
    dead_code,
    reason = "the authoring model shares format helpers with future typed writers"
)]
mod numfmt;
mod opc;
mod write;

pub use model::*;
pub use write::{Options, write, write_to};
