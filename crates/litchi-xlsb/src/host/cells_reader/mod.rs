//! Layered BIFF12 worksheet cell reader facade.
//!
//! The facade keeps the package-facing reader compact while separating typed
//! state, stream decoding, semantic conversions, and record validation.

mod codec;
mod groups;
mod model;
mod payload;
mod semantic;
mod sink;
mod validation;

#[cfg(test)]
mod tests;

pub(crate) use groups::{DataRecord, FormulaSite, GroupRole, orphan_definition};
pub(crate) use model::CellsReader;
#[allow(
    unused_imports,
    reason = "module re-exports preserve stable wire and semantic API paths"
)]
pub(crate) use model::Dimensions;
pub(crate) use payload::{CellContent, Scalar, decode_cell, shared_value};
pub(crate) use sink::{CellSink, FormulaContext};
pub(crate) use validation::{parse_dimensions, parse_row_info};
