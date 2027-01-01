//! Checked, inert ownership of BIFF8 `Array` formula records.
//!
//! Formula tokens and ancillary bytes are retained as data. This module never
//! evaluates formulas, resolves external references, or invokes functions.

mod codec;
mod model;
mod validation;

#[cfg(test)]
mod tests;

pub use super::shared::{Cell, Range};
pub use model::{Cells, Limits, Owner};

pub(crate) use codec::{parse_payload, parse_payload_counting};
pub(crate) use validation::validate_ser_ar;

/// The workbook encoder has resolved every name and sheet ordinal. Validate
/// the complete expression including any trailing array constants.
pub(crate) fn bound(range: Range, encoded: crate::formula_expr::Encoded) -> crate::Result<Owner> {
    let owner = Owner::from_wire(
        range,
        true,
        0,
        [0; 4],
        encoded.rgce,
        encoded.extra,
        Limits::default().max_cells(),
    );
    owner
        .validate()
        .map_err(|error| crate::Error::UnsupportedFeature(error.to_string()))?;
    Ok(owner)
}
