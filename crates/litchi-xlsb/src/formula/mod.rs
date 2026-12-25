//! Layered XLSB formula owner.
//!
//! `model` contains the semantic Ptg and formula data types. `codec` owns
//! BIFF12 parsing, serialization, and text compilation while leaving workbook
//! relationship resolution to the host adapter.

use thiserror::Error;

mod codec;
pub(crate) mod function_table;
mod model;

/// Maximum size of an XLSB cell formula token stream.
///
/// [MS-XLSB] 2.5.98.4 requires `cce` to be less than 16,385 bytes.
pub const MAX_CELL_FORMULA_BYTES: usize = 16_384;

/// Error returned by the standalone formula codec.
#[derive(Debug, Error)]
#[non_exhaustive]
pub enum Error {
    /// A formula or token violates the BIFF12 formula grammar.
    #[error("invalid formula: {0}")]
    InvalidFormula(&'static str),
    /// A cell or range coordinate is outside the Excel grid.
    #[error("invalid cell reference: {0}")]
    InvalidCellReference(&'static str),
    /// A fixed-width payload is shorter than the required structure.
    #[error("invalid length: expected {expected}, found {found}")]
    InvalidLength { expected: usize, found: usize },
    /// A formula feature is valid but not supported by this codec.
    #[error("unsupported formula feature: {0}")]
    UnsupportedFeature(&'static str),
    /// Formula text requires workbook metadata that is missing or ambiguous.
    #[error("unresolved formula dependency: {0}")]
    UnresolvedDependency(&'static str),
    /// Text or primitive binary decoding failed.
    #[error("formula encoding: {0}")]
    Encoding(&'static str),
    /// The caller's raw payload or string-unit profile refused the input or output.
    #[error(transparent)]
    Wire(#[from] crate::raw::Error),
}

/// Result type for standalone formula codecs.
pub type Result<T> = std::result::Result<T, Error>;

pub use codec::{Compiler, Parser, Resolution};
pub(crate) use codec::{FormulaStreams, GroupFrame};
pub use model::*;

/// Wrap a reference expression with the operand class required by its owner.
pub(crate) fn wrap_reference(tokens: &mut Vec<u8>, value: bool) -> Result<()> {
    let [lo, hi] = u16::try_from(tokens.len())
        .map_err(|_error| {
            Error::InvalidFormula("reference expression exceeds the memory token length")
        })?
        .to_le_bytes();
    let token = if value { 0x49 } else { ptg_types::PTG_MEM_FUNC };
    tokens.splice(..0, [token, lo, hi]);
    Ok(())
}
