//! Typed, inert `SpreadsheetML` calculation-chain metadata and package ownership.
//!
//! Semantic values live in `model`, XML grammar in `codec`, and OPC graph
//! ownership in `package`. The facade keeps the public API compact.

mod codec;
mod edit;
mod model;
mod package;

#[cfg(test)]
mod tests;

pub use codec::{read, write};
pub use edit::{Commit, Diagnostics, Edit, Error, LimitKind, Patch};
pub use model::{Cell, Chain, Conformance, Flags, Sheet, Step, raw};
pub use package::load;
#[cfg(test)]
pub(crate) use package::put;
pub(crate) use package::remove;

pub(crate) use package::validate_package;
