//! Contextual pivot reader facade.
//!
//! Package traversal, XML codecs, semantic parser state, and validation are
//! kept behind this small facade so callers only depend on the four stable
//! reader operations exported by `pivot`.

mod codec;
mod model;
mod package;
pub(crate) mod reports;
mod validation;

#[cfg(test)]
mod tests;

pub(crate) use codec::parse_pivot_table_definition;
pub use codec::{
    read_pivot_cache_definition, read_pivot_cache_records, read_pivot_table_definition,
};
pub use package::read_pivot_tables;
pub(crate) use package::read_pivot_tables_limited;
