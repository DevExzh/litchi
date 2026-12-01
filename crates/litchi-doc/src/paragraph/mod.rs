//! Semantic paragraph content for legacy Word documents.

mod model;
#[cfg(test)]
mod tests;

pub(crate) use model::displayed;
pub use model::{Paragraph, Run};
