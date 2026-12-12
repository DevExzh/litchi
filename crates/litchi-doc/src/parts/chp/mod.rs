//! Layered Character Properties (CHP) support for legacy DOC files.

mod codec;
mod model;
mod toggles;

pub use model::*;
pub(crate) use toggles::OfficeToggles;

#[cfg(test)]
mod tests;
