//! Shared drawing occurrence context and authoring primitives.

pub mod authoring;
mod model;
pub mod resources;
pub mod style;
pub mod transform;

pub use model::{Frame, GraphicAttribute, Part};
