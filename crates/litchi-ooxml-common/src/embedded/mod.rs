//! Inert inventory of embedded-object and embedded-package relationships.
//!
//! The facade exposes only the contextual inventory vocabulary. The model is
//! kept separate from the bounded relationship-graph codec so callers can use
//! borrowed payload views without taking on parser or graph-traversal details.

mod codec;
mod content;
mod info;
mod model;
mod office;

#[cfg(test)]
mod tests;

pub use codec::{scan, scan_source, target};
pub use content::{ObjectContent, PLACEHOLDER, is_prog_id};
pub use info::{part_info, prepared_part_info, source_part_info};
pub use model::{
    Entry, Kind, Limits, Payload, SourceEntry, SourcePayload, SourcePayloadData, SourceTarget,
    Target,
};
pub use office::{OFFICE, Office};
