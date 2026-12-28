//! Inert inventory of embedded-object and embedded-package relationships.
//!
//! The facade exposes only the contextual inventory vocabulary. The model is
//! kept separate from the bounded relationship-graph codec so callers can use
//! borrowed payload views without taking on parser or graph-traversal details.

mod codec;
mod info;
mod model;

#[cfg(test)]
mod tests;

pub use codec::{scan, scan_source};
pub use info::{part_info, prepared_part_info, source_part_info};
pub use model::{
    Entry, Kind, Limits, Payload, SourceEntry, SourcePayload, SourcePayloadData, SourceTarget,
    Target,
};
