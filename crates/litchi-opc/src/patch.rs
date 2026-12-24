//! Reversible changes to OPC graphs and their publication manifests.
//!
//! Format owners enforce their signature, admission and publication policies
//! before publishing a candidate graph.

mod content_types;
mod family;
mod graph;
mod parts;
mod relationships;
mod staged;

pub use content_types::ContentTypesChange;
pub use graph::GraphPatch;
pub use parts::{PartChange, PartState, optional_part, same_part};
pub use relationships::{PublicationPolicy, RelationshipState};
pub use staged::Staged;

/// Failure when replaying a change against a package.
#[derive(Debug, thiserror::Error)]
pub enum PatchError {
    /// The recipient no longer holds the captured before state.
    #[error("the package does not hold the patch's before state")]
    Conflict,
    /// A package operation failed while reading or applying the change.
    #[error(transparent)]
    Opc(#[from] crate::OpcError),
}

/// Iterate internal links from the package and all parts without reading payloads.
pub fn internal_links(package: &crate::OpcPackage) -> impl Iterator<Item = &crate::Relationship> {
    package
        .rels()
        .iter()
        .chain(package.iter_parts().flat_map(|owner| owner.rels().iter()))
        .filter(|link| !link.is_external())
}

/// Whether any internal link resolves to the target or an alias of it.
pub fn is_referenced(package: &crate::OpcPackage, target: &crate::PackURI) -> bool {
    package.inbound(target).any()
}
