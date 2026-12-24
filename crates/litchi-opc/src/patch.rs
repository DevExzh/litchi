//! Reversible changes to OPC graphs and their publication manifests.
//!
//! Format owners enforce their signature, admission and publication policies
//! before publishing a candidate graph.

mod graph;
pub use graph::GraphPatch;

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
