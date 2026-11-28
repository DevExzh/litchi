//! Shared diagnostics of the scoped PPTX edit families.

/// The outcome of a scoped edit or commit.
///
/// `changed()` is the canonical no-op introspection; patches
/// answer the same question through `is_noop()`.
pub use litchi_core::edit::Diagnostics;
