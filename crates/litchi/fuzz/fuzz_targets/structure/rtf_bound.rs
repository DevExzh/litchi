//! The RTF reader's fixed nesting bound, shared by the targets that probe it.

#![allow(dead_code)]

use litchi::rtf;

/// Open groups the reader admits, the document group included. The published
/// ceiling counts one level more than the reader keeps open.
pub const MAX_OPEN_GROUPS: usize = rtf::ValidationLimits::MAX_GROUP_DEPTH - 1;

/// Whether `nested` groups inside the document group exceed the bound, so
/// the reader refuses the document as malformed.
pub fn too_deep(nested: usize) -> bool {
    nested + 1 > MAX_OPEN_GROUPS
}
