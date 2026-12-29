//! The RTF reader's fixed nesting bound, shared by the targets that probe it.

use litchi::rtf;

/// Open groups the reader admits, including the document group.
pub const MAX_OPEN_GROUPS: usize = rtf::ValidationLimits::MAX_GROUP_DEPTH;

pub fn too_deep(nested: usize) -> bool {
    nested >= MAX_OPEN_GROUPS
}

pub fn assert_depth_limit(result: rtf::Result<rtf::Package>) {
    let error = result.err().expect("excessive group depth was accepted");
    assert!(
        matches!(
            error,
            rtf::Error::LimitExceeded {
                resource: "group nesting depth",
                observed,
                limit: MAX_OPEN_GROUPS,
            } if observed == MAX_OPEN_GROUPS + 1
        ),
        "unexpected group depth error: {error:?}"
    );
}
