//! Layered, inert `PresentationML` hyperlink values.
//!
//! `model` owns the contextual target variants and constructors. `codec`
//! parses the small target grammar with bounded strings; it never follows a
//! relationship or accesses package storage. `link` reads and locates the
//! click actions of shapes and text runs.

mod codec;
pub(crate) use codec::slide_number;
pub(crate) mod link;
mod model;

#[cfg(test)]
mod tests;

pub use link::{Click, Link, Target, mentions_click};
pub use model::Hyperlink;

/// Whether an external hyperlink can be carried as an inert address.
/// File URLs are supported for conversion. Editing has a stricter file policy.
#[must_use]
pub fn allowed_address(target: &str) -> bool {
    let target = target.trim();
    if target.is_empty() || target.contains(char::is_control) {
        return false;
    }
    !target.split_once(':').is_some_and(|(scheme, _)| {
        ["javascript", "vbscript", "data", "jar"]
            .iter()
            .any(|name| scheme.trim().eq_ignore_ascii_case(name))
    })
}

/// The external mode of a recognized link relationship.
pub(crate) fn external_mode(kind: &str) -> Option<bool> {
    use litchi_opc::constants::relationship_type as rt;
    match kind {
        rt::HYPERLINK | rt::STRICT_HYPERLINK => Some(true),
        rt::SLIDE | crate::comments::STRICT_SLIDE_REL => Some(false),
        _ => None,
    }
}
