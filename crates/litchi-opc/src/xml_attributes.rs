//! Bounded attribute iteration for readers that stop at the first error.
//!
//! [`BytesStartExt::checked_attributes`] preserves quick-xml's first error and
//! its byte positions. It checks short tags inline and switches to an ordered
//! map after 32 names to bound the cost on hostile tags.
//!
//! Readers that skip errors and continue use
//! `litchi_ooxml_common::xml::attributes::first_wins`. Readers that need no
//! duplicate check can use [`BytesStartExt::unchecked_attributes`].

pub use xml_minifier::xml_attributes::{BytesStartExt, CheckedAttributes};

// The OOXML reader exposes its own public wrapper around the shared set.
#[doc(hidden)]
pub use xml_minifier::xml_attributes::SeenNames as SharedSeenNames;
