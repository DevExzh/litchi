//! Shared structures independent of DOC, PPT, and XLS semantic models.

#![cfg_attr(docsrs, feature(doc_cfg))]
#![forbid(unsafe_code)]
// quick-xml's checked attribute iteration is quadratic on hostile tags; read
// attributes through `BytesStartExt` (workspace `clippy.toml`).
#![cfg_attr(not(test), deny(clippy::disallowed_methods))]

pub mod custom_xml;
pub mod dataspaces;
mod error;
pub use error::{Error, LimitKind};
pub mod leniency;
pub mod object;
pub mod ole1;
pub mod ole_streams;
pub mod property_set;
pub mod protection;
pub mod smart_tags;
pub mod source_backed_overlay;
pub mod toolbar;
pub mod vba_signature;
/// Bounded XML attribute iteration for legacy Office readers.
pub mod xml_attributes {
    pub use xml_minifier::xml_attributes::{BytesStartExt, CheckedAttributes};
}
