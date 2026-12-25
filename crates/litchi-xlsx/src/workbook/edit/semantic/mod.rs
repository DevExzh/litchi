//! Contextual semantic editing facade.
//!
//! The public edit API remains flat at the parent facade while the implementation
//! is organized by transaction, sheet handles, and grid layout semantics.

mod layout;
mod transaction;
mod worksheet;

pub use layout::{Column, Defaults, Row};
pub use transaction::Edit;
pub(crate) use transaction::table_heading::{
    encoded as encoded_heading, renamed as rename_headings,
};
pub(super) use transaction::{SvgLifecycleIntent, validate_store_style_count};
pub use worksheet::{FormControl, NewSheet, Sheet, Tab};
