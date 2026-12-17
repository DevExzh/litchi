//! The rooted body story as one rich-text value.
//!
//! [`crate::Package::body_storage`] reads the body's complete native text
//! (section breaks, object-replacement and footnote markers included) with
//! its style and attribute runs. The value is the shared iWork rich-text
//! storage: it holds no native object identifier, style-table identifier or
//! protobuf value.

pub use litchi_iwa_text::storage::{Run, Storage};

/// Text-bearing content attached to a replacement character in the body.
#[derive(Debug)]
#[non_exhaustive]
pub enum Attachment {
    /// An inline text box.
    TextBox(String),
    /// Text owned by an inline shape, such as a rectangle.
    Shape(String),
    /// A sparse body table.
    Table(crate::table::read::TableRead),
}
