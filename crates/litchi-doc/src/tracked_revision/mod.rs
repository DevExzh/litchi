//! Layered tracked-revision editing for Word 97+ binary documents.
//!
//! The public owner preserves the historical facade while keeping typed
//! revision values, package mutation, and MS-DOC binary codecs separate.

mod codec;
mod family;
mod model;
mod package;
pub(crate) mod read;
mod transaction;

#[cfg(test)]
mod tests;

pub use codec::MAX_REVISIONS;
pub(crate) use codec::appended_text_papx_page;
pub use family::{Commit, Diagnostics, Edit, Error, LimitKind, Patch, Result};
pub use litchi_ole_common::object::Limits;
pub(crate) use model::PapxRun;
pub use model::{Revision, RevisionKind, RevisionMetadata};
pub(crate) use package::header_watermarks;
pub(crate) use package::{BookmarkRange, ObjectFieldInsert, ParagraphCopy, PictureGraph};
pub(crate) use package::{
    RevisionEditor, SectionBounds, Splices, StorySlot, StoryText, StyleUsers,
};
