//! Layered BIFF8 supporting-book links and external cell caches.
//!
//! The semantic model is kept separate from BIFF payload codecs and the
//! workbook-level record sequence collector. Targets remain inert metadata;
//! no external path is resolved or opened.

mod codec;
mod edit;
mod limits;
mod model;
mod package;
mod validation;

#[cfg(test)]
mod tests;

pub(crate) const EXTERN_SHEET_RECORD_TYPE: u16 = 0x0017;
pub(crate) const XCT_RECORD_TYPE: u16 = 0x0059;
pub(crate) const CRN_RECORD_TYPE: u16 = 0x005a;
pub(crate) const SUP_BOOK_RECORD_TYPE: u16 = 0x01ae;
pub(crate) const EXTERN_NAME_RECORD_TYPE: u16 = 0x0023;
pub(crate) const CONTINUE_RECORD_TYPE: u16 = 0x003c;

pub(crate) const MAX_EXTERNAL_REFERENCES: usize = 1370;
/// The external-link bounds an edit or a writer validates authored content
/// against: the defaults a reader applies.
pub(super) const MAX_EXTERNAL_SHEETS: usize = ExternalLinkLimits::DEFAULT_MAX_EXTERNAL_SHEETS;
pub(super) const MAX_DDE_OLE_VALUES: usize = ExternalLinkLimits::DEFAULT_MAX_DDE_OLE_VALUES;

#[allow(
    unused_imports,
    unreachable_pub,
    reason = "re-exports stage this feature module API"
)]
pub use edit::{Commit, Diagnostics, Edit, Patch, Snapshot};
pub use limits::{ExternalLinkLimitKind, ExternalLinkLimits};
pub use model::{
    CacheRow, CachedValue, ClipboardFormat, ErrorValue, Links, Name, NameBody, Sheet,
    SheetReference, SupportingBook, ValueMatrix, Workbook,
};
pub(crate) use package::ExternalLinkCollector;
