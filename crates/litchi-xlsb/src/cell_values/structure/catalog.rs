//! Dependencies of the complete workbook tab catalog.

use super::{Result, Workbook};
use crate::raw::{Kind, kind};
use litchi_opc::OpcPackage;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Change {
    Insert,
    Reorder,
    Remove,
}

pub(super) fn candidate(workbook: &Workbook, chain: bool) -> Result<OpcPackage> {
    let mut package = workbook.package.clone();
    if chain {
        crate::calculation_chain::invalidate(
            &mut package,
            workbook.semantic_limits().calculation_chain_value(),
        )?;
    }
    Ok(package)
}

/// Only known workbook records may accompany the tab collection. The
/// view, name and external-sheet records have separate ordinal rewrites.
/// Extension framing does not exempt the records inside it from this test.
pub(super) fn supported(k: Kind) -> bool {
    kind::workbook_metadata(k)
        || crate::data_model::is_model_record(k.get())
        || matches!(
            k,
            kind::BEGIN_BOOK
                | kind::END_BOOK
                | kind::FILE_VERSION
                | kind::WORKBOOK_PROP
                | kind::BEGIN_BOOK_VIEWS
                | kind::END_BOOK_VIEWS
                | kind::BOOK_VIEW
                | kind::BEGIN_PIVOT_CACHE_IDS
                | kind::END_PIVOT_CACHE_IDS
                | kind::BEGIN_PIVOT_CACHE_ID
                | kind::END_PIVOT_CACHE_ID
                | kind::BEGIN_EXTERNALS
                | kind::END_EXTERNALS
                | kind::SUP_SELF
                | kind::SUP_SAME
                | kind::SUP_ADDIN
                | kind::SUP_BOOK_SRC
                | kind::EXTERN_SHEET
                | kind::NAME
                | kind::CALC_PROP
                | kind::ABS_PATH15
                | kind::AC_BEGIN
                | kind::AC_END
                | kind::FRT_BEGIN
                | kind::FRT_END
                | kind::WEB_OPT
                | kind::BEGIN_SLICER_CACHE_IDS
                | kind::END_SLICER_CACHE_IDS
                | kind::BEGIN_SLICER_CACHE_ID
                | kind::END_SLICER_CACHE_ID
                | kind::BEGIN_TIMELINE_CACHE_IDS
                | kind::END_TIMELINE_CACHE_IDS
                | kind::BEGIN_TIMELINE_CACHE_ID
                | kind::END_TIMELINE_CACHE_ID
        )
}
