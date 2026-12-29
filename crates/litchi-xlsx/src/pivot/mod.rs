//! Typed `SpreadsheetML` pivot vocabulary and part codecs.
//!
//! The compact types at this facade are the semantic API. XML-shaped
//! cache/table records live in the nested modules so callers can opt into
//! package-level fidelity without duplicating the semantic models.

pub use litchi_sheet::pivot::{AxisType, ItemType, cache, fields};
mod create;
mod edit;
pub(crate) use edit::positions;
pub use litchi_sheet::pivot::{Create, Display, Order, Selection};
pub mod chart;
pub mod filters;
#[path = "server_formats/mod.rs"]
pub(crate) mod formats;
pub mod reader;
pub mod styles;
#[cfg(test)]
mod tests;
pub mod writer;

pub use formats::{cached_unique_names, table_data};

pub mod server_formats {
    //! Source-bound support for the MS-XLSX `pivotTableServerFormats`
    //! extension of a non-worksheet PivotTable.
    //!
    //! [`crate::Workbook::pivot_table_server_formats`] reads the typed values;
    //! [`crate::Package::edit_pivot_table`] starts an [`Edit`] that stages
    //! [`ServerFormat`] values or explicit [`Attribute`] operations through
    //! [`Format`]; [`Edit::commit`] returns a [`Commit`] holding the new
    //! package, the exact reversible [`Patch`] and the [`Diagnostics`], and
    //! [`crate::Package::apply_pivot_table`] replays a patch. The source
    //! package never changes.

    pub use super::formats::{
        Attribute, Commit, Diagnostics, Edit, Error, Format, LimitKind, Patch, PivotTableSelector,
        PivotTableServerFormats, PivotTableView, ServerFormat, Snapshot, load,
    };
    #[cfg(test)]
    pub(crate) use super::formats::{apply_patch, edit};
    pub(crate) use super::formats::{edit_workbook, view_workbook};
}

pub use cached_unique_names::{
    CachedUniqueName, CachedUniqueNames, PivotCacheFieldHandle, PivotCacheFieldSelector,
    PivotCacheHandle, PivotCacheId, PivotCacheSelector,
};
pub use reader::reports::{Layout, Report, Settings};
pub use reader::{
    read_pivot_cache_definition, read_pivot_cache_records, read_pivot_table_definition,
    read_pivot_tables,
};
pub use server_formats::{
    PivotTableSelector, PivotTableServerFormats, PivotTableView, ServerFormat,
};
pub use table_data::{
    PivotCellAddress, PivotCellType, PivotRowView, PivotTableDataDiagnostic, PivotTableDataView,
    PivotValueCellExtraView, PivotValueCellView,
};
pub use writer::{write_pivot_cache_definition, write_pivot_cache_records, write_pivot_table};

pub use litchi_sheet::pivot::{
    PivotAxis, PivotDataField, PivotFieldRole, PivotTable, PivotValueFunction, SortType,
};

#[derive(Debug, Clone)]
pub struct PivotCacheField {
    pub name: String,
    pub shared_items: Vec<String>,
}

#[derive(Debug, Clone)]
pub struct PivotCacheDefinition {
    pub id: u32,
    pub source_ref: Option<String>,
    pub fields: Vec<PivotCacheField>,
}
