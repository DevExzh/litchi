//! Worksheet charts of XML and binary workbooks.
//!
//! Both workbook forms keep a chart in the same XML part, so the property
//! table, the reading of cell ranges and the admission of a chart live
//! here. The format adapters resolve paths and publish the package.

mod budget;
pub(crate) mod plot;
mod table;

pub(crate) use budget::{
    ExpansionLedger, StageLedger, expanded_limit, scalar_text_bytes, staged_limit,
};
pub(crate) use table::*;
