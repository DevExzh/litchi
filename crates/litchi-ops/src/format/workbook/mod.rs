//! Shared spreadsheet vocabulary and allocation-free coordinate labels.

mod label;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod links;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod objects;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod settings;
pub(crate) mod spec;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod table;
pub(crate) use label::Label;
