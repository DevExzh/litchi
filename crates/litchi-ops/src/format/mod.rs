//! Per-format handles held by the unified [`File`](crate::File) enum.
//!
//! Each handle is one `Arc` newtype over its format's state: cheap to clone,
//! `Send + Sync`, retaining the read owner plus the shared source an editor can
//! later be built from. `crate::open` builds them; the read methods here
//! are the per-format surface, including the format-specific reads the generic
//! family views do not cover.
//!
//! The tier 1 and tier 2 handles also carry a signature disposition: their
//! state sits behind `signature::Opened`, so a signed file and the file
//! [`Signed::unsign`](crate::Signed::unsign) returns share one state and
//! differ only in what their editor builders may do.

#[cfg(any(feature = "xls", feature = "ppt"))]
mod biff_chart;
#[cfg(any(feature = "doc", feature = "rtf", feature = "xls", feature = "ppt"))]
pub(crate) mod bitmap;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "xls", feature = "ods"))]
pub(crate) mod cell_text;
#[cfg(any(
    feature = "pptx",
    feature = "xlsx",
    feature = "docx",
    feature = "xlsb",
    feature = "ods"
))]
pub(crate) mod chart;
#[cfg(any(
    feature = "pptx",
    feature = "xlsx",
    feature = "docx",
    feature = "xlsb",
    feature = "xls",
    feature = "ods"
))]
mod chart_attr;
#[cfg(feature = "doc")]
pub mod doc;
#[cfg(feature = "docx")]
pub mod docx;
#[cfg(any(feature = "docx", feature = "ppt", feature = "pptx", feature = "xlsx"))]
pub(crate) mod embedded;
#[cfg(encrypted_ooxml)]
pub(crate) mod encrypted;
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx"
))]
pub(crate) mod equation;
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
pub(crate) mod field_code;
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
mod forms;
#[cfg(any(feature = "doc", feature = "ppt"))]
mod graph_series;
#[cfg(any(feature = "ppt", feature = "pptx"))]
pub(crate) mod group_space;
#[cfg(iwork_adapter)]
pub mod iwork;
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
pub(crate) mod metadata;
#[cfg(feature = "ods")]
pub(crate) mod odf_chart;
#[cfg(any(feature = "odt", feature = "odp"))]
pub(crate) mod odf_math;
#[cfg(any(feature = "ods", feature = "odp", odf_objects))]
pub(crate) mod odf_metadata;
#[cfg(any(feature = "odp", feature = "odt", feature = "ods"))]
pub(crate) mod odf_picture;
#[cfg(feature = "odt")]
pub(crate) mod odf_table;
#[cfg(odf_objects)]
pub mod odf_tree;
#[cfg(any(
    feature = "odt",
    feature = "odp",
    feature = "odg",
    feature = "odc",
    feature = "odi",
    feature = "ods"
))]
pub(crate) mod odf_units;
#[cfg(feature = "odp")]
pub mod odp;
#[cfg(feature = "ods")]
pub mod ods;
#[cfg(feature = "odt")]
pub mod odt;
#[cfg(any(feature = "doc", feature = "xls", feature = "ppt"))]
pub(crate) mod ole_metadata;
#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "pptx", feature = "docx"))]
pub(crate) mod ooxml_picture;
#[cfg(any(
    feature = "odt",
    feature = "ods",
    feature = "odp",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xlsx",
    feature = "xlsb"
))]
pub(crate) mod picture_source;
#[cfg(feature = "ppt")]
pub mod ppt;
#[cfg(feature = "pptx")]
pub mod pptx;
#[cfg(any(feature = "doc", feature = "docx"))]
mod toc;
#[cfg(any(feature = "doc", feature = "xls"))]
mod xls_chart;

#[cfg(any(feature = "pptx", feature = "odp"))]
mod outline;
#[cfg(any(feature = "pptx", feature = "xlsx", feature = "xlsb"))]
mod paint;
#[cfg(any(feature = "ppt", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
#[path = "ppt/values.rs"]
mod presentation_values;

#[cfg(feature = "rtf")]
pub mod rtf;
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb"
))]
pub(crate) mod signature;
#[cfg(any(feature = "odp", feature = "pptx", feature = "ppt"))]
mod slide_transition;
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
mod underline;
#[cfg(any(feature = "doc", feature = "docx"))]
pub(crate) mod word;
#[cfg(all(feature = "odt", not(any(feature = "doc", feature = "docx"))))]
pub(crate) mod word {
    pub(crate) mod numbering;
}
#[cfg(any(feature = "xls", feature = "xlsx", feature = "xlsb", feature = "ods"))]
pub(crate) mod workbook;
#[cfg(feature = "xls")]
pub mod xls;
#[cfg(feature = "xlsb")]
pub mod xlsb;
#[cfg(feature = "xlsx")]
pub mod xlsx;

/// What a legacy binary handle made of an in-memory compound file.
///
/// A document that needs a password to open hands its parsed container back
/// unchanged, so the opener can keep it as the source of a
/// [`Locked`](crate::Locked) handle without copying or parsing it again.
#[cfg(any(feature = "doc", feature = "xls", feature = "ppt"))]
pub(crate) enum LegacyOpen<T> {
    /// The document opened.
    Opened(T),
    /// The document is encrypted and no password was supplied. Boxed: this
    /// is the rare arm, and the parsed container is large.
    PasswordRequired(Box<litchi_cfb::OleFile<std::io::Cursor<Vec<u8>>>>),
}

/// Read a local picture from the handle whose size was admitted. A pipe
/// or growing file can deliver more than its reported length.
#[cfg(any(
    feature = "ppt",
    feature = "pptx",
    feature = "docx",
    feature = "doc",
    feature = "xlsx",
    feature = "xlsb",
    feature = "xls",
    feature = "ods",
    feature = "odt",
    feature = "odp",
    feature = "rtf",
    feature = "keynote"
))]
fn picture_bytes(
    src: &str,
    maximum: usize,
    check: impl Fn(usize) -> crate::Result<()>,
) -> crate::Result<Vec<u8>> {
    use std::io::Read as _;
    let io = |source: std::io::Error| crate::Error::from(source).with_property_wire("src");
    let file = litchi_core::source::open_input_file(src).map_err(io)?;
    let length = usize::try_from(file.metadata().map_err(io)?.len()).unwrap_or(usize::MAX);
    check(length)?;
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(length.min(64 * 1024))
        .map_err(|source| crate::transaction::Error::Allocation { source })?;
    file.take(u64::try_from(maximum).unwrap_or(u64::MAX).saturating_add(1))
        .read_to_end(&mut bytes)
        .map_err(io)?;
    check(bytes.len())?;
    Ok(bytes)
}
