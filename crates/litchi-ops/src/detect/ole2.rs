//! OLE2 format detection (legacy Office documents).
//!
//! This module is available when any CFB-backed format feature is enabled.

use litchi_core::detection::FileFormat;
use std::io::{Read, Seek};

/// Detect OLE2-based formats from byte signature.
/// Uses proper OLE file parsing to identify the format.
///
/// # Note
/// This function requires `doc`, `ppt`, or `xls` to be enabled.
#[cfg(any(feature = "doc", feature = "ppt", feature = "xls"))]
pub(crate) fn detect_ole2_format(bytes: &[u8], limits: &super::SourceLimits) -> Option<FileFormat> {
    let mut cursor = std::io::Cursor::new(bytes);
    detect_ole2_format_from_reader(&mut cursor, limits)
}

/// Stub implementation when all CFB-backed format features are disabled.
/// Always returns None since OLE2 parsing is not available.
#[cfg(not(any(feature = "doc", feature = "ppt", feature = "xls")))]
pub(crate) fn detect_ole2_format(
    _bytes: &[u8],
    _limits: &super::SourceLimits,
) -> Option<FileFormat> {
    None
}

/// Detect OLE2-based formats from a reader.
/// Uses OleFile to parse the OLE structure and identify format.
///
/// # Note
/// This function requires `doc`, `ppt`, or `xls` to be enabled.
#[cfg(any(feature = "doc", feature = "ppt", feature = "xls"))]
pub(crate) fn detect_ole2_format_from_reader<R: Read + Seek>(
    reader: &mut R,
    limits: &super::SourceLimits,
) -> Option<FileFormat> {
    match litchi_cfb::OleFile::open(&mut *reader, limits.cfb()) {
        Ok(ole_file) => classify_host_stream(|name| ole_file.exists(&[name])),
        // A container that fails validation still names its host stream in
        // an intact directory. Classifying it by that name lets the format's
        // own open report the container failure as a typed error for that
        // format, rather than the file being called unrecognized.
        Err(
            litchi_cfb::OleError::CorruptedFile(_)
            | litchi_cfb::OleError::InvalidFormat(_)
            | litchi_cfb::OleError::LimitExceeded { .. },
        ) => {
            let names = litchi_cfb::scan_root_stream_names(reader, limits.cfb()).ok()?;
            classify_host_stream(|name| {
                names
                    .iter()
                    .any(|found| litchi_cfb::directory_names_equal(found, name))
            })
        },
        Err(_) => None,
    }
}

/// Classifies a compound file by the root streams `exists` reports.
///
/// The checks follow the stream names each legacy format's host stream
/// carries.
#[cfg(any(feature = "doc", feature = "ppt", feature = "xls"))]
pub(crate) fn classify_host_stream(exists: impl Fn(&str) -> bool) -> Option<FileFormat> {
    // An encrypted OOXML package is no legacy document, even beside the
    // stub `WordDocument` stream Word 2007 writes.
    if exists("EncryptionInfo") && exists("EncryptedPackage") {
        return None;
    }

    // Word document: check for "WordDocument" stream
    #[cfg(feature = "doc")]
    if exists("WordDocument") {
        return Some(FileFormat::Doc);
    }

    // PowerPoint: check for the "PowerPoint Document" stream, or the "PP40"
    // stream of a PowerPoint 4.0 presentation
    #[cfg(feature = "ppt")]
    if exists("PowerPoint Document") || exists("PP40") {
        return Some(FileFormat::Ppt);
    }

    // Excel: check for "Workbook" or "Book" stream
    #[cfg(feature = "xls")]
    if exists("Workbook") || exists("Book") {
        return Some(FileFormat::Xls);
    }

    // A valid OLE container without a recognized host stream is not enough
    // evidence to classify the file as DOC, PPT, or XLS.
    None
}

/// Stub implementation when all CFB-backed format features are disabled.
/// Always returns None since OLE2 parsing is not available.
#[cfg(not(any(feature = "doc", feature = "ppt", feature = "xls")))]
pub(crate) fn detect_ole2_format_from_reader<R: Read + Seek>(
    _reader: &mut R,
    _limits: &super::SourceLimits,
) -> Option<FileFormat> {
    None
}
