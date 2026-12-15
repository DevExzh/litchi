//! Core file format detection functions.
//!
//! Uses a combined fixed-signature check before invoking format-specific
//! detectors owned by their leaf crates.

use std::io::{Read, Seek, SeekFrom};
use std::path::Path;

use super::SourceLimits;
#[cfg(all(
    any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
    any(unix, windows)
))]
use super::detected::PreparedDetection;
use super::ole2;
#[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
use super::ooxml;
use super::tail::{NoZipTail, ZipTail};
use litchi_core::detection::FileFormat;
use litchi_core::detection::simd_utils::{check_office_signatures, signature_matches};
use litchi_core::detection::{rtf, utils};

#[cfg(any(feature = "odt", feature = "ods", feature = "odp", odf_objects))]
use litchi_odf_common::detect as odf;

/// Detect file format from a file path.
///
/// This function opens the file and delegates to the enabled format owners.
/// Container formats may require a complete package scan.
///
/// # Arguments
///
/// * `path` - Path to the file to analyze
/// * `limits` - Resource ceilings for every raw probe used by detection
///
/// # Returns
///
/// * `Some(FileFormat)` if a supported format is detected
/// * `None` if the format is not recognized or file cannot be read
///
/// # Examples
///
/// ```rust,no_run
/// use litchi_ops::detect::{detect_file_format, SourceLimits};
///
/// let format = detect_file_format("document.docx", &SourceLimits::default());
/// if let Some(format) = format {
///     println!("Detected format: {:?}", format);
/// }
/// # Ok::<(), std::io::Error>(())
/// ```
pub fn detect_file_format<P: AsRef<Path>>(path: P, limits: &SourceLimits) -> Option<FileFormat> {
    detect_file_format_with_tail(path, limits, &NoZipTail)
}

/// [`detect_file_format`] with a lowest-precedence ZIP candidate.
///
/// `tail` classifies a ZIP input that every other candidate declined; see
/// [`tail`](super::tail) for when it runs.
pub fn detect_file_format_with_tail<P: AsRef<Path>, T: ZipTail>(
    path: P,
    limits: &SourceLimits,
    tail: &T,
) -> Option<FileFormat> {
    let mut file = litchi_core::source::open_regular_file(path).ok()?;
    detect_format_from_reader_with_tail(&mut file, limits, tail)
}

/// Detect a file format and retain the OOXML package the detection built.
///
/// [`detect_file_format`] throws away the container index it needed to
/// classify an OOXML package, so a caller that detects and then opens indexes
/// the same ZIP twice. This entry point returns the same neutral
/// classification **and**, for an OOXML package, an opaque handle to the
/// already-validated package. Pass the detection to
/// [`open_prepared`](crate::open_prepared) and the open reuses the existing
/// index instead of building a second one.
///
/// # Returns
///
/// * `Some(PreparedDetection)` when a supported format is detected. The format
///   is always reported; [`PreparedDetection::prepared`] carries a handle only
///   for an OOXML package. A legacy OLE2 file, an OpenDocument package and RTF
///   are classified with no handle, because they have no OOXML adopter to
///   hand a prepared OPC package to. An iWork package is not recognized: this
///   detector runs no [`ZipTail`](super::tail::ZipTail);
///   [`detect_and_prepare_with_tail`] takes one.
/// * `None` when the format is not recognized or the file cannot be read —
///   exactly when [`detect_file_format`] returns `None`.
///
/// The classification never differs from [`detect_file_format`]: any input
/// that cannot be prepared falls back to that detector.
///
/// `limits` bounds every raw probe used by preparation. An input that exceeds
/// the common ceiling or a configured container ceiling is not prepared.
///
/// # Examples
///
/// ```rust,no_run
/// use litchi_core::detection::FileFormat;
/// use litchi_ops::detect::SourceLimits;
/// use litchi_ops::detect::detect_and_prepare;
///
/// if let Some(detected) = detect_and_prepare("document.docx", &SourceLimits::default()) {
///     let (format, prepared) = detected.into_parts();
///     if format == FileFormat::Docx && prepared.is_some() {
///         println!("the DOCX index can be adopted without a second scan");
///     }
/// }
/// ```
#[cfg(all(
    any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
    any(unix, windows)
))]
pub fn detect_and_prepare<P: AsRef<Path>>(
    path: P,
    limits: &SourceLimits,
) -> Option<PreparedDetection> {
    detect_and_prepare_with_tail(path, limits, &NoZipTail)
}

/// [`detect_and_prepare`] with a lowest-precedence ZIP candidate.
///
/// `tail` classifies a ZIP input that every other candidate declined; see
/// [`tail`](super::tail) for when it runs.
#[cfg(all(
    any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
    any(unix, windows)
))]
pub fn detect_and_prepare_with_tail<P: AsRef<Path>, T: ZipTail>(
    path: P,
    limits: &SourceLimits,
    tail: &T,
) -> Option<PreparedDetection> {
    super::detected::detect_and_prepare_path(path.as_ref(), limits, tail)
}

/// Detect file format from a byte slice.
///
/// This function analyzes the byte signature in memory without
/// requiring file I/O, making it ideal for network data or
/// in-memory processing.
///
/// # Arguments
///
/// * `bytes` - The file data as bytes
///
/// # Returns
///
/// * `Some(FileFormat)` if a supported format is detected
/// * `None` if the format is not recognized
///
/// # Examples
///
/// ```rust,no_run
/// use litchi_ops::detect::{detect_file_format_from_bytes, SourceLimits};
/// use std::fs;
///
/// let data = fs::read("document.docx")?;
/// let format = detect_file_format_from_bytes(&data, &SourceLimits::default());
/// if let Some(format) = format {
///     println!("Detected format: {:?}", format);
/// }
/// # Ok::<(), std::io::Error>(())
/// ```
pub fn detect_file_format_from_bytes(bytes: &[u8], limits: &SourceLimits) -> Option<FileFormat> {
    detect_file_format_from_bytes_with_tail(bytes, limits, &NoZipTail)
}

/// [`detect_file_format_from_bytes`] with a lowest-precedence ZIP candidate.
///
/// `tail` classifies a ZIP input that every other candidate declined; see
/// [`tail`](super::tail) for when it runs.
pub fn detect_file_format_from_bytes_with_tail<T: ZipTail>(
    bytes: &[u8],
    limits: &SourceLimits,
    tail: &T,
) -> Option<FileFormat> {
    if !limits.accepts_input_len(bytes.len() as u64) {
        return None;
    }
    if bytes.len() < 4 {
        return None;
    }

    // Classify the fixed signatures together before invoking format parsers.
    let mask = check_office_signatures(bytes);

    #[cfg(any(feature = "odt", feature = "ods", feature = "odp", odf_objects))]
    if !mask.has_match()
        && let Some(result) = odf::flat(bytes, limits.odf_detect_limits()).ok().flatten()
    {
        return Some(result);
    }

    // Check OLE2 first (if matched)
    if mask.is_ole2()
        && let Some(result) = ole2::detect_ole2_format(bytes, limits)
    {
        return Some(result);
    }

    // Check ZIP-based formats (if matched)
    if mask.is_zip() {
        // A valid ODF catalog without an OPC content-types member cannot be
        // an OOXML package. Keep the cheap ODF path ahead of the full OPC
        // probe, while retaining OOXML-first precedence for polyglots and
        // malformed ZIPs (where the catalog probe deliberately returns None).
        #[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
        {
            #[cfg(any(feature = "odt", feature = "ods", feature = "odp", odf_objects))]
            let normal_odf = is_normal_odf_package(bytes, limits);
            #[cfg(not(any(feature = "odt", feature = "ods", feature = "odp", odf_objects)))]
            let normal_odf = false;

            // First try OOXML detection (most common), except for a
            // validated ordinary ODF package with no OPC catalog marker.
            if !normal_odf {
                #[cfg(any(test, feature = "test-support"))]
                super::record_opc_probe();
                if let Some(result) = ooxml::detect_zip_format(bytes, &limits.ooxml()) {
                    return Some(result);
                }
            }
        }

        // Then try ODF detection
        #[cfg(any(feature = "odt", feature = "ods", feature = "odp", odf_objects))]
        if let Some(result) = odf::bytes(bytes, limits.odf_detect_limits()).ok().flatten() {
            return Some(result);
        }

        // Finally the tail: the lowest-precedence ZIP candidate (iWork, in the
        // `litchi` facade)
        #[cfg(any(feature = "pages", feature = "keynote", feature = "numbers"))]
        if let Some(result) = tail.classify_bytes(bytes) {
            return Some(result);
        }
        #[cfg(not(any(feature = "pages", feature = "keynote", feature = "numbers")))]
        let _ = tail;

        return None;
    }

    // Check compressed RTF after container formats so ZIP/OLE precedence is
    // unchanged for deliberately crafted polyglots.
    #[cfg(feature = "rtf")]
    if !mask.is_ole2()
        && !mask.is_zip()
        && limits.accepts_rtf_input_len(bytes.len() as u64)
        && super::is_compressed_rtf(bytes)
    {
        return Some(FileFormat::Rtf);
    }

    // A Word-family file stored without a compound file.
    #[cfg(feature = "doc")]
    if !mask.is_ole2() && !mask.is_zip() && litchi_doc::is_flat_word_file(bytes) {
        return Some(FileFormat::Doc);
    }
    // An Excel 2.x-4.0 file is a bare BIFF record stream.
    #[cfg(feature = "xls")]
    if !mask.is_ole2() && !mask.is_zip() && litchi_xls::biff4::is_bare_stream(bytes) {
        return Some(FileFormat::Xls);
    }

    // Check RTF format (if matched)
    if mask.is_rtf()
        && limits.accepts_rtf_input_len(bytes.len() as u64)
        && let Some(result) = rtf::detect_rtf_format(bytes)
    {
        return Some(result);
    }

    None
}

#[cfg(all(
    any(feature = "odt", feature = "ods", feature = "odp", odf_objects),
    any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb")
))]
fn is_normal_odf_package(bytes: &[u8], limits: &SourceLimits) -> bool {
    litchi_odf_common::detect::packaged_mime(bytes, limits.odf_detect_limits())
        .ok()
        .flatten()
        .is_some()
        && litchi_odf_common::detect::packaged_has_ooxml_catalog(bytes, limits.odf_catalog_limits())
            == Some(false)
}

/// Detect file format from any reader that implements Read + Seek.
///
/// Detection always starts at the beginning of the stream. The caller's
/// original cursor position is restored before returning. A failed restore is
/// reported as `None` because the cursor contract could not be upheld.
///
/// # Arguments
///
/// * `reader` - A reader that can read and seek
///
/// # Returns
///
/// * `Some(FileFormat)` if a supported format is detected
/// * `None` if the format is not recognized
///
pub fn detect_format_from_reader<R: Read + Seek>(
    reader: &mut R,
    limits: &SourceLimits,
) -> Option<FileFormat> {
    detect_format_from_reader_with_tail(reader, limits, &NoZipTail)
}

/// [`detect_format_from_reader`] with a lowest-precedence ZIP candidate.
///
/// `tail` classifies a ZIP input that every other candidate declined; see
/// [`tail`](super::tail) for when it runs.
pub fn detect_format_from_reader_with_tail<R: Read + Seek, T: ZipTail>(
    reader: &mut R,
    limits: &SourceLimits,
    tail: &T,
) -> Option<FileFormat> {
    #[cfg(not(any(feature = "pages", feature = "keynote", feature = "numbers")))]
    let _ = tail;
    let original = reader.stream_position().ok()?;
    let detected = (|| {
        let length = reader.seek(SeekFrom::End(0)).ok()?;
        reader.seek(SeekFrom::Start(original)).ok()?;
        if !limits.accepts_input_len(length) {
            return None;
        }
        reader.seek(SeekFrom::Start(0)).ok()?;
        #[cfg(feature = "rtf")]
        let mut header = [0u8; 12];
        #[cfg(not(feature = "rtf"))]
        let mut header = [0u8; 8];
        let mut header_len = 0;
        while header_len < header.len() {
            let read = reader.read(&mut header[header_len..]).ok()?;
            if read == 0 {
                break;
            }
            header_len += read;
        }

        // Keep container precedence available even in builds where the
        // corresponding owner crates are feature-elided. Compressed RTF has
        // a marker at offset eight, which may otherwise collide with a ZIP
        // local-header payload in an RTF-only build.
        #[cfg(feature = "rtf")]
        let signature_mask = check_office_signatures(&header[..header_len]);

        if header_len >= utils::OLE2_SIGNATURE.len()
            && signature_matches(&header[..header_len], utils::OLE2_SIGNATURE)
        {
            reader.seek(SeekFrom::Start(0)).ok()?;
            return ole2::detect_ole2_format_from_reader(reader, limits);
        }

        #[cfg(any(
            any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
            any(feature = "odt", feature = "ods", feature = "odp", odf_objects),
            feature = "pages",
            feature = "keynote",
            feature = "numbers"
        ))]
        if header_len >= utils::ZIP_SIGNATURE.len()
            && signature_matches(&header[..header_len], utils::ZIP_SIGNATURE)
        {
            #[cfg(all(
                any(feature = "odt", feature = "ods", feature = "odp", odf_objects),
                any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb")
            ))]
            {
                let catalog_limits = limits.odf_catalog_limits();
                match odf::reader_preparation(reader, limits.odf_detect_limits(), catalog_limits) {
                    Ok(Some(preparation)) => match preparation {
                        odf::ReaderPreparation::Prepared {
                            package,
                            snapshot,
                            catalog,
                        } => {
                            if matches!(catalog, odf::CatalogDecision::Ordinary) {
                                return Some(package.format());
                            }
                            #[cfg(any(test, feature = "test-support"))]
                            super::record_opc_probe();
                            if let Some(format) =
                                ooxml::detect_zip_format(snapshot.as_slice(), &limits.ooxml())
                            {
                                return Some(format);
                            }
                            return Some(package.format());
                        },
                        odf::ReaderPreparation::Fallback(bytes) => {
                            let catalog = odf::packaged_has_ooxml_catalog(&bytes, catalog_limits);
                            if catalog != Some(false) {
                                #[cfg(any(test, feature = "test-support"))]
                                super::record_opc_probe();
                                if let Some(format) =
                                    ooxml::detect_zip_format(&bytes, &limits.ooxml())
                                {
                                    return Some(format);
                                }
                            }
                            if let Some(format) = odf::bytes(&bytes, limits.odf_detect_limits())
                                .ok()
                                .flatten()
                            {
                                return Some(format);
                            }
                            #[cfg(any(
                                feature = "pages",
                                feature = "keynote",
                                feature = "numbers"
                            ))]
                            {
                                reader.seek(SeekFrom::Start(0)).ok()?;
                                if let Some(format) = tail.classify_reader(reader) {
                                    return Some(format);
                                }
                            }
                            return None;
                        },
                    },
                    Ok(None) => {},
                    // The handoff restores the cursor before converting
                    // operation failures to `Ok(None)`. An error here means
                    // restoration itself failed, so no lower-precedence
                    // probe may continue from an unknown position.
                    Err(_) => return None,
                }
            }

            #[cfg(all(
                not(any(feature = "odt", feature = "ods", feature = "odp", odf_objects)),
                any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb")
            ))]
            let normal_odf = false;
            #[cfg(all(
                any(feature = "odt", feature = "ods", feature = "odp", odf_objects),
                any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb")
            ))]
            let normal_odf =
                odf::packaged_has_ooxml_catalog_from_reader(reader, limits.odf_catalog_limits())
                    == Some(false);
            #[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
            if !normal_odf {
                reader.seek(SeekFrom::Start(0)).ok()?;
                #[cfg(any(test, feature = "test-support"))]
                super::record_opc_probe();
                if let Some(format) = ooxml::detect_zip_format_from_reader(reader, &limits.ooxml())
                {
                    return Some(format);
                }
            }

            #[cfg(any(feature = "odt", feature = "ods", feature = "odp", odf_objects))]
            {
                reader.seek(SeekFrom::Start(0)).ok()?;
                if let Some(format) = odf::reader(reader, limits.odf_detect_limits())
                    .ok()
                    .flatten()
                {
                    return Some(format);
                }
            }

            #[cfg(any(feature = "pages", feature = "keynote", feature = "numbers"))]
            {
                reader.seek(SeekFrom::Start(0)).ok()?;
                if let Some(format) = tail.classify_reader(reader) {
                    return Some(format);
                }
            }

            return None;
        }

        // A Word-family file stored without a compound file; its FIB
        // header is longer than the signature header.
        #[cfg(feature = "doc")]
        {
            reader.seek(SeekFrom::Start(0)).ok()?;
            let mut fib = [0u8; 32];
            let mut fib_len = 0;
            while fib_len < fib.len() {
                let read = reader.read(&mut fib[fib_len..]).ok()?;
                if read == 0 {
                    break;
                }
                fib_len += read;
            }
            if litchi_doc::is_flat_word_file(&fib[..fib_len]) {
                return Some(FileFormat::Doc);
            }
        }

        #[cfg(feature = "rtf")]
        if !signature_mask.is_ole2()
            && !signature_mask.is_zip()
            && limits.accepts_rtf_input_len(length)
            && super::is_compressed_rtf(&header[..header_len])
        {
            return Some(FileFormat::Rtf);
        }

        // An Excel 2.x-4.0 file is a bare BIFF record stream: its `BOF` and
        // the next record header fit in 24 bytes.
        #[cfg(feature = "xls")]
        {
            reader.seek(SeekFrom::Start(0)).ok()?;
            let mut prefix = [0_u8; 24];
            let mut filled = 0;
            while filled < prefix.len() {
                let read = reader.read(&mut prefix[filled..]).ok()?;
                if read == 0 {
                    break;
                }
                filled += read;
            }
            if litchi_xls::biff4::is_bare_stream(&prefix[..filled]) {
                return Some(FileFormat::Xls);
            }
        }

        #[cfg(any(feature = "odt", feature = "ods", feature = "odp", odf_objects))]
        if header[..header_len]
            .iter()
            .copied()
            .find(|byte| !byte.is_ascii_whitespace())
            == Some(b'<')
            || header[..header_len].starts_with(&[0xef, 0xbb, 0xbf])
        {
            reader.seek(SeekFrom::Start(0)).ok()?;
            if let Some(format) = odf::reader(reader, limits.odf_detect_limits())
                .ok()
                .flatten()
            {
                return Some(format);
            }
        }

        if !limits.accepts_rtf_input_len(length) {
            return None;
        }
        reader.seek(SeekFrom::Start(0)).ok()?;
        rtf::detect_rtf_format_from_reader(reader)
    })();
    reader.seek(SeekFrom::Start(original)).ok()?;
    detected
}

#[cfg(test)]
mod tests {
    use super::SourceLimits;
    use super::*;

    fn detect_file_format_from_bytes(bytes: &[u8]) -> Option<FileFormat> {
        super::detect_file_format_from_bytes(bytes, &SourceLimits::default())
    }

    fn detect_format_from_reader<R: Read + Seek>(reader: &mut R) -> Option<FileFormat> {
        super::detect_format_from_reader(reader, &SourceLimits::default())
    }
    #[cfg(any(feature = "rtf", all(feature = "odt", feature = "docx")))]
    use std::io::Write;

    #[test]
    #[cfg(any(feature = "odt", feature = "ods", feature = "odp", odf_objects))]
    fn detects_flat_odf_bytes_and_reader() {
        let xml = br#"<?xml version="1.0"?><o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:mimetype="application/vnd.oasis.opendocument.chart"><o:body><o:chart/></o:body></o:document>"#;
        assert_eq!(detect_file_format_from_bytes(xml), Some(FileFormat::Odc));
        let mut reader = std::io::Cursor::new(xml);
        reader.set_position(7);
        assert_eq!(
            detect_format_from_reader(&mut reader),
            Some(FileFormat::Odc)
        );
        assert_eq!(reader.position(), 7);
    }

    #[test]
    #[cfg(all(
        any(feature = "odt", feature = "ods", feature = "odp", odf_objects),
        any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb")
    ))]
    fn packaged_odf_detection_handles_ordinary_and_malformed_catalogs() {
        let mut writer = litchi_odf_common::core::PackageWriter::new(
            litchi_odf_common::core::StreamingArchiveLimits::default(),
        );
        writer
            .set_mimetype(litchi_odf_common::constants::ODF_TEXT)
            .unwrap();
        writer.add_file("content.xml", b"<content/>").unwrap();
        let ordinary = writer.finish_to_bytes().unwrap();
        super::super::reset_opc_probe_count();
        assert_eq!(
            detect_file_format_from_bytes(&ordinary),
            Some(FileFormat::Odt)
        );
        assert_eq!(super::super::opc_probe_count(), 0);
        let mut reader = std::io::Cursor::new(ordinary.clone());
        reader.set_position(3);
        super::super::reset_opc_probe_count();
        assert_eq!(
            detect_format_from_reader(&mut reader),
            Some(FileFormat::Odt)
        );
        assert_eq!(reader.position(), 3);
        assert_eq!(super::super::opc_probe_count(), 0);

        let mut writer = litchi_odf_common::core::PackageWriter::new(
            litchi_odf_common::core::StreamingArchiveLimits::default(),
        );
        writer
            .set_mimetype(litchi_odf_common::constants::ODF_TEXT)
            .unwrap();
        writer.add_file("content.xml", b"<content/>").unwrap();
        writer
            .add_file("[Content_Types].xml", b"<broken/>")
            .unwrap();
        let malformed_catalog = writer.finish_to_bytes().unwrap();
        super::super::reset_opc_probe_count();
        assert_eq!(
            detect_file_format_from_bytes(&malformed_catalog),
            Some(FileFormat::Odt)
        );
        assert_eq!(super::super::opc_probe_count(), 1);

        let mut reader = std::io::Cursor::new(malformed_catalog);
        reader.set_position(3);
        super::super::reset_opc_probe_count();
        assert_eq!(
            detect_format_from_reader(&mut reader),
            Some(FileFormat::Odt)
        );
        assert_eq!(reader.position(), 3);
        assert_eq!(super::super::opc_probe_count(), 1);

        let mut malformed_zip = ordinary;
        malformed_zip.truncate(malformed_zip.len() - 1);
        assert_eq!(detect_file_format_from_bytes(&malformed_zip), None);
    }

    #[test]
    // The families this covers are ODF text, spreadsheet and presentation;
    // an object-format build alone has none of them.
    #[cfg(all(
        any(feature = "odt", feature = "ods", feature = "odp"),
        any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb")
    ))]
    fn packaged_odf_reader_handoff_covers_each_enabled_family_without_opc_probe() {
        let mut cases = Vec::new();
        #[cfg(feature = "odt")]
        cases.push((litchi_odf_common::constants::ODF_TEXT, FileFormat::Odt));
        #[cfg(feature = "ods")]
        cases.push((
            litchi_odf_common::constants::ODF_SPREADSHEET,
            FileFormat::Ods,
        ));
        #[cfg(feature = "odp")]
        cases.push((
            litchi_odf_common::constants::ODF_PRESENTATION,
            FileFormat::Odp,
        ));

        for (mimetype, expected) in cases {
            let mut writer = litchi_odf_common::core::PackageWriter::new(
                litchi_odf_common::core::StreamingArchiveLimits::default(),
            );
            writer.set_mimetype(mimetype).unwrap();
            writer.add_file("content.xml", b"<content/>").unwrap();
            let package = writer.finish_to_bytes().unwrap();
            let mut reader = std::io::Cursor::new(package);
            reader.set_position(5);
            super::super::reset_opc_probe_count();
            assert_eq!(detect_format_from_reader(&mut reader), Some(expected));
            assert_eq!(reader.position(), 5);
            assert_eq!(super::super::opc_probe_count(), 0);
        }
    }

    #[test]
    #[cfg(all(feature = "odt", feature = "docx"))]
    fn catalog_gate_counts_only_canonical_ordinary_odf_as_a_skip() {
        fn zip_entries(entries: &[(&str, &[u8])]) -> Vec<u8> {
            let mut output = std::io::Cursor::new(Vec::new());
            let mut writer = zip::ZipWriter::new(&mut output);
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);
            for (name, value) in entries {
                writer.start_file(*name, options).unwrap();
                writer.write_all(value).unwrap();
            }
            writer.finish().unwrap();
            output.into_inner()
        }

        fn central_record(bytes: &[u8], name: &[u8]) -> usize {
            let mut offset = bytes
                .windows(4)
                .position(|signature| signature == b"PK\x01\x02")
                .unwrap();
            loop {
                let name_len = usize::from(u16::from_le_bytes(
                    bytes[offset + 28..offset + 30].try_into().unwrap(),
                ));
                let extra_len = usize::from(u16::from_le_bytes(
                    bytes[offset + 30..offset + 32].try_into().unwrap(),
                ));
                let comment_len = usize::from(u16::from_le_bytes(
                    bytes[offset + 32..offset + 34].try_into().unwrap(),
                ));
                if &bytes[offset + 46..offset + 46 + name_len] == name {
                    return offset;
                }
                offset += 46 + name_len + extra_len + comment_len;
            }
        }

        fn rename_entry(bytes: &mut [u8], old_name: &[u8], new_name: &[u8]) {
            assert_eq!(old_name.len(), new_name.len());
            let central = central_record(bytes, old_name);
            let central_name_len = usize::from(u16::from_le_bytes(
                bytes[central + 28..central + 30].try_into().unwrap(),
            ));
            assert_eq!(central_name_len, old_name.len());

            let local = usize::try_from(u32::from_le_bytes(
                bytes[central + 42..central + 46].try_into().unwrap(),
            ))
            .unwrap();
            assert_eq!(&bytes[local..local + 4], b"PK\x03\x04");
            let local_name_len = usize::from(u16::from_le_bytes(
                bytes[local + 26..local + 28].try_into().unwrap(),
            ));
            assert_eq!(local_name_len, old_name.len());
            assert_eq!(&bytes[local + 30..local + 30 + local_name_len], old_name);
            assert_eq!(
                &bytes[central + 46..central + 46 + central_name_len],
                old_name
            );

            bytes[local + 30..local + 30 + local_name_len].copy_from_slice(new_name);
            bytes[central + 46..central + 46 + central_name_len].copy_from_slice(new_name);
        }

        fn assert_probe(bytes: &[u8], expected_format: Option<FileFormat>, expected_probes: usize) {
            super::super::reset_opc_probe_count();
            assert_eq!(detect_file_format_from_bytes(bytes), expected_format);
            assert_eq!(super::super::opc_probe_count(), expected_probes);
        }

        fn assert_reader_probe(
            bytes: &[u8],
            expected_format: Option<FileFormat>,
            expected_probes: usize,
        ) {
            super::super::reset_opc_probe_count();
            let mut reader = std::io::Cursor::new(bytes.to_vec());
            reader.set_position(4);
            assert_eq!(detect_format_from_reader(&mut reader), expected_format);
            assert_eq!(super::super::opc_probe_count(), expected_probes);
            assert_eq!(reader.position(), 4);
        }

        fn assert_malformed_probe_counts(bytes: &[u8], expected_probes: usize) {
            super::super::reset_opc_probe_count();
            let _ = detect_file_format_from_bytes(bytes);
            assert_eq!(super::super::opc_probe_count(), expected_probes);

            super::super::reset_opc_probe_count();
            let mut reader = std::io::Cursor::new(bytes.to_vec());
            reader.set_position(4);
            let _ = detect_format_from_reader(&mut reader);
            assert_eq!(super::super::opc_probe_count(), expected_probes);
            assert_eq!(reader.position(), 4);
        }

        let ordinary = zip_entries(&[
            (
                "mimetype",
                litchi_odf_common::constants::ODF_TEXT.as_bytes(),
            ),
            ("content.xml", b"<content/>"),
        ]);
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &ordinary,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            Some(false)
        );
        assert_probe(&ordinary, Some(FileFormat::Odt), 0);
        assert_reader_probe(&ordinary, Some(FileFormat::Odt), 0);

        let mut strict_mimetype_mismatch = ordinary.clone();
        let mimetype_central = central_record(&strict_mimetype_mismatch, b"mimetype");
        strict_mimetype_mismatch[mimetype_central + 10..mimetype_central + 12]
            .copy_from_slice(&8_u16.to_le_bytes());
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &strict_mimetype_mismatch,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            Some(false)
        );
        assert_probe(&strict_mimetype_mismatch, None, 0);
        assert_reader_probe(&strict_mimetype_mismatch, None, 0);

        let alias = zip_entries(&[
            (
                "mimetype",
                litchi_odf_common::constants::ODF_TEXT.as_bytes(),
            ),
            ("./content.xml", b"<content/>"),
        ]);
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &alias,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            None
        );
        assert_probe(&alias, Some(FileFormat::Odt), 1);
        assert_reader_probe(&alias, Some(FileFormat::Odt), 1);

        // zip 8.6 rejects duplicate names at authoring time. Emit two legal,
        // equal-length names, then rewrite one entry's local and central
        // headers so the detector still receives a genuine duplicate ZIP.
        let mut duplicate = zip_entries(&[
            (
                "mimetype",
                litchi_odf_common::constants::ODF_TEXT.as_bytes(),
            ),
            ("content.xm2", b"one"),
            ("content.xml", b"two"),
        ]);
        rename_entry(&mut duplicate, b"content.xm2", b"content.xml");
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &duplicate,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            None
        );
        // Duplicate-member input is deliberately malformed, and the legacy
        // detector does not promise which duplicate a randomized index keeps.
        // The arbitration guarantee here is only that OOXML receives its
        // historical turn and the reader cursor is restored.
        assert_malformed_probe_counts(&duplicate, 1);

        let case_catalog = zip_entries(&[
            (
                "mimetype",
                litchi_odf_common::constants::ODF_TEXT.as_bytes(),
            ),
            ("[content_types].xml", b"<broken/>"),
        ]);
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &case_catalog,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            Some(true)
        );
        assert_probe(&case_catalog, Some(FileFormat::Odt), 1);
        assert_reader_probe(&case_catalog, Some(FileFormat::Odt), 1);

        let mut trailing = ordinary.clone();
        trailing.extend_from_slice(b"trailing");
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &trailing,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            None
        );
        assert_probe(&trailing, Some(FileFormat::Odt), 1);
        assert_reader_probe(&trailing, Some(FileFormat::Odt), 1);

        let mut malformed = ordinary.clone();
        malformed.pop();
        assert_probe(&malformed, None, 1);
        assert_reader_probe(&malformed, None, 1);

        let mut zip64 = ordinary.clone();
        let eocd = zip64
            .windows(4)
            .rposition(|signature| signature == b"PK\x05\x06")
            .unwrap();
        zip64[eocd + 8..eocd + 12].copy_from_slice(&[0xff, 0xff, 0xff, 0xff]);
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &zip64,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            None
        );
        assert_probe(&zip64, None, 1);
        assert_reader_probe(&zip64, None, 1);

        let mut invalid_utf8 = ordinary.clone();
        let central = central_record(&invalid_utf8, b"content.xml");
        invalid_utf8[central + 46] = 0xff;
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &invalid_utf8,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            None
        );
        assert_probe(&invalid_utf8, Some(FileFormat::Odt), 1);
        assert_reader_probe(&invalid_utf8, Some(FileFormat::Odt), 1);

        for flag in [0x0008_u16, 0x0001_u16] {
            let mut flagged = ordinary.clone();
            let central = central_record(&flagged, b"content.xml");
            flagged[central + 8..central + 10].copy_from_slice(&flag.to_le_bytes());
            assert_eq!(
                litchi_odf_common::detect::packaged_has_ooxml_catalog(
                    &flagged,
                    litchi_odf_common::detect::CatalogProbeLimits::default()
                ),
                None
            );
            assert_probe(&flagged, Some(FileFormat::Odt), 1);
            assert_reader_probe(&flagged, Some(FileFormat::Odt), 1);
        }

        let mut prefixed = b"prefix".to_vec();
        prefixed.extend_from_slice(&ordinary);
        assert_eq!(
            litchi_odf_common::detect::packaged_has_ooxml_catalog(
                &prefixed,
                litchi_odf_common::detect::CatalogProbeLimits::default()
            ),
            None
        );
        assert_probe(&prefixed, None, 0);
        assert_reader_probe(&prefixed, None, 0);
    }

    #[test]
    #[cfg(all(feature = "odt", feature = "docx"))]
    fn valid_ooxml_odf_polyglot_keeps_ooxml_precedence() {
        let mut output = std::io::Cursor::new(Vec::new());
        let mut writer = zip::ZipWriter::new(&mut output);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);

        writer.start_file("mimetype", options).unwrap();
        writer
            .write_all(litchi_odf_common::constants::ODF_TEXT.as_bytes())
            .unwrap();
        writer.start_file("[Content_Types].xml", options).unwrap();
        writer
            .write_all(
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
            )
            .unwrap();
        writer.start_file("_rels/.rels", options).unwrap();
        writer
            .write_all(
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
            )
            .unwrap();
        writer.start_file("word/document.xml", options).unwrap();
        writer
            .write_all(br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>"#)
            .unwrap();
        writer.finish().unwrap();

        super::super::reset_opc_probe_count();
        assert_eq!(
            detect_file_format_from_bytes(output.get_ref()),
            Some(FileFormat::Docx)
        );
        assert_eq!(super::super::opc_probe_count(), 1);

        let mut reader = std::io::Cursor::new(output.into_inner());
        reader.set_position(6);
        super::super::reset_opc_probe_count();
        assert_eq!(
            detect_format_from_reader(&mut reader),
            Some(FileFormat::Docx)
        );
        assert_eq!(reader.position(), 6);
        assert_eq!(super::super::opc_probe_count(), 1);
    }

    #[test]
    #[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
    fn test_detect_docx_from_bytes() {
        // Create a minimal ZIP file that looks like a DOCX
        let zip_data = create_minimal_docx_zip();
        let format = detect_file_format_from_bytes(&zip_data);
        assert!(format.is_some());
        assert_eq!(format.unwrap(), FileFormat::Docx);
    }

    #[test]
    #[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
    fn detects_xml_binary_and_macro_enabled_ooxml_families() {
        let cases = [
            (
                "word/document.xml",
                "application/vnd.ms-word.document.macroEnabled.main+xml",
                FileFormat::Docx,
            ),
            (
                "ppt/presentation.xml",
                "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                FileFormat::Pptx,
            ),
            (
                "ppt/presentation.xml",
                "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
                FileFormat::Pptx,
            ),
            (
                "xl/workbook.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                FileFormat::Xlsx,
            ),
            (
                "xl/workbook.xml",
                "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                FileFormat::Xlsx,
            ),
            (
                "xl/workbook.bin",
                "application/vnd.ms-excel.sheet.binary.macroEnabled.main",
                FileFormat::Xlsb,
            ),
        ];

        for (part_name, content_type, expected) in cases {
            let package = create_minimal_ooxml_zip(part_name, content_type);
            assert_eq!(detect_file_format_from_bytes(&package), Some(expected));
        }
    }

    #[test]
    fn test_detect_ole2_from_bytes() {
        // Just having the OLE2 signature is not enough - we need a valid OLE file
        // This test verifies that a file with OLE2 signature that isn't a valid
        // OLE file returns None (as expected)
        let ole2_data = utils::OLE2_SIGNATURE.to_vec();
        let format = detect_file_format_from_bytes(&ole2_data);
        // Should return None because it's not a complete OLE file
        assert!(format.is_none());
    }

    #[test]
    fn detects_short_rtf_reader_and_restores_cursor() {
        let mut reader = std::io::Cursor::new(br#"{\rtf"#.to_vec());
        reader.set_position(2);

        assert_eq!(
            detect_format_from_reader(&mut reader),
            Some(FileFormat::Rtf)
        );
        assert_eq!(reader.position(), 2);
    }

    #[cfg(feature = "rtf")]
    #[test]
    fn rtf_detection_applies_exact_input_limits_to_every_entry_point() {
        let plain = br"{\rtf1\ansi Bounded transport\par}";
        let mut sources = vec![plain.to_vec()];
        for use_lzfu in [false, true] {
            sources.push(
                litchi_rtf::transport::compress(
                    plain,
                    use_lzfu,
                    litchi_rtf::transport::CompressionLimits::default(),
                )
                .unwrap(),
            );
        }
        for bytes in sources {
            let mut file = tempfile::NamedTempFile::new().unwrap();
            Write::write_all(&mut file, &bytes).unwrap();
            for ceiling in [bytes.len(), bytes.len() - 1] {
                let rtf = litchi_rtf::SourceLimits::builder()
                    .max_input_bytes(ceiling)
                    .unwrap()
                    .build()
                    .unwrap();
                let limits = SourceLimits::new().rtf_source_limits(rtf);
                let expected = (ceiling == bytes.len()).then_some(FileFormat::Rtf);
                assert_eq!(
                    super::detect_file_format_from_bytes(&bytes, &limits),
                    expected
                );
                assert_eq!(detect_file_format(file.path(), &limits), expected);
                let mut reader = std::io::Cursor::new(&bytes);
                reader.set_position(3);
                assert_eq!(
                    super::detect_format_from_reader(&mut reader, &limits),
                    expected
                );
                assert_eq!(reader.position(), 3);
                assert_eq!(
                    crate::detect::detect_format_smart(bytes.clone(), &limits)
                        .map(|value| value.format()),
                    expected,
                );
                #[cfg(all(
                    any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
                    any(unix, windows)
                ))]
                assert_eq!(
                    detect_and_prepare(file.path(), &limits).map(|value| value.format()),
                    expected,
                );
            }
        }
    }

    #[cfg(feature = "rtf")]
    #[test]
    fn detects_compressed_rtf_bytes_and_reader_without_moving_reader_cursor() {
        let source = br#"{\rtf1\ansi Compressed RTF\par}"#;
        for use_lzfu in [true, false] {
            let compressed = litchi_rtf::transport::compress(
                source,
                use_lzfu,
                litchi_rtf::transport::CompressionLimits::default(),
            )
            .unwrap();

            assert_eq!(
                detect_file_format_from_bytes(&compressed),
                Some(FileFormat::Rtf)
            );

            let mut reader = std::io::Cursor::new(compressed);
            reader.set_position(3);
            assert_eq!(
                detect_format_from_reader(&mut reader),
                Some(FileFormat::Rtf)
            );
            assert_eq!(reader.position(), 3);
        }

        // A ZIP local header can carry the LZFu marker at offset eight. The
        // container signature must retain precedence in both detector APIs,
        // including an rtf-only build where ZIP owners are feature-elided.
        let mut zip_polyglot = b"PK\x03\x04\x00\x00\x00\x00".to_vec();
        zip_polyglot.extend_from_slice(b"LZFu");
        assert_eq!(detect_file_format_from_bytes(&zip_polyglot), None);

        let mut zip_reader = std::io::Cursor::new(zip_polyglot);
        zip_reader.set_position(2);
        assert_eq!(detect_format_from_reader(&mut zip_reader), None);
        assert_eq!(zip_reader.position(), 2);

        // Apply the same regression to the eight-byte OLE2 signature. An
        // invalid OLE candidate must not fall through to compressed RTF.
        let mut ole_polyglot = utils::OLE2_SIGNATURE.to_vec();
        ole_polyglot.extend_from_slice(b"LZFu");
        assert_eq!(detect_file_format_from_bytes(&ole_polyglot), None);

        let mut ole_reader = std::io::Cursor::new(ole_polyglot);
        ole_reader.set_position(1);
        assert_eq!(detect_format_from_reader(&mut ole_reader), None);
        assert_eq!(ole_reader.position(), 1);
    }

    // Helper function to create a minimal DOCX-like ZIP for testing
    #[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
    fn create_minimal_docx_zip() -> Vec<u8> {
        create_minimal_ooxml_zip(
            "word/document.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        )
    }

    #[cfg(any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"))]
    fn create_minimal_ooxml_zip(part_name: &str, content_type: &str) -> Vec<u8> {
        use crate::opc::PackURI;
        use crate::opc::phys_pkg::PhysPkgWriter;

        let mut writer = PhysPkgWriter::new();
        let content_types = format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/octet-stream"/><Override PartName="/{part_name}" ContentType="{content_type}"/></Types>"#
        );

        writer
            .write(
                &PackURI::new("/[Content_Types].xml").unwrap(),
                content_types.as_bytes(),
            )
            .unwrap();

        let relationships = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="{part_name}"/></Relationships>"#
        );
        writer
            .write(
                &PackURI::new("/_rels/.rels").unwrap(),
                relationships.as_bytes(),
            )
            .unwrap();

        writer
            .write(
                &PackURI::new(format!("/{part_name}")).unwrap(),
                b"office data",
            )
            .unwrap();

        writer.finish().unwrap()
    }
}
