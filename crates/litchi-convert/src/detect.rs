//! Source format recognition for the byte-level entry points.
//!
//! The workspace's full detector lives in `litchi-ops`, which will itself
//! call this crate, so this module repeats only the classifications a
//! conversion needs: the host stream of an OLE2 compound file, the main
//! part content type of an OPC package and, in a build with the matching
//! feature, the MIME type of an `OpenDocument` package or flat XML document
//! and the header of an RTF document. All follow the same rules as the
//! `litchi-ops` detector. A format whose feature is disabled is not
//! recognized at all, so such a source is refused as unknown.

use std::io::Cursor;

use litchi_core::FileFormat;
use litchi_core::detection::utils::ZIP_SIGNATURE;
use litchi_opc::constants::content_type as ct;

/// The format of `bytes`, if it is one this build converts.
#[cfg(test)]
pub(crate) fn detect(bytes: &[u8]) -> Option<FileFormat> {
    match detect_kind(bytes, &crate::Options::new()) {
        Some(Detection::Format(format)) => Some(format),
        Some(Detection::Encrypted) | None => None,
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Detection {
    Format(FileFormat),
    Encrypted,
}

pub(crate) fn detect_kind(bytes: &[u8], options: &crate::Options) -> Option<Detection> {
    if litchi_cfb::is_ole_file(bytes) {
        return detect_ole2(bytes);
    }
    if bytes.starts_with(ZIP_SIGNATURE) {
        // The OPC classification keeps precedence over an `OpenDocument`
        // `mimetype` member in the same archive.
        return detect_opc(bytes)
            .or_else(|| detect_odf(bytes, options))
            .map(Detection::Format);
    }
    // A Word-family file stored without a compound file.
    #[cfg(feature = "word")]
    if litchi_doc::is_flat_word_file(bytes) {
        return Some(Detection::Format(FileFormat::Doc));
    }
    // An Excel 2.x-4.0 file is a bare BIFF record stream; the XLS reader
    // reads the Excel 4.0 worksheets among them.
    #[cfg(feature = "sheet")]
    if litchi_xls::biff4::is_bare_stream(bytes) {
        return Some(Detection::Format(FileFormat::Xls));
    }
    // A flat `OpenDocument` XML document.
    if let Some(format) = detect_odf(bytes, options) {
        return Some(Detection::Format(format));
    }
    #[cfg(feature = "rtf")]
    if litchi_core::detection::rtf::detect_rtf_format(bytes) == Some(FileFormat::Rtf) {
        return Some(Detection::Format(FileFormat::Rtf));
    }
    None
}

/// The `OpenDocument` format of a package or flat XML document, by its
/// MIME type, when this build converts that format. A template MIME type
/// names its document format.
#[cfg(any(feature = "odt", feature = "ods", feature = "odp"))]
fn detect_odf(bytes: &[u8], options: &crate::Options) -> Option<FileFormat> {
    use litchi_odf_common::detect::{DEFAULT_MAX_INPUT_BYTES, Limits};
    let ceiling = options.limits.max_input_bytes.min(DEFAULT_MAX_INPUT_BYTES);
    litchi_odf_common::detect::bytes(bytes, Limits::new(ceiling))
        .ok()
        .flatten()
        .filter(|format| crate::convert::family(*format).is_some())
}

#[cfg(not(any(feature = "odt", feature = "ods", feature = "odp")))]
const fn detect_odf(_bytes: &[u8], _options: &crate::Options) -> Option<FileFormat> {
    None
}

fn detect_ole2(bytes: &[u8]) -> Option<Detection> {
    let file =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default()).ok()?;
    // An encrypted OOXML package is no legacy document, even beside the stub
    // `WordDocument` stream Word writes next to it.
    if file.exists(&["EncryptionInfo"]) && file.exists(&["EncryptedPackage"]) {
        return Some(Detection::Encrypted);
    }
    if file.exists(&["WordDocument"]) {
        Some(Detection::Format(FileFormat::Doc))
    } else if file.exists(&["PowerPoint Document"]) || file.exists(&["PP40"]) {
        // A `PP40` stream holds a PowerPoint 4.0 presentation.
        Some(Detection::Format(FileFormat::Ppt))
    } else if file.exists(&["Workbook"]) || file.exists(&["Book"]) {
        Some(Detection::Format(FileFormat::Xls))
    } else {
        None
    }
}

fn detect_opc(bytes: &[u8]) -> Option<FileFormat> {
    let catalog = litchi_opc::probe_package_catalog_from_reader(
        &mut Cursor::new(bytes),
        litchi_opc::SourceLimits::default(),
    )
    .ok()?;
    let mut found = None;
    for content_type in catalog.part_content_types() {
        let Some(format) = format_for_main_content_type(content_type) else {
            continue;
        };
        // A polyglot package declaring two main parts is ambiguous.
        match found {
            None => found = Some(format),
            Some(previous) if previous == format => {},
            Some(_) => return None,
        }
    }
    found
}

fn format_for_main_content_type(content_type: &str) -> Option<FileFormat> {
    let is = |candidates: &[&str]| {
        candidates
            .iter()
            .any(|candidate| content_type.eq_ignore_ascii_case(candidate))
    };
    if is(&[
        ct::WML_DOCUMENT_MAIN,
        ct::WML_TEMPLATE_MAIN,
        ct::WML_DOCUMENT_MACRO_MAIN,
        ct::WML_TEMPLATE_MACRO_MAIN,
    ]) {
        Some(FileFormat::Docx)
    } else if is(&[
        ct::PML_PRESENTATION_MAIN,
        ct::PML_SLIDESHOW_MAIN,
        ct::PML_TEMPLATE_MAIN,
        ct::PML_PRES_MACRO_MAIN,
        ct::PML_SLIDESHOW_MACRO_MAIN,
        ct::PML_TEMPLATE_MACRO_MAIN,
    ]) {
        Some(FileFormat::Pptx)
    } else if is(&[ct::XLSB_BIN]) {
        Some(FileFormat::Xlsb)
    } else if is(&[
        ct::SML_SHEET_MAIN,
        ct::SML_TEMPLATE_MAIN,
        ct::SML_SHEET_MACRO_MAIN,
        ct::SML_TEMPLATE_MACRO_MAIN,
    ]) {
        Some(FileFormat::Xlsx)
    } else {
        None
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn fixture(relative: &str) -> Vec<u8> {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office")
            .join(relative);
        std::fs::read(&path).unwrap_or_else(|error| panic!("{}: {error}", path.display()))
    }

    #[test]
    fn recognizes_every_native_office_format() {
        for (relative, format) in [
            ("word/word-text-structure.doc", FileFormat::Doc),
            ("word/word-text-structure.docx", FileFormat::Docx),
            ("excel/excel-values-formulas-chart.xls", FileFormat::Xls),
            ("excel/excel-values-formulas-chart.xlsx", FileFormat::Xlsx),
            ("excel/excel-values-formulas-chart.xlsb", FileFormat::Xlsb),
            ("powerpoint/powerpoint-text-table.ppt", FileFormat::Ppt),
            ("powerpoint/powerpoint-text-table.pptx", FileFormat::Pptx),
        ] {
            assert_eq!(detect(&fixture(relative)), Some(format), "{relative}");
        }
    }

    #[cfg(feature = "word")]
    #[test]
    fn recognizes_a_flat_word_file() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/govdocs1/doc/883207.doc");
        let bytes = std::fs::read(&path).unwrap();
        assert_eq!(detect(&bytes), Some(FileFormat::Doc));
    }
    #[cfg(feature = "sheet")]
    #[test]
    fn recognizes_an_excel4_worksheet() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/govdocs1/xls/107188.xls");
        let bytes = std::fs::read(&path).unwrap();
        assert_eq!(detect(&bytes), Some(FileFormat::Xls));
    }

    fn odf_fixture(relative: &str) -> Vec<u8> {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(relative);
        std::fs::read(&path).unwrap_or_else(|error| panic!("{}: {error}", path.display()))
    }

    #[test]
    fn recognizes_odf_and_rtf_only_with_their_features() {
        for (relative, format, enabled) in [
            (
                "odf/odt/table-cell-column-span.odt",
                FileFormat::Odt,
                cfg!(feature = "odt"),
            ),
            (
                "odf/odt/note-nested.fodt",
                FileFormat::Odt,
                cfg!(feature = "odt"),
            ),
            (
                "odf/ods/grid-padding-package.ods",
                FileFormat::Ods,
                cfg!(feature = "ods"),
            ),
            (
                "odf/ods/grid-padding.fods",
                FileFormat::Ods,
                cfg!(feature = "ods"),
            ),
            (
                "odf/odp/cellspan.odp",
                FileFormat::Odp,
                cfg!(feature = "odp"),
            ),
            (
                "microsoft-office/word/word-rtf-minimal.rtf",
                FileFormat::Rtf,
                cfg!(feature = "rtf"),
            ),
        ] {
            let expected = enabled.then_some(format);
            assert_eq!(detect(&odf_fixture(relative)), expected, "{relative}");
        }
    }

    #[cfg(feature = "ods")]
    #[test]
    fn odf_probe_uses_the_conversion_input_ceiling() {
        let input = odf_fixture("odf/ods/grid-padding-package.ods");
        let options = crate::Options::new().limits(crate::Limits::new().max_input_bytes(4));
        assert_eq!(detect_odf(&input, &options), None);
        assert_eq!(
            detect_odf(&input, &crate::Options::new()),
            Some(FileFormat::Ods)
        );
    }

    #[test]
    fn office_packages_are_never_taken_for_odf() {
        for relative in [
            "word/word-text-structure.docx",
            "excel/excel-values-formulas-chart.xlsx",
            "powerpoint/powerpoint-text-table.pptx",
        ] {
            let detected = detect(&fixture(relative));
            assert!(
                !matches!(
                    detected,
                    Some(FileFormat::Odt | FileFormat::Ods | FileFormat::Odp)
                ),
                "{relative}"
            );
        }
    }

    #[test]
    fn rejects_non_office_bytes() {
        assert_eq!(detect(b"plain text"), None);
        assert_eq!(detect(&[]), None);
    }
}
