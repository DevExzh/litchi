//! `File::tolerance_report` exposes the owning format crate's repair report.
//!
//! Each format opens one defect-carrying file through `litchi::open` (and
//! `litchi::open_bytes` where the facade test covered both routes) and
//! asserts the repair is listed, and one conformant file and asserts a clean
//! report. These tests were ported from the facade's `Document`,
//! `Presentation` and `Workbook` types; the fixtures and expected repairs
//! are unchanged.

#![cfg(litchi_unified)]
#![allow(
    clippy::expect_used,
    clippy::unwrap_used,
    reason = "test assertions panic on failure by design"
)]
#![cfg_attr(
    not(all(
        feature = "doc",
        feature = "docx",
        feature = "rtf",
        feature = "odt",
        feature = "ppt",
        feature = "pptx",
        feature = "odp",
        feature = "xls",
        feature = "xlsx",
        feature = "xlsb",
        feature = "ods"
    )),
    allow(
        dead_code,
        unused_imports,
        reason = "helpers are shared by feature-gated tests"
    )
)]

use std::io::{Cursor, Read, Write};
use std::path::{Path, PathBuf};

fn fixture(relative: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative)
}

/// Rewrite a ZIP package: `patch` may replace a member's bytes, and the
/// `mimetype` member (when present) is written first, compressed with
/// `mimetype_method`. Every other member is deflated.
fn rezip(
    source: &Path,
    mimetype_method: zip::CompressionMethod,
    patch: impl Fn(&str, Vec<u8>) -> Vec<u8>,
) -> Vec<u8> {
    let bytes = std::fs::read(source).expect("fixture");
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("zip fixture");
    let mut members = Vec::new();
    for index in 0..archive.len() {
        let mut member = archive.by_index(index).expect("member");
        if member.is_dir() {
            continue;
        }
        let name = member.name().expect("valid ZIP member name").into_owned();
        let mut data = Vec::new();
        member.read_to_end(&mut data).expect("member bytes");
        let data = patch(&name, data);
        members.push((name, data));
    }
    members.sort_by_key(|(name, _)| name != "mimetype");
    let mut output = Cursor::new(Vec::new());
    let mut writer = zip::ZipWriter::new(&mut output);
    for (name, data) in members {
        let method = if name == "mimetype" {
            mimetype_method
        } else {
            zip::CompressionMethod::Deflated
        };
        writer
            .start_file(
                name,
                zip::write::SimpleFileOptions::default().compression_method(method),
            )
            .expect("start member");
        writer.write_all(&data).expect("member bytes");
    }
    writer.finish().expect("finish zip");
    output.into_inner()
}

/// Drop the `xsi:type` producer annotation from the core-properties dates
/// (OPC M4.5), which the reader repairs as `MissingDateType`.
fn strip_core_date_types(name: &str, data: Vec<u8>) -> Vec<u8> {
    if name != "docProps/core.xml" {
        return data;
    }
    let xml = String::from_utf8(data).expect("UTF-8 core properties");
    assert!(xml.contains(r#" xsi:type="dcterms:W3CDTF""#), "{xml}");
    xml.replace(r#" xsi:type="dcterms:W3CDTF""#, "")
        .into_bytes()
}

fn write_temp(directory: &tempfile::TempDir, name: &str, bytes: &[u8]) -> PathBuf {
    let path = directory.path().join(name);
    std::fs::write(&path, bytes).expect("write fixture");
    path
}

/// Open `path` through the unified opener.
fn open(path: &Path) -> litchi::File {
    litchi::open(path).unwrap_or_else(|error| panic!("{}: {error:?}", path.display()))
}

/// Open the bytes of `path` through the unified opener.
fn open_bytes(path: &Path) -> litchi::File {
    litchi::open_bytes(std::fs::read(path).expect("fixture"))
        .unwrap_or_else(|error| panic!("{} (bytes): {error:?}", path.display()))
}

fn assert_clean(report: &litchi::ToleranceReport) {
    assert!(report.is_tracked());
    assert!(report.is_clean(), "{report:?}");
    assert_eq!(report.total(), 0);
    assert_eq!(report.unrecorded(), 0);
    assert!(report.repairs().is_empty());
}

fn assert_repaired(report: &litchi::ToleranceReport, repair: &str) {
    assert!(!report.is_clean(), "{report:?}");
    assert!(report.total() >= 1, "{report:?}");
    assert!(
        report.repairs().contains(&repair),
        "expected {repair:?} in {:?}",
        report.repairs()
    );
}

#[cfg(feature = "ooxml-common")]
fn core_properties_defect(
    defect: litchi::ooxml_common::leniency::CorePropertiesDefect,
) -> litchi::ooxml_common::leniency::Defect {
    litchi::ooxml_common::leniency::Defect::CoreProperties(defect)
}

// ---------------------------------------------------------------- documents

#[cfg(feature = "doc")]
#[test]
fn doc_repairs_are_reported_through_the_document_facade() {
    let document = open(&fixture("ole/doc/watermark.doc"));
    let report = document.tolerance_report().expect("report");
    assert_eq!(report.format(), litchi::FileFormat::Doc);
    let litchi::ToleranceReport::Doc(doc) = &report else {
        panic!("expected a DOC report: {report:?}");
    };
    assert!(
        doc.defects()
            .iter()
            .any(|entry| matches!(entry.defect, litchi::doc::Defect::Bookmark(_))),
        "{doc:?}"
    );

    let clean = open(&fixture(
        "libreoffice-core/embeddedobj/qa/cppunit/data/insert-file-config.doc",
    ));
    assert_clean(&clean.tolerance_report().expect("report"));
}

#[cfg(all(feature = "docx", feature = "ooxml-common"))]
#[test]
fn docx_core_properties_repairs_are_reported_through_the_document_facade() {
    use litchi::ooxml_common::leniency::CorePropertiesDefect;

    let path = fixture(
        "poi/test-data/openxml4j/OPCCompliance_CoreProperties_LimitedXSITypeAttribute_NotPresentFAIL.docx",
    );
    // Filesystem open and byte open (both deferred, source-backed parts).
    for document in [open(&path), open_bytes(&path)] {
        // Twice: a deferred metadata read is recorded once, not per call.
        let _ = document.metadata().expect("metadata");
        for _ in 0..2 {
            let report = document.tolerance_report().expect("report");
            let litchi::ToleranceReport::Docx(docx) = &report else {
                panic!("expected a DOCX report: {report:?}");
            };
            let missing = docx
                .defects()
                .iter()
                .filter(|entry| {
                    entry.defect
                        == litchi::docx::Defect::Properties(core_properties_defect(
                            CorePropertiesDefect::MissingDateType,
                        ))
                })
                .count();
            assert_eq!(missing, 1, "{docx:?}");
        }
    }

    let clean_path = fixture("libreoffice-core/oox/qa/unit/data/chart-data-label-char-color.docx");
    assert_clean(&open(&clean_path).tolerance_report().expect("report"));
    assert_clean(&open_bytes(&clean_path).tolerance_report().expect("report"));
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_repairs_are_reported_through_the_document_facade() {
    let document = open(&fixture(
        "libreoffice-core/sw/qa/extras/rtfexport/data/tdf108955.rtf",
    ));
    let report = document.tolerance_report().expect("report");
    assert!(matches!(report, litchi::ToleranceReport::Rtf(_)));
    assert_repaired(
        &report,
        "ignored the content after the root group's closing brace",
    );

    let clean = open(&fixture(
        "libreoffice-core/sw/qa/extras/layout/data/A020-min.rtf",
    ));
    assert_clean(&clean.tolerance_report().expect("report"));
}

#[cfg(feature = "odf-common")]
fn assert_mimetype_deflated(report: &litchi::odf_common::ToleranceReport) {
    assert!(
        report.defects().iter().any(|entry| entry.defect
            == litchi::odf_common::Defect::Package(
                litchi::odf_common::PackageDefect::MimetypeDeflated
            )),
        "{report:?}"
    );
}

#[cfg(feature = "odt")]
#[test]
fn odt_repairs_are_reported_through_the_document_facade() {
    let source = fixture("odfpy/tests/examples/simpletable.odt");
    let directory = tempfile::tempdir().unwrap();
    let deflated = write_temp(
        &directory,
        "deflated.odt",
        &rezip(&source, zip::CompressionMethod::Deflated, |_, data| data),
    );
    let report = open(&deflated).tolerance_report().expect("report");
    let litchi::ToleranceReport::Odt(odt) = &report else {
        panic!("expected an ODT report: {report:?}");
    };
    assert_mimetype_deflated(odt);

    assert_clean(&open(&source).tolerance_report().expect("report"));
}

/// The Pages leaf keeps no repair report: a `File::Pages` reports an untracked
/// report that names the format.
#[cfg(feature = "pages")]
#[test]
fn pages_reports_are_untracked() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/iwork/pages/basic.pages"
    );
    let report = litchi::open(path)
        .unwrap()
        .tolerance_report()
        .expect("report");
    assert_eq!(
        report,
        litchi::ToleranceReport::Untracked(litchi::FileFormat::Pages)
    );
    assert!(!report.is_tracked());
    assert!(!report.is_clean());
    assert_eq!(report.total(), 0);
}

// ------------------------------------------------------------ presentations

#[cfg(feature = "ppt")]
#[test]
fn ppt_repairs_are_reported_through_the_presentation_facade() {
    let presentation = open(&fixture("poi/test-data/slideshow/45543.ppt"));
    let report = presentation.tolerance_report().expect("report");
    assert!(matches!(report, litchi::ToleranceReport::Ppt(_)));
    assert_repaired(&report, "ignored the nonzero reserved or padding bytes");

    let clean = open(&fixture("ole/ppt/empty.ppt"));
    assert_clean(&clean.tolerance_report().expect("report"));
}

#[cfg(all(feature = "pptx", feature = "ooxml-common"))]
#[test]
fn pptx_core_properties_repairs_are_reported_through_the_presentation_facade() {
    use litchi::ooxml_common::leniency::CorePropertiesDefect;

    let source = fixture("libreoffice-core/oox/qa/unit/data/shape-text-alignment.pptx");
    let patched = rezip(
        &source,
        zip::CompressionMethod::Deflated,
        strip_core_date_types,
    );
    let directory = tempfile::tempdir().unwrap();
    let path = write_temp(&directory, "missing-date-type.pptx", &patched);
    let expected = litchi::pptx::Defect::Properties(core_properties_defect(
        CorePropertiesDefect::MissingDateType,
    ));
    for presentation in [
        open(&path),
        litchi::open_bytes(patched.clone()).expect("bytes"),
    ] {
        let _ = presentation.metadata().expect("metadata");
        let report = presentation.tolerance_report().expect("report");
        let litchi::ToleranceReport::Pptx(pptx) = &report else {
            panic!("expected a PPTX report: {report:?}");
        };
        let missing = pptx
            .defects()
            .iter()
            .filter(|entry| entry.defect == expected)
            .count();
        assert_eq!(missing, 1, "{pptx:?}");
    }

    assert_clean(&open(&source).tolerance_report().expect("report"));
    assert_clean(&open_bytes(&source).tolerance_report().expect("report"));
}

#[cfg(feature = "odp")]
#[test]
fn odp_repairs_are_reported_through_the_presentation_facade() {
    let source = fixture("libreoffice-core/sd/qa/unit/data/odp/ole_icon.odp");
    let directory = tempfile::tempdir().unwrap();
    let deflated = write_temp(
        &directory,
        "deflated.odp",
        &rezip(&source, zip::CompressionMethod::Deflated, |_, data| data),
    );
    let report = open(&deflated).tolerance_report().expect("report");
    let litchi::ToleranceReport::Odp(odp) = &report else {
        panic!("expected an ODP report: {report:?}");
    };
    assert_mimetype_deflated(odp);

    assert_clean(&open(&source).tolerance_report().expect("report"));
}

// ---------------------------------------------------------------- workbooks

#[cfg(feature = "xls")]
#[test]
fn xls_repairs_are_reported_through_the_workbook_facade() {
    let path = fixture("ole/xls/WithCustomViews.xls");
    for workbook in [open(&path), open_bytes(&path)] {
        let report = workbook.tolerance_report().expect("report");
        assert!(matches!(report, litchi::ToleranceReport::Xls(_)));
        assert_repaired(&report, "ignored the nonzero reserved or padding bytes");
    }

    let clean = fixture("libreoffice-core/chart2/qa/extras/data/xls/chart.xls");
    assert_clean(&open(&clean).tolerance_report().expect("report"));
    assert_clean(&open_bytes(&clean).tolerance_report().expect("report"));
}

#[cfg(feature = "xlsx")]
#[test]
fn xlsx_core_properties_repairs_are_reported_through_the_workbook_facade() {
    use litchi::ooxml_common::leniency::CorePropertiesDefect;

    fn properties_count(report: &litchi::ToleranceReport, defect: CorePropertiesDefect) -> usize {
        let litchi::ToleranceReport::Xlsx(xlsx) = report else {
            panic!("expected an XLSX report: {report:?}");
        };
        let expected = litchi::xlsx::Defect::Properties(core_properties_defect(defect));
        xlsx.defects()
            .iter()
            .filter(|entry| entry.defect == expected)
            .count()
    }

    // A core-properties part no relationship selects.
    let orphaned = fixture("ooxml/xlsx/universal-content.xlsx");
    for workbook in [open(&orphaned), open_bytes(&orphaned)] {
        let report = workbook.tolerance_report().expect("report");
        assert_eq!(
            properties_count(&report, CorePropertiesDefect::OrphanedPart),
            1,
            "{report:?}"
        );
    }

    // A core-properties body deviation (dates without `xsi:type`).
    let clean = fixture("libreoffice-core/chart2/qa/extras/data/xlsx/boxWhisker.xlsx");
    let patched = rezip(
        &clean,
        zip::CompressionMethod::Deflated,
        strip_core_date_types,
    );
    let directory = tempfile::tempdir().unwrap();
    let path = write_temp(&directory, "missing-date-type.xlsx", &patched);
    for workbook in [
        open(&path),
        litchi::open_bytes(patched.clone()).expect("bytes"),
    ] {
        let metadata = workbook.metadata().expect("metadata");
        assert!(metadata.expect("XLSX metadata").created.is_some());
        let report = workbook.tolerance_report().expect("report");
        assert!(
            properties_count(&report, CorePropertiesDefect::MissingDateType) >= 1,
            "{report:?}"
        );
    }

    for workbook in [open(&clean), open_bytes(&clean)] {
        let _ = workbook.text().expect("text");
        assert_clean(&workbook.tolerance_report().expect("report"));
    }
}

#[cfg(feature = "xlsb")]
#[test]
fn xlsb_core_properties_repairs_are_reported_through_the_workbook_facade() {
    use litchi::ooxml_common::leniency::CorePropertiesDefect;

    let path = fixture("ooxml/xlsb/universal-content.xlsb");
    let expected = litchi::xlsb::Defect::Properties(core_properties_defect(
        CorePropertiesDefect::DuplicatePart,
    ));
    for workbook in [open(&path), open_bytes(&path)] {
        let report = workbook.tolerance_report().expect("report");
        let litchi::ToleranceReport::Xlsb(xlsb) = &report else {
            panic!("expected an XLSB report: {report:?}");
        };
        let duplicates = xlsb
            .defects()
            .iter()
            .filter(|entry| entry.defect() == expected)
            .count();
        assert_eq!(duplicates, 1, "{xlsb:?}");
        let entry = xlsb
            .defects()
            .iter()
            .find(|entry| entry.defect() == expected)
            .unwrap();
        assert!(entry.part().is_some(), "{entry:?}");
    }

    let clean = fixture("libreoffice-core/sc/qa/unit/data/xlsb/tdf108017_calcProtection.xlsb");
    for workbook in [open(&clean), open_bytes(&clean)] {
        let _ = workbook.text().expect("text");
        assert_clean(&workbook.tolerance_report().expect("report"));
    }
}

#[cfg(feature = "ods")]
#[test]
fn ods_repairs_are_reported_through_the_workbook_facade() {
    let source = fixture("libreoffice-core/sc/qa/extras/testdocuments/ScDatabaseRangeObj.ods");
    let deflated = rezip(&source, zip::CompressionMethod::Deflated, |_, data| data);
    let directory = tempfile::tempdir().unwrap();
    let path = write_temp(&directory, "deflated.ods", &deflated);
    for workbook in [
        open(&path),
        litchi::open_bytes(deflated.clone()).expect("bytes"),
    ] {
        let report = workbook.tolerance_report().expect("report");
        let litchi::ToleranceReport::Ods(ods) = &report else {
            panic!("expected an ODS report: {report:?}");
        };
        assert_mimetype_deflated(ods);
    }

    assert_clean(&open(&source).tolerance_report().expect("report"));
}

// ------------------------------------------------- unreadable property sets

/// A copy of the compound file at `path` whose `\u{5}SummaryInformation`
/// stream is in the container but is not a property set: its byte-order
/// mark is cleared.
#[cfg(feature = "cfb")]
fn malformed_summary_information(path: &Path) -> Vec<u8> {
    let mut bytes = std::fs::read(path).expect("fixture");
    let file = litchi::cfb::OleFile::open(
        Cursor::new(bytes.clone()),
        litchi::cfb::OleFileLimits::default(),
    )
    .expect("compound file");
    let entry = file
        .list_directory_entries(&[])
        .expect("directory")
        .into_iter()
        .find(|entry| entry.name == "\u{5}SummaryInformation")
        .expect("SummaryInformation stream");
    assert!(!entry.is_minifat, "the stream is in regular sectors");
    let offset = (usize::try_from(entry.start_sector).expect("sector") + 1) * 512;
    assert_eq!(&bytes[offset..offset + 2], &[0xFE, 0xFF]);
    bytes[offset..offset + 2].copy_from_slice(&[0, 0]);
    bytes
}

/// A DOC, XLS or PPT file whose `\u{5}SummaryInformation` stream is not a
/// property set opens, and its tolerance report lists the stream read past.
#[cfg(all(feature = "doc", feature = "xls", feature = "ppt"))]
#[test]
fn unreadable_property_sets_are_reported_through_the_facade() {
    for (fixture_path, format) in [
        ("ole/doc/Lists.doc", litchi::FileFormat::Doc),
        ("govdocs1/xls/216485.xls", litchi::FileFormat::Xls),
        ("govdocs1/ppt/123307.ppt", litchi::FileFormat::Ppt),
    ] {
        let pristine = fixture(fixture_path);
        let expected = open(&pristine).text().expect("text");
        let bytes = malformed_summary_information(&pristine);
        let file = litchi::open_bytes(bytes).expect("the file opens");
        assert_eq!(file.text().expect("text"), expected, "{fixture_path}");
        let report = file.tolerance_report().expect("report");
        assert_eq!(report.format(), format);
        assert_repaired(
            &report,
            "read past the unreadable stream; its metadata reads as absent",
        );
    }
}
