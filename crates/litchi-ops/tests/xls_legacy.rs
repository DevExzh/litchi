//! Excel 4.0 worksheets and Excel 5.0/95 workbooks through the unified API:
//! they open as XLS, read like any other XLS, refuse every edit by name,
//! save their untouched source byte for byte, and convert to XLSX.
#![cfg(feature = "xls")]

use std::path::PathBuf;

use litchi_core::FileFormat;
use litchi_ops::capabilities::{Support, Verb};
use litchi_ops::{Code, ToleranceReport, open, open_bytes, props};

/// The Excel 4.0 worksheets and the Excel 5.0/95 workbook of the fixtures,
/// each with a phrase of its text and its version's name.
const FIXTURES: [(&str, &str, &str); 3] = [
    ("107188.xls", "FAA BUDGET AUTHORITY", "Excel 4.0"),
    ("618148.xls", "Ka predicted", "Excel 4.0"),
    ("600796.xls", "SPTR S-BAND ANTENNA", "Excel 5.0/95"),
];

fn fixture(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/xls")
        .join(name)
}

fn assert_read_only(error: &litchi_ops::Error, version: &str) {
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    let message = error.message();
    assert!(message.contains(version), "{message}");
    assert!(message.contains("read-only"), "{message}");
    assert!(
        error.suggestion().is_some_and(|text| text.contains("XLSX")),
        "the refusal names the conversion: {error}"
    );
}

#[test]
fn legacy_workbooks_open_as_xls_and_read() {
    for (name, phrase, _) in FIXTURES {
        for file in [
            open(fixture(name)).unwrap(),
            open_bytes(std::fs::read(fixture(name)).unwrap()).unwrap(),
        ] {
            assert_eq!(file.format(), Some(FileFormat::Xls), "{name}");
            assert!(file.text().unwrap().contains(phrase), "{name}");
            assert!(file.get("/sheet[1]/A1").is_ok(), "{name}");
            let ToleranceReport::Xls(report) = file.tolerance_report().unwrap() else {
                panic!("{name}: an XLS report");
            };
            assert!(
                report.defects().iter().any(|entry| matches!(
                    entry.defect(),
                    litchi_xls::Defect::Biff4(_) | litchi_xls::Defect::Biff5(_)
                )),
                "{name}: the legacy read findings reach the unified report"
            );
            let capabilities = file.capabilities();
            for verb in [Verb::Set, Verb::Add, Verb::Remove] {
                assert!(
                    !matches!(capabilities.verb(verb), Support::Supported),
                    "{name}: {verb:?} is refused"
                );
            }
            assert!(
                matches!(capabilities.verb(Verb::Save), Support::Supported),
                "{name}: a no-op save is offered"
            );
        }
    }
    let detected = litchi_ops::detect::detect_file_format_from_bytes(
        &std::fs::read(fixture("107188.xls")).unwrap(),
        &litchi_ops::detect::SourceLimits::default(),
    );
    assert_eq!(detected, Some(FileFormat::Xls));
}

#[test]
fn legacy_edits_refuse_by_version_and_saves_keep_the_source() {
    for (name, _, version) in FIXTURES {
        let original = std::fs::read(fixture(name)).unwrap();
        let file = open(fixture(name)).unwrap();
        let directory = tempfile::tempdir().unwrap();
        assert_eq!(file.to_bytes().unwrap(), original, "{name}");
        let mut written = Vec::new();
        file.write_to(&mut written).unwrap();
        assert_eq!(written, original, "{name}");
        let copy = directory.path().join("copy.xls");
        file.save_as(&copy).unwrap();
        assert_eq!(std::fs::read(&copy).unwrap(), original, "{name}");
        assert_read_only(
            &file
                .set(
                    "/sheet[1]/A1",
                    props! { litchi_ops::Key::wire("value") => "changed" },
                )
                .unwrap_err(),
            version,
        );
        assert_read_only(
            &file
                .set(
                    "/metadata",
                    props! { litchi_ops::Key::wire("title") => "changed" },
                )
                .unwrap_err(),
            version,
        );
        assert_read_only(&file.remove("/sheet[1]/A1").unwrap_err(), version);
        assert_eq!(std::fs::read(fixture(name)).unwrap(), original, "{name}");
    }
}

#[test]
fn bare_biff_streams_other_than_excel4_worksheets_refuse_by_version() {
    // An Excel 3.0 worksheet BOF and an Excel 4.0 workbook BOF.
    for bof in [
        [0x09, 0x02, 0x06, 0x00, 0x00, 0x00, 0x10, 0x00, 0x00, 0x00],
        [0x09, 0x04, 0x06, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00],
    ] {
        let mut bytes = bof.to_vec();
        bytes.extend_from_slice(&[0x0A, 0x00, 0x00, 0x00]);
        let error = open_bytes(bytes).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedFormat, "{error}");
    }
}

#[cfg(feature = "conversion")]
#[test]
fn legacy_workbooks_convert_to_xlsx() {
    for (name, phrase, version) in FIXTURES {
        let file = open(fixture(name)).unwrap();
        // Conversion back to XLS would re-serialize the workbook.
        assert_read_only(&file.convert_to(FileFormat::Xls).unwrap_err(), version);
        let converted = file.convert_to(FileFormat::Xlsx).unwrap();
        let xlsx = open_bytes(converted.output).unwrap();
        assert_eq!(xlsx.format(), Some(FileFormat::Xlsx), "{name}");
        assert!(xlsx.text().unwrap().contains(phrase), "{name}");
    }
}
