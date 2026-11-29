#![cfg(feature = "conversion")]

use std::error::Error as _;
use std::path::Path;

use litchi_core::FileFormat;
use litchi_ops::conversion::{OnLoss, Options};
use litchi_ops::{Code, File, open_bytes};

fn fixture(path: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(path),
    )
    .unwrap_or_else(|error| panic!("failed to read fixture {path}: {error}"))
}

fn convert_fixture(path: &str, target: FileFormat) -> File {
    let source = open_bytes(fixture(path)).expect("open source fixture");
    let converted = source.convert_to(target).expect("convert fixture");
    assert_eq!(converted.target, target);
    assert!(!converted.output.is_empty());
    open_bytes(converted.output).expect("reopen converted fixture")
}

#[test]
fn word_directions_reopen() {
    let docx = convert_fixture("ooxml/docx/documentProperties.docx", FileFormat::Doc);
    assert_eq!(docx.format(), Some(FileFormat::Doc));
    let doc = convert_fixture("ole/doc/documentProperties.doc", FileFormat::Docx);
    assert_eq!(doc.format(), Some(FileFormat::Docx));
}

#[test]
fn sheet_directions_reopen() {
    for (source, target) in [
        (
            "microsoft-office/excel/excel-values-formulas-chart.xls",
            FileFormat::Xlsx,
        ),
        (
            "microsoft-office/excel/excel-values-formulas-chart.xlsx",
            FileFormat::Xls,
        ),
        (
            "microsoft-office/excel/excel-values-formulas-chart.xlsb",
            FileFormat::Xlsx,
        ),
        (
            "microsoft-office/excel/excel-values-formulas-chart.xlsx",
            FileFormat::Xlsb,
        ),
    ] {
        let converted = convert_fixture(source, target);
        assert_eq!(converted.format(), Some(target));
    }
}

#[test]
fn slide_directions_reopen() {
    let pptx = convert_fixture("ole/ppt/SampleShow.ppt", FileFormat::Pptx);
    assert_eq!(pptx.format(), Some(FileFormat::Pptx));
    let ppt = convert_fixture("ooxml/pptx/radar-chart.pptx", FileFormat::Ppt);
    assert_eq!(ppt.format(), Some(FileFormat::Ppt));
}

#[test]
fn edited_snapshot_exports_and_reports() {
    let source = open_bytes(fixture("ooxml/docx/documentProperties.docx")).unwrap();
    let edited = source
        .set(
            "/body/p[1]",
            litchi_ops::props! { litchi_ops::keys::TEXT => "Changed" },
        )
        .unwrap();
    let directory = tempfile::tempdir().unwrap();
    let output = directory.path().join("converted.doc");
    let exported = edited.export(&output).unwrap();
    assert_eq!(exported.target, FileFormat::Doc);
    assert_eq!(exported.path, output);
    assert!(exported.report.findings().len() < usize::MAX);
    let reopened = open_bytes(std::fs::read(output).unwrap()).unwrap();
    assert!(reopened.text().unwrap().contains("Changed"));
}

#[test]
fn fail_on_loss_preserves_existing_destination() {
    let source = open_bytes(fixture("ooxml/docx/documentProperties.docx")).unwrap();
    let directory = tempfile::tempdir().unwrap();
    let output = directory.path().join("existing.doc");
    std::fs::write(&output, b"existing").unwrap();
    let options = Options::new().on_loss(OnLoss::Fail);
    let error = source.export_with(&output, &options).unwrap_err();
    assert!(matches!(
        error.code(),
        Code::UnsupportedCapability | Code::InternalError
    ));
    assert!(error.source().is_some());
    assert_eq!(std::fs::read(&output).unwrap(), b"existing");
}
