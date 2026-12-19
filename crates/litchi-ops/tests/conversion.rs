#![cfg(feature = "conversion")]

use std::error::Error as _;
use std::path::Path;

use litchi_core::{Budget, FileFormat, Limits as BudgetLimits, Resource};
use litchi_ops::conversion::{OnLoss, Options};
use litchi_ops::{Code, File, create, open_bytes};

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
#[cfg(feature = "ods")]
fn excel_exports_to_ods_preserve_cached_values_and_respect_loss_policy() {
    let dir = tempfile::tempdir().unwrap();
    for extension in ["xls", "xlsx", "xlsb"] {
        let data = fixture(&format!(
            "microsoft-office/excel/excel-values-formulas-chart.{extension}"
        ));
        let file = open_bytes(data.clone()).unwrap();
        let converted = file.convert_to(FileFormat::Ods).unwrap();
        assert_eq!(converted.target, FileFormat::Ods);
        assert!(!converted.report.findings().is_empty());
        let package = litchi_ods::Package::from_bytes(&converted.output).unwrap();
        let workbook = package.workbook().unwrap();
        let line = &workbook.sheets()[1].rows[1];
        let cell = &line.cells[3];
        assert_eq!(cell.formula.as_deref(), Some("of:=[.B2]*[.C2]"));
        assert_eq!(cell.value, litchi_ods::CellValue::Number(3.75));
        let path = dir.path().join(format!("{extension}.ODS"));
        let written = file.export(&path).unwrap();
        assert_eq!(written.report, converted.report);
        assert_eq!(std::fs::read(&path).unwrap(), converted.output);
        let strict = Options::new().on_loss(OnLoss::Fail);
        let error = file.export_with(&path, &strict).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{error:?}");
        assert_eq!(std::fs::read(&path).unwrap(), converted.output);
        assert_eq!(file.to_bytes().unwrap(), data);
    }
}

#[cfg(feature = "ods")]
#[test]
fn edited_excel_snapshot_exports_to_ods_under_the_callers_limits() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/A1",
            litchi_ops::props! { litchi_ops::Key::wire("value") => "Revised" },
        )
        .unwrap();
    let limited =
        Options::new().limits(litchi_ops::conversion::Limits::new().max_xml_attributes(0));
    let error = file.convert_to_with(FileFormat::Ods, &limited).unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded, "{error:?}");
    let output = file.convert_to(FileFormat::Ods).unwrap().output;
    let reopened = open_bytes(output).unwrap();
    assert_eq!(reopened.format(), Some(FileFormat::Ods));
    assert_eq!(
        reopened
            .get("/sheet[1]/A1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("Revised")
    );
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

#[test]
fn nested_xls_reopen_limits_keep_the_limit_code() {
    let source = open_bytes(fixture(
        "microsoft-office/excel/excel-values-formulas-chart.xls",
    ))
    .unwrap();
    let options = Options::new()
        .reopen_limits(litchi_ops::conversion::ReopenLimits::new().max_entry_bytes(100));
    let error = source
        .convert_to_with(FileFormat::Xlsx, &options)
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded, "{error:?}");
    assert!(error.source().is_some());
}

#[test]
fn nested_xlsx_xml_limits_keep_the_limit_code() {
    let source = open_bytes(fixture(
        "microsoft-office/excel/excel-values-formulas-chart.xls",
    ))
    .unwrap();
    let options =
        Options::new().limits(litchi_ops::conversion::Limits::new().max_xml_attributes(0));
    let error = source
        .convert_to_with(FileFormat::Xlsx, &options)
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded, "{error:?}");
    assert!(error.source().is_some());
}

#[test]
fn edited_xlsx_snapshot_xml_limit_is_forwarded() {
    let edited = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/A1",
            litchi_ops::props! { litchi_ops::Key::wire("value") => "edited" },
        )
        .unwrap();
    let refused = edited
        .convert_to_with(
            FileFormat::Xlsb,
            &Options::new().limits(litchi_ops::conversion::Limits::new().max_xml_attributes(0)),
        )
        .unwrap_err();
    assert_eq!(refused.code(), Code::LimitExceeded, "{refused:?}");
    let converted = edited
        .convert_to_with(
            FileFormat::Xlsb,
            &Options::new()
                .limits(litchi_ops::conversion::Limits::new().max_xml_attributes(250_000)),
        )
        .expect("raised authored XLSX limit");
    let reopened = open_bytes(converted.output).unwrap();
    assert_eq!(
        reopened
            .get("/Sheet1/A1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("edited")
    );
}

#[test]
fn authored_xlsx_xml_limit_rejects_above_canonical_ceiling_as_typed_error() {
    let edited = create(FileFormat::Xlsx)
        .unwrap()
        .set(
            "/Sheet1/A1",
            litchi_ops::props! { litchi_ops::Key::wire("value") => "edited" },
        )
        .unwrap();
    let options = Options::new().limits(
        litchi_ops::conversion::Limits::new()
            .max_xml_attributes(litchi_xlsx::XML_ATTRIBUTE_CEILING + 1),
    );
    let error = edited
        .convert_to_with(FileFormat::Xlsb, &options)
        .expect_err("an authored XLSX limit above the immutable ceiling");
    assert_eq!(error.code(), Code::InvalidArgument, "{error:?}");
    let leaf = error
        .source()
        .and_then(|source| source.downcast_ref::<litchi_xlsx::Error>())
        .expect("typed XLSX limit source");
    assert!(matches!(
        leaf,
        litchi_xlsx::Error::InvalidLimit {
            kind: litchi_xlsx::LimitKind::XmlAttributes,
            value,
            maximum,
        } if *value == (litchi_xlsx::XML_ATTRIBUTE_CEILING + 1) as u64
            && *maximum == litchi_xlsx::XML_ATTRIBUTE_CEILING as u64
    ));
}

#[test]
fn edited_snapshot_input_budget_is_single_and_cumulative() {
    let source = open_bytes(fixture("ooxml/docx/documentProperties.docx")).unwrap();
    let mut snapshot = Vec::new();
    source.write_to(&mut snapshot).unwrap();
    let snapshot_len = u64::try_from(snapshot.len()).unwrap();
    let budget = Budget::root(
        "conversion",
        BudgetLimits::new(
            u64::MAX,
            snapshot_len,
            u64::MAX,
            u64::MAX,
            u64::MAX,
            u64::MAX,
        ),
    );
    let options = Options::new().budget(budget.clone());
    let converted = source
        .convert_to_with(FileFormat::Doc, &options)
        .expect("exact input budget admits one snapshot");
    assert_eq!(budget.used(Resource::InputBytes), snapshot_len);
    assert_eq!(
        budget.used(Resource::OutputBytes),
        u64::try_from(converted.output.len()).unwrap()
    );

    let retry = source
        .convert_to_with(FileFormat::Doc, &options)
        .unwrap_err();
    assert_eq!(retry.code(), Code::LimitExceeded, "{retry:?}");
    assert_eq!(budget.used(Resource::InputBytes), snapshot_len);
}

#[test]
fn spreadsheet_export_extension_selects_the_variant() {
    let file = open_bytes(fixture("microsoft-office/excel/excel-recorded-macro.xls")).unwrap();
    let dir = tempfile::tempdir().unwrap();
    for (name, enabled) in [("book.XLSX", false), ("book.XLSM", true)] {
        let path = dir.path().join(name);
        file.export_with(&path, &Options::new().xlsm(!enabled))
            .unwrap();
        let expected = file
            .convert_to_with(FileFormat::Xlsx, &Options::new().xlsm(enabled))
            .unwrap();
        assert_eq!(std::fs::read(path).unwrap(), expected.output);
    }
}
