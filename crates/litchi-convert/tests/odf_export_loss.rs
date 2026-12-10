//! Refusal on any lossy ODP or ODS route precedes atomic publication.
#![cfg(all(feature = "ods", feature = "odp"))]

use litchi_convert::{Error, OnLoss, Options, convert_file};

#[test]
fn strict_conversion_keeps_the_destination_on_all_odf_slide_and_sheet_routes() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let dir = tempfile::tempdir().unwrap();
    let options = Options::new().on_loss(OnLoss::Fail);
    for (source, ext) in [
        (
            "microsoft-office/powerpoint/powerpoint-text-table.ppt",
            "odp",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-text-table.pptx",
            "odp",
        ),
        ("odf/corpus/impress-embedded-spreadsheet.odp", "ppt"),
        ("odf/corpus/impress-embedded-spreadsheet.odp", "pptx"),
        (
            "microsoft-office/excel/excel-values-formulas-chart.xls",
            "ods",
        ),
        (
            "microsoft-office/excel/excel-values-formulas-chart.xlsx",
            "ods",
        ),
        (
            "microsoft-office/excel/excel-values-formulas-chart.xlsb",
            "ods",
        ),
        (
            "libreoffice-core/sc/qa/unit/data/ods/change-tracking.ods",
            "xls",
        ),
        (
            "libreoffice-core/sc/qa/unit/data/ods/change-tracking.ods",
            "xlsx",
        ),
        (
            "libreoffice-core/sc/qa/unit/data/ods/change-tracking.ods",
            "xlsb",
        ),
    ] {
        let target = dir.path().join(format!("saved.{ext}"));
        std::fs::write(&target, b"existing document").unwrap();
        let refused = convert_file(root.join(source), &target, &options);
        assert!(
            matches!(refused, Err(Error::LossRefused { .. })),
            "{source} to {ext}: {refused:?}"
        );
        assert_eq!(std::fs::read(&target).unwrap(), b"existing document");
    }
}
