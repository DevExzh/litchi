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

#[test]
fn new_routes_refuse_without_independent_source_verification() {
    use litchi_convert::{FileFormat as F, Reason, convert};
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let dir = tempfile::tempdir().unwrap();
    for (name, source, target, ext) in [
        ("odf/corpus/calc-two-sheets.ods", F::Ods, F::Xlsx, "xlsx"),
        ("odf/corpus/calc-two-sheets.ods", F::Ods, F::Xls, "xls"),
        ("odf/corpus/calc-two-sheets.ods", F::Ods, F::Xlsb, "xlsb"),
        ("odf/corpus/impress-basic.odp", F::Odp, F::Ppt, "ppt"),
        ("odf/corpus/impress-basic.odp", F::Odp, F::Pptx, "pptx"),
        (
            "microsoft-office/powerpoint/powerpoint-text-table.ppt",
            F::Ppt,
            F::Odp,
            "odp",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-text-table.pptx",
            F::Pptx,
            F::Odp,
            "odp",
        ),
    ] {
        let path = root.join(name);
        let bytes = std::fs::read(&path).unwrap();
        let out = dir.path().join(format!("saved.{ext}"));
        assert!(matches!(
            convert(&bytes, target, &Options::new()),
            Err(Error::Unsupported {
                reason: litchi_convert::Unsupported::NotImplemented,
                ..
            })
        ));
        for verify in [true, false] {
            let options = Options::new().on_loss(OnLoss::Fail).verify_output(verify);
            let check = |error| {
                let Error::LossRefused { finding } = error else {
                    panic!("{name} to {target:?}: {error:?}")
                };
                assert_eq!(
                    finding.reason,
                    Reason::IndependentSourceVerificationUnavailable {
                        source: format!("{source:?}"),
                        target: format!("{target:?}")
                    }
                );
            };
            check(convert(&bytes, target, &options).unwrap_err());
            std::fs::write(&out, b"previous contents").unwrap();
            check(convert_file(&path, &out, &options).unwrap_err());
            assert_eq!(std::fs::read(&out).unwrap(), b"previous contents");
        }
    }
}
