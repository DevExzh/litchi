//! Worksheet text layouts and the limits that select them: a workbook whose
//! used range is huge but sparse reads as text one line per non-empty cell,
//! and the XLS external-link bounds are open options.

#![cfg(any(feature = "xls", feature = "xlsx"))]

use litchi_core::FileFormat;
use litchi_core::text_output::{SheetTextLayout, TextOutputLimitKind, TextOutputOptions};
use litchi_ops::{File, create, props};

/// A workbook of `format` holding `first` in `A1` and `last` in `corner`.
fn two_corners(format: FileFormat, corner: &str) -> File {
    let file = create(format)
        .unwrap()
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("value") => "first" },
        )
        .unwrap()
        .set(
            format!("/Sheet1/{corner}").as_str(),
            props! { litchi_ops::Key::wire("value") => "last" },
        )
        .unwrap();
    litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap()
}

/// The text `text_to` writes under `layout`, or the limit it refused with.
fn text_to(file: &File, layout: SheetTextLayout) -> Result<String, TextOutputLimitKind> {
    let mut output = Vec::new();
    let options = TextOutputOptions::default().with_sheet_layout(layout);
    match file.text_to(&mut output, options) {
        Ok(_) => Ok(String::from_utf8(output).unwrap()),
        Err(error) => Err(error.limit().map(|limit| limit.kind()).unwrap()),
    }
}

#[cfg(feature = "xls")]
#[test]
fn a_sparse_xls_used_range_past_the_cell_budget_reads_as_sparse_text() {
    // A1:IV65536 lays out 16,777,216 cells, past the default 4,000,000.
    let file = two_corners(FileFormat::Xls, "IV65536");
    let sparse = "'Sheet1'!A1\tfirst\n'Sheet1'!IV65536\tlast\n";
    assert_eq!(file.text().unwrap(), sparse);
    assert_eq!(text_to(&file, SheetTextLayout::Automatic).unwrap(), sparse);
    assert_eq!(text_to(&file, SheetTextLayout::Sparse).unwrap(), sparse);
    assert_eq!(
        text_to(&file, SheetTextLayout::Dense),
        Err(TextOutputLimitKind::Cells)
    );

    // The source-backed owner of a path lays the workbook out the same way.
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("corners.xls");
    std::fs::write(&path, file.to_bytes().unwrap()).unwrap();
    let opened = litchi_ops::open(&path).unwrap();
    assert_eq!(opened.text().unwrap(), sparse);
    assert_eq!(text_to(&opened, SheetTextLayout::Sparse).unwrap(), sparse);
    // The source-backed scan reports its dense cell budget as a document
    // error of the cell bound.
    let mut output = Vec::new();
    let error = opened
        .text_to(
            &mut output,
            TextOutputOptions::default().with_sheet_layout(SheetTextLayout::Dense),
        )
        .unwrap_err();
    assert!(output.is_empty());
    assert!(
        matches!(
            &error,
            litchi_core::TextOutputError::Document { source, .. }
                if source.code() == litchi_ops::Code::LimitExceeded
        ),
        "{error}"
    );
}

#[cfg(feature = "xls")]
#[test]
fn an_xls_within_the_cell_budget_keeps_the_dense_text() {
    let file = two_corners(FileFormat::Xls, "C2");
    let dense = "first\t\t\n\t\tlast\n";
    assert_eq!(file.text().unwrap(), dense);
    assert_eq!(text_to(&file, SheetTextLayout::Automatic).unwrap(), dense);
    assert_eq!(text_to(&file, SheetTextLayout::Dense).unwrap(), dense);
    assert_eq!(
        text_to(&file, SheetTextLayout::Sparse).unwrap(),
        "'Sheet1'!A1\tfirst\n'Sheet1'!C2\tlast\n"
    );
}

#[cfg(feature = "xlsx")]
#[test]
fn a_sparse_xlsx_used_range_past_the_cell_budget_reads_as_sparse_text() {
    let file = two_corners(FileFormat::Xlsx, "XFD1048576");
    assert_eq!(
        file.text().unwrap(),
        "'Sheet1'!A1\tfirst\n'Sheet1'!XFD1048576\tlast\n"
    );
    // The streaming text has no terminal newline.
    let sparse = "'Sheet1'!A1\tfirst\n'Sheet1'!XFD1048576\tlast";
    assert_eq!(text_to(&file, SheetTextLayout::Automatic).unwrap(), sparse);
    assert_eq!(text_to(&file, SheetTextLayout::Sparse).unwrap(), sparse);
    assert_eq!(
        text_to(&file, SheetTextLayout::Dense),
        Err(TextOutputLimitKind::Cells)
    );
}

#[cfg(feature = "xlsx")]
#[test]
fn an_xlsx_within_the_cell_budget_keeps_the_dense_text() {
    let file = two_corners(FileFormat::Xlsx, "C2");
    assert_eq!(file.text().unwrap(), "first\t\t\n\t\tlast\n");
    let dense = "first\t\t\n\t\tlast";
    assert_eq!(text_to(&file, SheetTextLayout::Automatic).unwrap(), dense);
    assert_eq!(text_to(&file, SheetTextLayout::Dense).unwrap(), dense);
    assert_eq!(
        text_to(&file, SheetTextLayout::Sparse).unwrap(),
        "'Sheet1'!A1\tfirst\n'Sheet1'!C2\tlast"
    );
}

#[cfg(all(feature = "xlsx", feature = "xlsb"))]
#[test]
fn excel_plain_text_keeps_saved_formula_errors_in_both_read_modes() {
    use litchi_ops::{OpenOptions, SourceMode};

    for extension in ["xlsx", "xlsb"] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
            "../../test-data/microsoft-office/excel/excel-metadata.{extension}"
        ));
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = litchi_ops::open_with(&path, &OpenOptions::new().source_mode(mode)).unwrap();
            for text in [
                file.text().unwrap(),
                text_to(&file, SheetTextLayout::Automatic).unwrap(),
            ] {
                let mut rows = text.lines().skip(3);
                assert_eq!(rows.next(), Some("#VALUE!\t"), "{extension} {mode:?}");
                assert_eq!(rows.next(), Some("#DIV/0!\t"), "{extension} {mode:?}");
            }
        }
    }
}

#[cfg(feature = "xls")]
#[test]
fn an_xls_external_workbook_past_the_sheet_bound_opens_when_raised() {
    let fixture = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/govdocs1/xls/728515.xls"
    );
    let bytes = std::fs::read(fixture).unwrap();
    let error = litchi_ops::open_bytes(bytes.clone()).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::LimitExceeded, "{error:?}");
    assert_eq!(
        error.remedy(),
        Some(litchi_ops::error::Remedy::RaiseLimit),
        "{error:?}"
    );
    assert_eq!(
        error.limit_option(),
        Some(litchi_ops::error::LimitOption::XlsExternalLink(
            litchi_ops::ExternalLinkLimitKind::ExternalSheets
        ))
    );
    assert_eq!(
        error.suggestion(),
        Some(
            "raise `ExternalLinkLimits::with_max_external_sheets` in `OpenOptions::xls_external_link_limits` if the input is trusted"
        )
    );

    let limits = litchi_ops::ExternalLinkLimits::new()
        .with_max_external_sheets(litchi_ops::ExternalLinkLimits::MAX_EXTERNAL_SHEETS)
        .unwrap();
    let file = litchi_ops::open_bytes_with(
        bytes,
        &litchi_ops::OpenOptions::new().xls_external_link_limits(limits),
    )
    .unwrap();
    assert_eq!(file.format(), Some(FileFormat::Xls));
    assert!(!file.text().unwrap().is_empty());
    let raised = litchi_ops::OpenOptions::new().xls_external_link_limits(limits);
    // An open from the path refuses and admits the workbook exactly as an
    // open of its bytes does.
    let from_path = litchi_ops::open(fixture).unwrap_err();
    assert_eq!(from_path.code(), error.code(), "{from_path:?}");
    assert_eq!(from_path.remedy(), error.remedy(), "{from_path:?}");
    assert_eq!(from_path.limit_option(), error.limit_option());
    assert_eq!(from_path.suggestion(), error.suggestion());
    let from_path = litchi_ops::open_with(fixture, &raised).unwrap();
    assert_eq!(from_path.text().unwrap(), file.text().unwrap());
    // A no-op save reopens under the same raised bound.
    let saved = file.to_bytes().unwrap();
    litchi_ops::open_bytes_with(saved, &raised).unwrap();

    // A cell edit re-reads the workbook under the bound it was opened with,
    // and the edited workbook saves and reopens under it too.
    let edited = file
        .set(
            "/sheet[1]/A1",
            props! { litchi_ops::Key::wire("value") => "edited" },
        )
        .unwrap();
    let reopened = litchi_ops::open_bytes_with(edited.to_bytes().unwrap(), &raised).unwrap();
    assert_eq!(
        reopened
            .get("/sheet[1]/A1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("edited")
    );
    let refused = litchi_ops::open_bytes(edited.to_bytes().unwrap()).unwrap_err();
    assert_eq!(
        refused.remedy(),
        Some(litchi_ops::error::Remedy::RaiseLimit)
    );

    // The path route keeps the bound for edits as well.
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("linked.xls");
    std::fs::write(&path, file.to_bytes().unwrap()).unwrap();
    let from_path = litchi_ops::open_with(&path, &raised).unwrap();
    let edited = from_path
        .set(
            "/sheet[1]/A1",
            props! { litchi_ops::Key::wire("value") => "path" },
        )
        .unwrap();
    litchi_ops::open_bytes_with(edited.to_bytes().unwrap(), &raised).unwrap();

    // Conversion reads the source again under the bound it was opened with.
    #[cfg(feature = "conversion")]
    {
        let converted = file.convert_to(FileFormat::Xlsx).unwrap();
        let xlsx = litchi_ops::open_bytes(converted.output).unwrap();
        assert_eq!(xlsx.format(), Some(FileFormat::Xlsx));
        let error = file
            .convert_to_with(
                FileFormat::Xlsx,
                &litchi_ops::conversion::Options::new().xls_external_link_limits(
                    litchi_ops::ExternalLinkLimits::new()
                        .with_max_external_sheets(300)
                        .unwrap(),
                ),
            )
            .unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::LimitExceeded, "{error:?}");
    }
}
