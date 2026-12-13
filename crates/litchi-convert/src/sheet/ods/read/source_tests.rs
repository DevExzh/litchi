use super::*;
use crate::shared::odf::package::sample;
use crate::{Options, convert};
use litchi_sheet::formula::BinaryOp;

// Exercise the reader's individual findings separately from the
// conversion-level refusal that precedes reading the grid.
fn inspect(input: &[u8], target: FileFormat, options: &Options) -> Result<Workbook> {
    read_for_target(input, target, None, &mut Recorder::new(options))
}

fn ods(body: &str) -> Vec<u8> {
    sample(Kind::Spreadsheet, "", body)
}

fn workbook(body: &str) -> (Workbook, crate::Report) {
    let options = Options::new();
    let mut rec = Recorder::new(&options);
    let book = read(&ods(body), &mut rec).unwrap();
    (book, rec.finish(()).report)
}

fn limit(body: &str) -> String {
    let options = Options::new();
    let error = read(&ods(body), &mut Recorder::new(&options)).unwrap_err();
    assert!(matches!(error, Error::Read { .. }), "{error:?}");
    format!("{error:?}")
}

fn formula(source: &str) -> std::result::Result<String, Reason> {
    formula::parse(source).map(|e| litchi_sheet::formula::text::print(&e))
}

#[test]
fn repeated_rows_are_counted_as_runs_before_they_expand() {
    let hidden = (0..200)
        .map(|i| {
            format!(
                r#"<table:table table:name="S{i}"><table:table-row table:visibility="collapse" table:number-rows-repeated="1048576"><table:table-cell/></table:table-row></table:table>"#
            )
        })
        .collect::<String>();
    let (book, _) = workbook(&hidden);
    assert!(book.sheets.iter().all(|s| s.rows.is_empty()));
    let styled = (0..50)
        .map(|i| {
            format!(
                r#"<table:table table:name="S{i}"><table:table-row table:default-cell-style-name="Default" table:number-rows-repeated="1048576"><table:table-cell/></table:table-row></table:table>"#
            )
        })
        .collect::<String>();
    assert!(limit(&styled).contains("ContentBytes"));
    let (book, _) = workbook(
        r#"<table:table table:name="S"><table:table-row table:visibility="collapse" table:number-rows-repeated="1000"><table:table-cell/></table:table-row></table:table>"#,
    );
    assert_eq!(book.sheets[0].rows.len(), 1000);
    assert!(book.sheets[0].rows.values().all(|r| r.hidden));
}

#[test]
fn hidden_unused_rows_become_sheet_defaults_with_visible_exceptions() {
    let body = ["First", "Second"].map(|name| format!(r#"<table:table table:name="{name}"><table:table-row table:number-rows-repeated="100"><table:table-cell office:value-type="float" office:value="1"/><table:table-cell office:value-type="float" office:value="2"/></table:table-row><table:table-row table:number-rows-repeated="1048476" table:visibility="collapse" table:style-name="Tail"><table:table-cell/></table:table-row></table:table>"#)).concat();
    let styles = r#"<style:style style:name="Tail" style:family="table-row"><style:table-row-properties style:row-height="22pt"/></style:style>"#;
    let input = sample(Kind::Spreadsheet, styles, &body);
    let bytes = convert(&input, FileFormat::Xlsx, &Options::new())
        .unwrap()
        .output;
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let mut seen = 0;
    for part in package
        .try_iter_parts()
        .map(|p| p.unwrap())
        .filter(|p| p.partname().as_str().starts_with("/xl/worksheets/sheet"))
    {
        let xml = std::str::from_utf8(part.blob()).unwrap();
        let doc = roxmltree::Document::parse(xml).unwrap();
        let defaults = doc
            .descendants()
            .find(|n| n.tag_name().name() == "sheetFormatPr")
            .unwrap();
        assert_eq!(defaults.attribute("zeroHeight"), Some("1"));
        assert_eq!(defaults.attribute("defaultRowHeight"), Some("22"));
        let rows: Vec<_> = doc
            .descendants()
            .filter(|n| n.tag_name().name() == "row")
            .collect();
        assert_eq!(rows.len(), 100);
        assert!(
            rows.iter()
                .all(|r| r.attribute("hidden") == Some("0") && r.attribute("ht") == Some("15"))
        );
        assert!(
            rows.iter()
                .all(|r| r.children().filter(|c| c.is_element()).count() == 2)
        );
        seen += 1;
    }
    assert_eq!(seen, 2);
}

#[test]
fn a_group_closing_on_a_hidden_tail_needs_one_summary_row() {
    let body = r#"<table:table table:name="S"><table:table-row-group table:display="false"><table:table-row table:visibility="collapse"><table:table-cell/></table:table-row></table:table-row-group><table:table-row table:number-rows-repeated="1048575" table:visibility="collapse"><table:table-cell/></table:table-row></table:table>"#;
    let (book, _) = workbook(body);
    let rows = &book.sheets[0].rows;
    assert_eq!(rows.len(), 2);
    assert_eq!(rows[&0].outline, 1);
    assert!(rows[&1].collapsed);
}

#[test]
fn repeated_row_formulas_shift_relative_references_and_array_ranges() {
    let body = r#"<table:table table:name="S"><table:table-row table:number-rows-repeated="3"><table:table-cell table:formula="of:=[.A1]+[.$A$1]" table:number-columns-repeated="2"/><table:table-cell table:formula="of:=[.A1]" table:number-matrix-rows-spanned="2"/></table:table-row></table:table>"#;
    let (book, _) = workbook(body);
    let cells = &book.sheets[0].cells;
    assert_eq!(cells.len(), 9);
    for row in 0..3 {
        for col in 0..3 {
            let c = &cells[(row * 3 + col) as usize];
            assert_eq!((c.row, c.column), (row, col));
            let f = c.formula.as_ref().unwrap();
            let source = litchi_sheet::formula::text::print(&f.expr);
            match col {
                0 => assert_eq!(source, format!("A{}+$A$1", row + 1)),
                1 => assert_eq!(source, format!("B{}+$A$1", row + 1)),
                _ => {
                    assert_eq!(source, format!("A{}", row + 1));
                    assert_eq!(
                        f.kind,
                        FormulaKind::Array(Range::new(row, col, row + 1, col))
                    );
                },
            }
        }
    }
}

#[test]
fn expanded_spaces_share_one_document_allowance() {
    let cell = |count: u64| {
        format!(
            r#"<table:table-row><table:table-cell office:value-type="string"><text:p><text:s text:c="{count}"/></text:p></table:table-cell></table:table-row>"#
        )
    };
    let table = |rows: String| format!(r#"<table:table table:name="S">{rows}</table:table>"#);
    assert!(limit(&table((0..40).map(|_| cell(200_000_000)).collect())).contains("ContentBytes"));
    // Each cell fits; together they do not.
    let half = crate::shared::odf::read::MAX_EXPANDED_SPACES / 2 + 1;
    assert!(limit(&table(cell(half) + &cell(half))).contains("ContentBytes"));
    let (book, _) = workbook(&table(cell(3)));
    assert_eq!(book.strings[0].text, "   ");
}

#[test]
fn repeated_comments_and_links_use_the_document_allowance() {
    let text = "x".repeat(65_536);
    for content in [
        format!("<office:annotation><text:p>{text}</text:p></office:annotation>"),
        format!(
            r#"<text:p><text:a xlink:href="https://example.org/{text}">link</text:a></text:p>"#
        ),
    ] {
        let body = format!(
            r#"<table:table table:name="S"><table:table-row table:number-rows-repeated="17"><table:table-cell table:number-columns-repeated="16">{content}</table:table-cell></table:table-row></table:table>"#
        );
        assert!(limit(&body).contains("ContentBytes"));
    }
}

#[test]
fn deep_nesting_is_refused() {
    let mut x = String::from("x");
    for _ in 0..2000 {
        x = format!("<text:span>{x}</text:span>");
    }
    let body = format!(
        r#"<table:table table:name="T"><table:table-row><table:table-cell office:value-type="string"><text:p>{x}</text:p></table:table-cell></table:table-row></table:table>"#
    );
    assert!(limit(&body).contains("Depth"));
}

#[test]
fn optional_arguments_are_completed_or_the_formula_is_refused() {
    assert_eq!(formula("of:=ROUND([.A1])").unwrap(), "ROUND(A1,0)");
    assert_eq!(formula("of:=ROUNDDOWN([.A1])").unwrap(), "ROUNDDOWN(A1,0)");
    assert_eq!(
        formula("of:=CEILING([.A1];2)").unwrap(),
        "_xlfn.CEILING.MATH(A1,2)+SQRT(MIN(0,SIGN(A1)*1))"
    );
    assert_eq!(
        formula("of:=CEILING([.A1];1;1)").unwrap(),
        "_xlfn.CEILING.MATH(A1,1,1)+SQRT(MIN(0,SIGN(A1)*1))"
    );
    assert_eq!(formula("of:=FLOOR([.A1])").unwrap(), "_xlfn.FLOOR.MATH(A1)");
    assert_eq!(
        formula("of:=NORMDIST(1;0;1)"),
        Err(Reason::FormulaNotTranslatable)
    );
    assert_eq!(formula("of:=IF(1)"), Err(Reason::FormulaNotTranslatable));
    assert_eq!(
        formula("of:=IFERROR(1/0;\"x\")").unwrap(),
        "IFERROR(1/0,\"x\")"
    );
    assert_eq!(
        formula("of:=SUMIFS([.A1:.A3];[.A1:.A3];\">1\")").unwrap(),
        "SUMIFS(A1:A3,A1:A3,\">1\")"
    );
    assert_eq!(formula("of:=DAYS(2;1)").unwrap(), "_xlfn.DAYS(2,1)");
    // Literal sheet addresses are bound after all worksheet names are known.
    assert_eq!(
        formula("of:=INDIRECT(\"Data.A1\")").unwrap(),
        "INDIRECT(\"Data.A1\")"
    );
    assert_eq!(formula("of:=INDIRECT(\"A1\")").unwrap(), "INDIRECT(\"A1\")");
}

#[test]
fn ceiling_and_floor_preserve_negative_rounding_and_sign_errors() {
    for name in ["CEILING", "FLOOR"] {
        assert_eq!(
            formula(&format!("of:={name}(-2.5;-2)")).unwrap(),
            format!("_xlfn.{name}.MATH(-2.5,-2)")
        );
        for args in ["-2.5;2", "2.5;-2;1"] {
            let body = format!(
                r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:={name}({args})" office:value-type="float" office:value="2"/></table:table-row></table:table>"#
            );
            let (book, _) = workbook(&body);
            let cell = &book.sheets[0].cells[0];
            assert_eq!(
                cell.value,
                Value::Error(litchi_sheet::formula::ErrorValue::Num)
            );
            assert!(matches!(
                cell.formula.as_ref().unwrap().expr,
                Expr::Error(_)
            ));
        }
        assert_eq!(
            formula(&format!("of:={name}(RAND();-2)")),
            Err(Reason::FormulaNotTranslatable)
        );
    }
}

#[test]
fn a_union_argument_stays_one_argument() {
    let expr = formula::parse("of:=RANK([.A1];[.A1:.A3]~[.C1:.C3])").unwrap();
    let Expr::Call(_, args) = &expr else {
        panic!("{expr:?}")
    };
    assert_eq!(args.len(), 2);
    assert!(matches!(&args[1], Expr::Paren(e) if matches!(**e, Expr::Binary(BinaryOp::Union, ..))));
    assert_eq!(
        litchi_sheet::formula::text::print(&expr),
        "RANK(A1,(A1:A3,C1:C3))"
    );
}

#[test]
fn arity_losses_keep_the_cached_value_and_refuse_under_fail() {
    let body = r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=NORMDIST(1;0;1)" office:value-type="float" office:value="0.24"/></table:table-row></table:table>"#;
    let (book, report) = workbook(body);
    let cell = &book.sheets[0].cells[0];
    assert_eq!(cell.value, Value::Number(0.24));
    assert!(cell.formula.is_none());
    assert!(
        report
            .findings()
            .iter()
            .any(|f| f.category == Category::Formulas)
    );
    let strict = Options::new().on_loss(crate::OnLoss::Fail);
    for target in [FileFormat::Xlsx, FileFormat::Xlsb, FileFormat::Xls] {
        assert!(
            matches!(
                convert(&ods(body), target, &strict),
                Err(Error::LossRefused { .. })
            ),
            "{target:?}"
        );
    }
}

#[test]
fn outline_groups_collapse_and_covered_text_is_reported() {
    let body = r#"<table:table table:name="S"><table:table-column-group table:display="false"><table:table-column/></table:table-column-group><table:table-column/><table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row><table:table-row-group table:display="false"><table:table-row><table:table-cell office:value-type="float" office:value="2"/></table:table-row><table:table-row><table:table-cell office:value-type="float" office:value="3"/></table:table-row></table:table-row-group><table:table-row><table:table-cell office:value-type="float" office:value="4"/></table:table-row><table:table-row><table:table-cell table:number-columns-spanned="2" office:value-type="string"><text:p>merged</text:p></table:table-cell><table:covered-table-cell office:value-type="string"><text:p>hidden</text:p></table:covered-table-cell></table:table-row></table:table>"#;
    let (book, report) = workbook(body);
    let sheet = &book.sheets[0];
    for r in [1, 2] {
        assert_eq!(sheet.rows[&r].outline, 1);
        assert!(!sheet.rows[&r].hidden);
    }
    assert!(!sheet.rows.get(&3).is_some_and(|row| row.collapsed));
    assert_eq!(sheet.columns[0].outline, 1);
    assert!(!sheet.columns[0].hidden);
    assert!(
        report
            .findings()
            .iter()
            .any(|f| f.category == Category::Cells
                && f.location
                    == Location::Cell {
                        sheet: 0,
                        row: 4,
                        column: 1
                    })
    );
}

#[test]
fn every_drawing_object_is_reported() {
    let shapes = [
        r#"<draw:polygon svg:width="1cm" svg:height="1cm" svg:viewBox="0 0 10 10" draw:points="0,0 10,0 10,10"/>"#,
        r#"<draw:polyline svg:width="1cm" svg:height="1cm" svg:viewBox="0 0 10 10" draw:points="0,0 10,10"/>"#,
        r#"<draw:path svg:width="1cm" svg:height="1cm" svg:viewBox="0 0 10 10" svg:d="M0 0L10 10"/>"#,
        r#"<draw:connector svg:x1="0cm" svg:y1="0cm" svg:x2="1cm" svg:y2="1cm"/>"#,
        r#"<draw:circle svg:width="1cm" svg:height="1cm"/>"#,
        r#"<draw:g/>"#,
    ]
    .concat();
    let body = format!(
        r#"<table:table table:name="S"><table:shapes>{shapes}</table:shapes><table:table-row><table:table-cell/></table:table-row></table:table>"#
    );
    let (_, report) = workbook(&body);
    assert_eq!(
        report
            .findings()
            .iter()
            .filter(|f| f.category == Category::Shapes)
            .count(),
        6
    );
}

#[test]
fn intersecting_merges_are_reported_and_disjoint_merges_survive() {
    let body = r#"<table:table table:name="S">
        <table:table-row table:number-rows-repeated="3"><table:table-cell table:number-rows-spanned="2"/><table:table-cell table:number-columns-spanned="2"/></table:table-row>
        <table:table-row><table:table-cell/><table:table-cell table:number-columns-spanned="2"/></table:table-row>
        </table:table>"#;
    let (book, report) = workbook(body);
    assert_eq!(
        book.sheets[0]
            .merges
            .iter()
            .map(Range::text)
            .collect::<Vec<_>>(),
        ["A1:A2", "B1:C1", "B2:C2", "A3:A4", "B3:C3", "B4:C4"]
    );
    assert!(
        report
            .findings()
            .iter()
            .any(|f| f.category == Category::Merges
                && f.location
                    == Location::Cell {
                        sheet: 0,
                        row: 1,
                        column: 0
                    })
    );
    for target in [FileFormat::Xlsx, FileFormat::Xlsb, FileFormat::Xls] {
        assert!(matches!(
            convert(
                &ods(body),
                target,
                &Options::new().on_loss(crate::OnLoss::Fail)
            ),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn repeated_formulas_share_the_text_expansion_allowance() {
    let spaces = crate::shared::odf::read::MAX_EXPANDED_SPACES.saturating_sub(16);
    let body = format!(
        r#"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="string"><text:p><text:s text:c="{spaces}"/></text:p></table:table-cell></table:table-row><table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="2" table:formula='of:=LEN("region")'/></table:table-row></table:table>"#
    );
    assert!(limit(&body).contains("ContentBytes"));
}

#[test]
fn biff_rounding_preserves_its_arithmetic_guard_and_reference() {
    let input = ods(
        r#"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="2.7"/><table:table-cell table:formula="of:=FLOOR([.A1];1)" office:value-type="float" office:value="99"/><table:table-cell table:formula="of:=CEILING([.A1];1;1)" office:value-type="float" office:value="99"/></table:table-row></table:table>"#,
    );
    let bytes = convert(&input, FileFormat::Xls, &Options::new())
        .unwrap()
        .output;
    let pkg = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let options = Options::new();
    let book = crate::sheet::xls::read::read(&pkg, FileFormat::Xlsx, &mut Recorder::new(&options))
        .unwrap()
        .workbook;
    for (i, name) in [(1, "FLOOR"), (2, "CEILING")] {
        let expr = &book.sheets[0].cells[i].formula.as_ref().unwrap().expr;
        let stored = litchi_sheet::formula::text::print(expr);
        assert!(stored.contains(&format!("{name}.MATH")), "{stored}");
        assert!(stored.contains("SQRT(MIN(0,SIGN(A1)*1))"), "{stored}");
    }
}

#[test]
fn relative_names_use_their_declared_base_for_cells_and_expressions() {
    let (book, _) = workbook(
        r#"<table:table table:name="S"><table:named-expressions><table:named-range table:name="next" table:base-cell-address="$S.$B$2" table:cell-range-address="$S.$A3"/></table:named-expressions></table:table><table:named-expressions><table:named-expression table:name="prior" table:base-cell-address="$S.$B$2" table:expression="of:=[.A1]+1"/></table:named-expressions>"#,
    );
    assert_eq!(book.names.len(), 2);
    let display =
        |idx: usize| litchi_sheet::formula::text::print(book.names[idx].formula.as_ref().unwrap());
    assert!(display(0).ends_with("!$A2"));
    assert_eq!(display(1), "OFFSET(A1,-1,-1)+1");
}

#[test]
fn calc_settings_and_non_excel_epochs_are_reported_before_publication() {
    for setting in [
        r#"<table:calculation-settings table:use-regular-expressions="true" table:case-sensitive="true"/>"#,
        r#"<table:calculation-settings table:use-wildcards="false"/>"#,
        r#"<table:calculation-settings><table:null-date table:date-value="1900-01-01"/></table:calculation-settings>"#,
        "",
    ] {
        let body = format!(
            r#"{setting}<table:table table:name="S"><table:table-row><table:table-cell table:formula='of:=COUNTIF([.B1:.B2];"a.*")' office:value-type="float" office:value="1"/></table:table-row></table:table>"#
        );
        let (_, report) = workbook(&body);
        assert!(report.findings_in(Category::Calculation).next().is_some());
        for target in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
            assert!(matches!(
                convert(
                    &ods(&body),
                    target,
                    &Options::new().on_loss(crate::OnLoss::Fail)
                ),
                Err(Error::LossRefused { .. })
            ));
        }
    }
}

#[test]
fn extension_functions_require_their_excel_argument_lists() {
    assert_eq!(
        formula("of:=COM.MICROSOFT.BAHTTEXT(1)").unwrap(),
        "BAHTTEXT(1)"
    );
    for bad in [
        "NORM.DIST(1)",
        "XLOOKUP(1)",
        "IFS(1;2;3)",
        "MAXIFS(1;2;3;4)",
        "COUNTIFS(1;2;3)",
    ] {
        assert_eq!(
            formula(&format!("of:=COM.MICROSOFT.{bad}")),
            Err(Reason::FormulaNotTranslatable)
        );
    }
    assert_eq!(
        formula("of:=COM.MICROSOFT.XLOOKUP(1;[.A1];[.B1])").unwrap(),
        "_xlfn.XLOOKUP(1,A1,B1)"
    );
}

#[test]
fn inherited_cell_rotation_maps_both_directions_or_reports_loss() {
    let body = r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="child" office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
    for (angle, expected, loss) in [
        ("90", 90, false),
        ("-45deg", 135, false),
        ("100grad", 90, false),
        ("135", 0, true),
    ] {
        let styles = format!(
            r#"<style:style style:name="parent" style:family="table-cell"><style:table-cell-properties style:rotation-angle="{angle}"/></style:style><style:style style:name="child" style:family="table-cell" style:parent-style-name="parent"/>"#
        );
        let opts = Options::new();
        let mut rec = Recorder::new(&opts);
        let book = read(&sample(Kind::Spreadsheet, &styles, body), &mut rec).unwrap();
        assert_eq!(
            book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize]
                .alignment
                .rotation,
            expected
        );
        assert_eq!(
            rec.finish(())
                .report
                .findings_in(Category::CellStyles)
                .any(|f| matches!(f.location, Location::Cell { .. })),
            loss
        );
    }
}

#[test]
fn hidden_default_returns_to_ods_with_explicit_visible_rows() {
    let original = ods(
        r#"<table:table table:name="S"><table:table-row table:number-rows-repeated="2"><table:table-cell office:value-type="float" office:value="1"/></table:table-row><table:table-row table:number-rows-repeated="1048574" table:visibility="collapse"><table:table-cell/></table:table-row></table:table>"#,
    );
    let xlsx = convert(&original, FileFormat::Xlsx, &Options::new())
        .unwrap()
        .output;
    let back = convert(&xlsx, FileFormat::Ods, &Options::new())
        .unwrap()
        .output;
    let p = litchi_odf_common::core::package::Package::new(&back).unwrap();
    let data = p.get_file("content.xml").unwrap();
    let doc = roxmltree::Document::parse(std::str::from_utf8(&data).unwrap()).unwrap();
    let rows: Vec<_> = doc
        .descendants()
        .filter(|n| n.has_tag_name((TABLENS, "table-row")))
        .collect();
    assert_eq!(rows.len(), 3);
    assert_eq!(rows[2].attribute((TABLENS, "visibility")), Some("collapse"));
    assert_eq!(
        rows[2].attribute((TABLENS, "number-rows-repeated")),
        Some("1048574")
    );
    assert_ne!(rows[0].attribute((TABLENS, "visibility")), Some("collapse"));
}

#[test]
#[ignore = "requires a LibreOffice Calc installation"]
fn calc_recalculates_biff_rounding_after_import() {
    let body = r#"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="2.7"/><table:table-cell table:formula="of:=FLOOR([.A1];1)" office:value-type="float" office:value="99"/><table:table-cell table:formula="of:=CEILING([.A1];1;1)" office:value-type="float" office:value="99"/></table:table-row></table:table>"#;
    let bytes = convert(&ods(body), FileFormat::Xls, &Options::new())
        .unwrap()
        .output;
    let tmp = tempfile::tempdir().unwrap();
    let file = tmp.path().join("rounding.xls");
    std::fs::write(&file, bytes).unwrap();
    let status = std::process::Command::new(
        std::env::var_os("LITCHI_TEST_SOFFICE").unwrap_or_else(|| "soffice".into()),
    )
    .arg("--headless")
    .arg(format!(
        "-env:UserInstallation=file://{}",
        tmp.path().join("profile").display()
    ))
    .args(["--convert-to", "csv", "--outdir"])
    .arg(tmp.path())
    .arg(file)
    .status()
    .unwrap();
    assert!(status.success());
    let csv = std::fs::read_to_string(tmp.path().join("rounding.csv")).unwrap();
    assert_eq!(
        csv.trim().split(',').skip(1).collect::<Vec<_>>(),
        ["2", "3"]
    );
}

#[test]
fn a_custom_epoch_reports_loss_for_plain_date_arithmetic() {
    let body = r#"<table:calculation-settings><table:null-date table:date-value="1900-01-01"/></table:calculation-settings><table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="43829" table:formula="of:=DATE(2020;1;1)"/></table:table-row></table:table>"#;
    let (_, r) = workbook(body);
    assert_eq!(
        r.findings_in(Category::Calculation)
            .filter(|f| f.reason == Reason::NotRepresentable)
            .count(),
        1
    );
}

#[test]
fn inherited_unmapped_cell_properties_prevent_strict_export() {
    let styles = r#"<style:style style:name="p" style:family="table-cell"><style:table-cell-properties style:print-content="false"/></style:style><style:style style:name="c" style:family="table-cell" style:parent-style-name="p"/>"#;
    let body = r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="c" office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
    let src = sample(Kind::Spreadsheet, styles, body);
    assert!(
        matches!(inspect(&src,FileFormat::Xlsx,&Options::new().on_loss(crate::OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::CellStyles)
    );
}

#[test]
fn relative_sheet_offsets_in_names_are_reported_when_excel_cannot_store_them() {
    let (_, r) = workbook(
        r#"<table:table table:name="S"/><table:table table:name="T"/><table:named-expressions><table:named-expression table:name="nextsheet" table:base-cell-address="$S.$A$1" table:expression="of:=[T.A1]"/></table:named-expressions>"#,
    );
    assert_eq!(
        r.findings_in(Category::DefinedNames)
            .filter(|f| matches!(f.location, Location::DefinedName { .. }))
            .count(),
        1
    );
}

#[test]
fn backward_relative_named_areas_keep_their_extent_in_one_offset() {
    let (book, report) = workbook(
        r#"<table:table table:name="S"/><table:named-expressions><table:named-expression table:name="prior" table:base-cell-address="$S.$B$2" table:expression="of:=SUM([.A1:.A2])"/><table:named-expression table:name="mixed" table:base-cell-address="$S.$B$2" table:expression="of:=SUM([.A1:.$D$8])"/></table:named-expressions>"#,
    );
    assert_eq!(
        litchi_sheet::formula::text::print(book.names[0].formula.as_ref().unwrap()),
        "SUM(OFFSET(A1,-1,-1,2,1))"
    );
    assert_eq!(
        report
            .findings_in(Category::DefinedNames)
            .filter(|f| matches!(f.location, Location::DefinedName { .. }))
            .count(),
        2
    );
}

#[test]
fn unknown_cell_attributes_are_reported_even_when_the_value_looks_like_a_default() {
    let input = ods(
        r#"<table:table table:name="S"><table:table-row><table:table-cell xmlns:ext="urn:test" ext:visibility="false" office:value-type="float" office:value="7"/></table:table-row></table:table>"#,
    );
    let result = inspect(
        &input,
        FileFormat::Xlsx,
        &Options::new().on_loss(crate::OnLoss::Fail),
    );
    assert!(matches!(result,Err(Error::LossRefused{finding}) if finding.category==Category::Cells));
}

#[test]
fn dates_before_the_excel_leap_day_report_the_serial_discontinuity() {
    let (book, report) = workbook(
        r#"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="date" office:date-value="1900-02-28"/><table:table-cell office:value-type="date" office:date-value="1900-03-01"/><table:table-cell table:formula="of:=[.B1]-[.A1]" office:value-type="float" office:value="1"/></table:table-row></table:table>"#,
    );
    assert!(matches!(book.sheets[0].cells[0].value, Value::Number(59.0)));
    assert_eq!(report.findings_in(Category::Calculation).count(), 1);
}

#[test]
fn hidden_protected_values_report_the_display_loss() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<style:style style:name="hidden" style:family="table-cell"><style:table-cell-properties style:cell-protect="hidden-and-protected"/></style:style>"#,
        r#"<table:table table:name="S" table:protected="true"><table:table-row><table:table-cell table:style-name="hidden" office:value-type="float" office:value="7"/></table:table-row></table:table>"#,
    );
    for target in [FileFormat::Xls, FileFormat::Xlsx] {
        assert!(
            matches!(inspect(&input,target,&Options::new().on_loss(crate::OnLoss::Fail)), Err(Error::LossRefused{finding}) if finding.category==Category::Protection)
        );
    }
}

#[test]
fn numeric_bold_and_approximated_cell_typography_are_distinguished() {
    let props = r##"<style:style style:name="S" style:family="table-cell"><style:text-properties fo:font-weight="700" fo:font-style="oblique" style:text-underline-style="dotted"/><style:table-cell-properties fo:border="1pt groove #ff0000"/></style:style>"##;
    let input = sample(
        Kind::Spreadsheet,
        props,
        r#"<table:table table:name="T"><table:table-row><table:table-cell table:style-name="S" office:value-type="float" office:value="1"/></table:table-row></table:table>"#,
    );
    let opts = Options::new();
    let mut rec = Recorder::new(&opts);
    let book = read(&input, &mut rec).unwrap();
    let xf = &book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize];
    let font = &book.styles.fonts[xf.font as usize];
    assert!(font.bold && font.italic);
    assert_eq!(
        book.styles.borders[xf.border as usize].left.style,
        LineStyle::Double
    );
    let report = rec.finish(()).report;
    assert!(
        report
            .findings_in(Category::CharacterFormatting)
            .next()
            .is_some()
    );
    assert!(report.findings_in(Category::CellStyles).next().is_some());
}

#[test]
fn scalar_and_scientific_number_styles_retain_precision_and_exponent_fields() {
    for (pat, expected) in [
        (
            r#"<number:number number:min-integer-digits="1"/>"#,
            "General",
        ),
        (
            r#"<number:scientific-number number:decimal-places="2" number:min-exponent-digits="5" number:forced-exponent-sign="false"/>"#,
            "0.00E-00000",
        ),
    ] {
        let styles = format!(
            r#"<number:number-style style:name="numeric">{pat}</number:number-style><style:style style:family="table-cell" style:name="styled" style:data-style-name="numeric"/>"#
        );
        let input = sample(
            Kind::Spreadsheet,
            &styles,
            r#"<table:table table:name="T"><table:table-row><table:table-cell table:style-name="styled" office:value-type="float" office:value="1234.567"/></table:table-row></table:table>"#,
        );
        let opts = Options::new();
        let book = read(&input, &mut Recorder::new(&opts)).unwrap();
        let xf = &book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize];
        assert_eq!(
            book.styles.number_format_code(xf.number_format).as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn date_fallback_preserves_the_effective_row_or_column_cell_format() {
    let styles = r##"<style:style style:name="blue" style:family="table-cell"><style:table-cell-properties fo:background-color="#0000ff"/></style:style>"##;
    for (column, row) in [
        (r#" table:default-cell-style-name="blue""#, ""),
        ("", r#" table:default-cell-style-name="blue""#),
    ] {
        let body = format!(
            r#"<table:table table:name="T"><table:table-column{column}/><table:table-row{row}><table:table-cell office:value-type="date" office:date-value="2024-01-01"/></table:table-row></table:table>"#
        );
        let opts = Options::new();
        let book = read(
            &sample(Kind::Spreadsheet, styles, &body),
            &mut Recorder::new(&opts),
        )
        .unwrap();
        let xf = &book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize];
        assert_ne!(xf.fill, 0);
        assert_eq!(xf.number_format, 14);
    }
}

#[test]
fn print_area_titles_and_excluded_sheets_have_distinct_dispositions() {
    let (book, report) = workbook(
        r#"<table:table table:name="S" table:print-ranges="S.A1:S.C8"><table:table-header-rows><table:table-row table:number-rows-repeated="2"/></table:table-header-rows></table:table><table:table table:name="Excluded" table:print="false"/>"#,
    );
    assert_eq!(
        book.names.iter().map(|n| n.builtin).collect::<Vec<_>>(),
        [Some(BuiltinName::PrintArea), Some(BuiltinName::PrintTitles)]
    );
    assert!(
        matches!(book.names[1].formula.as_ref(),Some(Expr::Reference(r)) if matches!(r.target,Target::Rows(a,b) if a.row==0 && b.row==1))
    );
    assert!(report.findings_in(Category::PrintSettings).next().is_some());
}

#[test]
fn unconsumed_markup_is_reported_in_every_package_part_in_both_families() {
    use crate::shared::odf::package::{self, StylesXml};
    let extra = r#" xmlns:extra="urn:extra" extra:visible="0""#;
    for (kind, target) in [
        (Kind::Spreadsheet, FileFormat::Xlsx),
        (Kind::Presentation, FileFormat::Pptx),
    ] {
        let options = Options::new();
        for part in ["content.xml", "styles.xml", "settings.xml", "meta.xml"] {
            let input=package::write(kind,&options,|p|{
                let content=package::content_xml(kind,"","",match target {
                    FileFormat::Xlsx=>r#"<table:table table:name="S"/>"#,
                    _=>r#"<draw:page draw:name="Slide"/>"#
                });
                let styles=StylesXml::default().to_xml();
                for (path,mut xml) in [("content.xml",content),("styles.xml",styles),("settings.xml",r#"<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:settings/></office:document-settings>"#.into()),("meta.xml",r#"<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><office:meta/></office:document-meta>"#.into())] {
                    if path==part {let root=xml.find("<office:document-").unwrap();let pos=root+xml[root..].find([' ','>']).unwrap();xml.insert_str(pos,extra);}
                    p.add_xml(path,xml.as_bytes())?;
                }
                Ok(())
            }).unwrap();
            let report = convert(&input, target, &options).unwrap().report;
            assert!(
                report.findings().iter().any(|f| {
                    let detail = format!("{:?}", f.reason);
                    detail.contains(part) && detail.contains("{urn:extra}visible")
                }),
                "{part}"
            );
            assert!(matches!(
                convert(&input, target, &Options::new().on_loss(crate::OnLoss::Fail)),
                Err(Error::LossRefused { .. })
            ));
        }
    }
}

#[test]
fn binary_sheet_print_names_require_a_print_settings_finding() {
    let input = ods(r#"<table:table table:name="S" table:print-ranges="S.A1:S.A4"/>"#);
    assert!(
        matches!(inspect(&input,FileFormat::Xlsb,&Options::new().on_loss(crate::OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::PrintSettings)
    );
}

#[test]
fn date_formulas_that_can_produce_early_serials_report_calculation_loss() {
    let (_, report) = workbook(
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=DATE(1900;2;28)" office:value-type="float" office:value="60"/></table:table-row></table:table>"#,
    );
    assert!(report.findings_in(Category::Calculation).next().is_some());
}

#[test]
fn named_font_faces_resolve_their_declared_svg_family() {
    use crate::shared::odf::package::{self, StylesXml};
    let styles=StylesXml{font_faces:r#"<style:font-face style:name="Alias" svg:font-family="Actual Font"/>"#.into(),styles:r#"<style:style style:name="Cell" style:family="table-cell"><style:text-properties style:font-name="Alias"/></style:style>"#.into(),..Default::default()};
    let body = r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="Cell" office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
    let options = Options::new();
    let input = package::write(Kind::Spreadsheet, &options, |p| {
        p.add_xml(
            "content.xml",
            package::content_xml(Kind::Spreadsheet, "", "", body).as_bytes(),
        )?;
        p.add_xml("styles.xml", styles.to_xml().as_bytes())
    })
    .unwrap();
    let book = read(&input, &mut Recorder::new(&options)).unwrap();
    let xf = &book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize];
    assert_eq!(book.styles.fonts[xf.font as usize].name, "Actual Font");
}

#[test]
fn calc_workbook_display_flags_and_table_overrides_reach_the_sheet_view() {
    use crate::shared::odf::package::{self, StylesXml};
    let body = r#"<table:table table:name="S"/>"#;
    let settings = r#"<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"><office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="ShowZeroValues" config:type="boolean">false</config:config-item><config:config-item config:name="HasColumnRowHeaders" config:type="boolean">false</config:config-item><config:config-item config:name="ShowFormulas" config:type="boolean">true</config:config-item></config:config-item-set></office:settings></office:document-settings>"#;
    let opts = Options::new();
    let input = package::write(Kind::Spreadsheet, &opts, |p| {
        p.add_xml(
            "content.xml",
            package::content_xml(Kind::Spreadsheet, "", "", body).as_bytes(),
        )?;
        p.add_xml("styles.xml", StylesXml::default().to_xml().as_bytes())?;
        p.add_xml("settings.xml", settings.as_bytes())
    })
    .unwrap();
    let book = read(&input, &mut Recorder::new(&opts)).unwrap();
    let view = &book.sheets[0].view;
    assert!(!view.headers && !view.zeros && view.formulas);
}

#[test]
fn named_cell_styles_remain_named_and_linked_to_the_cell_format() {
    use crate::shared::odf::package::{self, StylesXml};
    let styles=StylesXml{styles:r##"<style:style style:family="table-cell" style:name="Blue" style:display-name="Blue fill"><style:table-cell-properties fo:background-color="#2233ff"/></style:style>"##.into(),..Default::default()};
    let options = Options::new();
    let body = r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="Blue" office:value-type="float" office:value="1"/></table:table-row></table:table>"#;
    let input = package::write(Kind::Spreadsheet, &options, |p| {
        p.add_xml("styles.xml", styles.to_xml().as_bytes())?;
        p.add_xml(
            "content.xml",
            package::content_xml(Kind::Spreadsheet, "", "", body).as_bytes(),
        )
    })
    .unwrap();
    let book = read(&input, &mut Recorder::new(&options)).unwrap();
    let named = book
        .styles
        .cell_styles
        .iter()
        .find(|s| s.name == "Blue fill")
        .unwrap();
    let xf = &book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize];
    assert_eq!(xf.parent, Some(named.xf));
    assert_ne!(book.styles.style_xfs[named.xf as usize].fill, 0);
}

#[test]
fn odf_metadata_claims_follow_the_selected_workbook_writer() {
    use crate::shared::odf::package::{self, StylesXml};
    let options = Options::new();
    let meta = r#"<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"><office:meta><dc:title>Sheet title</dc:title><dc:language>fi</dc:language></office:meta></office:document-meta>"#;
    let input = package::write(Kind::Spreadsheet, &options, |p| {
        p.add_xml(
            "content.xml",
            package::content_xml(
                Kind::Spreadsheet,
                "",
                "",
                r#"<table:table table:name="S"/>"#,
            )
            .as_bytes(),
        )?;
        p.add_xml("styles.xml", StylesXml::default().to_xml().as_bytes())?;
        p.add_xml("meta.xml", meta.as_bytes())
    })
    .unwrap();
    let data = convert(&input, FileFormat::Xlsx, &Options::new())
        .unwrap()
        .output;
    let pkg = litchi_xlsx::Package::from_bytes(&data).unwrap();
    assert_eq!(pkg.metadata().unwrap().language.as_deref(), Some("fi"));
    assert!(
        matches!(inspect(&input,FileFormat::Xlsb,&Options::new().on_loss(crate::OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::Metadata)
    );
}

#[test]
fn default_named_style_keeps_a_repeated_blank_grid_implicit() {
    use crate::shared::odf::package::{self, StylesXml};
    let styles=StylesXml{styles:r##"<style:style style:family="table-cell" style:name="Default"><style:table-cell-properties fo:background-color="#abcdef"/></style:style>"##.into(),..Default::default()};
    let options = Options::new();
    let body = r#"<table:table table:name="S"><table:table-row table:number-rows-repeated="1048576"><table:table-cell table:style-name="Default" table:number-columns-repeated="16384"/></table:table-row></table:table>"#;
    let input = package::write(Kind::Spreadsheet, &options, |p| {
        p.add_xml("styles.xml", styles.to_xml().as_bytes())?;
        p.add_xml(
            "content.xml",
            package::content_xml(Kind::Spreadsheet, "", "", body).as_bytes(),
        )
    })
    .unwrap();
    let book = read(&input, &mut Recorder::new(&options)).unwrap();
    assert!(book.sheets[0].cells.is_empty());
    assert_ne!(book.styles.cell_xfs[0].fill, 0);
    assert_eq!(book.styles.style_xfs[0].fill, book.styles.cell_xfs[0].fill);
}

#[test]
fn binary_cells_with_explicit_unlocked_protection_report_the_lock_difference() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style>"#,
        r#"<table:table table:name="S" table:protected="true"><table:table-row><table:table-cell table:style-name="Open" office:value-type="float" office:value="9"/></table:table-row></table:table>"#,
    );
    let report = convert(&input, FileFormat::Xlsb, &Options::new())
        .unwrap()
        .report;
    assert!(report.findings_in(Category::Protection).next().is_some());
}

#[test]
fn binary_builtin_cell_formats_survive_beyond_the_individual_edit_limit() {
    let styles = r##"<style:style style:name="Blue" style:family="table-cell"><style:table-cell-properties fo:background-color="#5678ff"/></style:style>"##;
    let input = sample(
        Kind::Spreadsheet,
        styles,
        r#"<table:table table:name="S"><table:table-row table:number-rows-repeated="201"><table:table-cell table:style-name="Blue" table:number-columns-repeated="100" office:value-type="float" office:value="1"/></table:table-row></table:table>"#,
    );
    let result = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
    assert!(!result.report.findings().iter().any(|f| matches!(
        f.reason,
        Reason::ExceedsTargetLimit {
            limit: TargetLimit::CellFormats,
            ..
        }
    )));
    let options = Options::new();
    let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let back =
        crate::sheet::xlsb::read::read(&package, FileFormat::Xlsx, &mut Recorder::new(&options))
            .unwrap()
            .workbook;
    let last = back.sheets[0].cells.last().unwrap();
    assert_ne!(back.styles.cell_xfs[last.xf as usize].fill, 0);
}

#[test]
fn dotted_underlining_alone_is_a_character_formatting_approximation() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<style:style style:name="C" style:family="table-cell"><style:text-properties style:text-underline-style="dotted"/></style:style>"#,
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="C" office:value-type="float" office:value="7"/></table:table-row></table:table>"#,
    );
    assert!(
        matches!(inspect(&input,FileFormat::Xlsx,&Options::new().on_loss(crate::OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::CharacterFormatting)
    );
}

#[test]
fn oblique_alone_is_a_character_formatting_approximation() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<style:style style:name="C" style:family="table-cell"><style:text-properties fo:font-style="oblique"/></style:style>"#,
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="C" office:value-type="float" office:value="7"/></table:table-row></table:table>"#,
    );
    assert!(
        matches!(inspect(&input,FileFormat::Xlsx,&Options::new().on_loss(crate::OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::CharacterFormatting)
    );
}

#[test]
fn sheet_print_exclusion_alone_refuses_strict_export() {
    let input = ods(
        r#"<table:table table:name="Included"/><table:table table:name="Excluded" table:print="false"/>"#,
    );
    assert!(
        matches!(inspect(&input,FileFormat::Xlsx,&Options::new().on_loss(crate::OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::PrintSettings)
    );
}

#[test]
fn repeated_binary_custom_formats_keep_their_code_past_the_cell_edit_ceiling() {
    let styles = r#"<number:number-style style:name="N"><number:number number:min-integer-digits="1" number:decimal-places="3"/></number:number-style><style:style style:name="C" style:family="table-cell" style:data-style-name="N"/>"#;
    let src = sample(
        Kind::Spreadsheet,
        styles,
        r#"<table:table table:name="S"><table:table-row table:number-rows-repeated="201"><table:table-cell table:style-name="C" table:number-columns-repeated="100" office:value-type="float" office:value="7.125"/></table:table-row></table:table>"#,
    );
    let options = Options::new();
    let result = convert(&src, FileFormat::Xlsb, &options).unwrap();
    let p = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let model = crate::sheet::xlsb::read::read(&p, FileFormat::Xlsx, &mut Recorder::new(&options))
        .unwrap()
        .workbook;
    let xf = &model.styles.cell_xfs[model.sheets[0].cells.last().unwrap().xf as usize];
    assert_eq!(
        model.styles.number_format_code(xf.number_format).as_deref(),
        Some("0.000")
    );
}

#[test]
fn repeated_extension_fields_count_occurrences_without_merging_namespaces() {
    let body = r#"<table:table table:name="S" xmlns:a="urn:a" xmlns:b="urn:b"><table:table-row><table:table-cell a:flag="1"/><table:table-cell b:flag="1"/><table:table-cell a:flag="2"/></table:table-row></table:table>"#;
    let (_, report) = workbook(body);
    let reasons = report
        .findings()
        .iter()
        .map(|f| format!("{:?}", f.reason))
        .collect::<Vec<_>>();
    assert!(
        reasons
            .iter()
            .any(|v| v.contains("{urn:a}flag") && v.contains("occurrences: 2"))
    );
    assert!(
        reasons
            .iter()
            .any(|v| v.contains("{urn:b}flag") && v.contains("occurrences: 1"))
    );
}

#[test]
fn unused_named_cell_styles_have_a_style_xf_without_duplicate_cell_xfs() {
    use crate::shared::odf::package::{self, StylesXml};
    let styles=StylesXml{styles:r##"<style:style style:name="Unused" style:family="table-cell"><style:table-cell-properties fo:background-color="#445566"/></style:style>"##.into(),..Default::default()};
    let o = Options::new();
    let p = package::write(Kind::Spreadsheet, &o, |p| {
        p.add_xml("styles.xml", styles.to_xml().as_bytes())?;
        p.add_xml(
            "content.xml",
            package::content_xml(
                Kind::Spreadsheet,
                "",
                "",
                r#"<table:table table:name="S"/>"#,
            )
            .as_bytes(),
        )
    })
    .unwrap();
    let model = read(&p, &mut Recorder::new(&o)).unwrap();
    assert_eq!(model.styles.cell_xfs.len(), 1);
    let named = model
        .styles
        .cell_styles
        .iter()
        .find(|n| n.name == "Unused")
        .unwrap();
    assert_ne!(model.styles.style_xfs[named.xf as usize].fill, 0);
}

#[test]
fn subtotal_reports_filtered_rows_even_without_a_database_range() {
    let body = r#"<table:table table:name="S"><table:table-row table:visibility="filter"><table:table-cell office:value-type="float" office:value="10"/></table:table-row><table:table-row><table:table-cell office:value-type="float" office:value="30"/></table:table-row><table:table-row><table:table-cell table:formula="of:=SUBTOTAL(9;[.A1:.A2])" office:value-type="float" office:value="30"/></table:table-row></table:table>"#;
    let opts = Options::new().on_loss(crate::OnLoss::Fail);
    for target in [FileFormat::Xls, FileFormat::Xlsb, FileFormat::Xlsx] {
        assert!(
            matches!(inspect(&ods(body),target,&opts),Err(Error::LossRefused{finding}) if finding.category==Category::AutoFilters)
        );
    }
    let (_, report) = workbook(&body.replace("filter", "collapse"));
    assert_eq!(report.findings_in(Category::AutoFilters).count(), 0);
}

#[test]
fn explicit_zero_xfs_relock_blank_and_populated_cells_under_row_and_column_defaults() {
    let styles = r#"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style><style:style style:name="Locked" style:family="table-cell"><style:table-cell-properties style:cell-protect="protected"/></style:style>"#;
    for (row, col) in [
        (r#" table:default-cell-style-name="Open""#, ""),
        ("", r#" table:default-cell-style-name="Open""#),
    ] {
        let body = format!(
            r#"<table:table table:name="S" table:protected="true"><table:table-column table:number-columns-repeated="3"{col}/><table:table-row{row}><table:table-cell table:style-name="Locked"/><table:table-cell table:style-name="Locked" office:value-type="float" office:value="18"/><table:table-cell office:value-type="float" office:value="20"/></table:table-row></table:table>"#
        );
        let input = sample(Kind::Spreadsheet, styles, &body);
        let bytes = convert(&input, FileFormat::Xlsx, &Options::new())
            .unwrap()
            .output;
        let pkg = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let part = pkg
            .try_iter_parts()
            .map(|p| p.unwrap())
            .find(|p| p.partname().as_str() == "/xl/worksheets/sheet1.xml")
            .unwrap();
        let doc = roxmltree::Document::parse(std::str::from_utf8(part.blob()).unwrap()).unwrap();
        let xfs = doc
            .descendants()
            .filter(|n| n.tag_name().name() == "c")
            .map(|n| n.attribute("s"))
            .collect::<Vec<_>>();
        assert_eq!(xfs, [Some("0"), Some("0"), Some("1")]);
    }
}

#[test]
fn literal_number_punctuation_and_percentage_scaling_are_distinct() {
    for (family, literal, expected) in [
        ("number-style", "%", r#"0"%""#),
        ("currency-style", ",", r#"0",""#),
        ("percentage-style", "%", "0%"),
    ] {
        let styles = format!(
            r#"<number:{family} style:name="N"><number:number number:decimal-places="0"/><number:text>{literal}</number:text></number:{family}><style:style style:name="C" style:family="table-cell" style:data-style-name="N"/>"#
        );
        let input = sample(
            Kind::Spreadsheet,
            &styles,
            r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="C" office:value-type="float" office:value="18"/></table:table-row></table:table>"#,
        );
        let o = Options::new();
        let book = read(&input, &mut Recorder::new(&o)).unwrap();
        let xf = &book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize];
        assert_eq!(
            book.styles.number_format_code(xf.number_format).as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn explicit_empty_number_format_suppresses_the_display_but_keeps_the_value() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<number:number-style style:name="Blank"><number:text/></number:number-style><style:style style:name="C" style:family="table-cell" style:data-style-name="Blank"/>"#,
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="C" office:value-type="float" office:value="123"/></table:table-row></table:table>"#,
    );
    let opts = Options::new();
    let book = read(&input, &mut Recorder::new(&opts)).unwrap();
    let cell = &book.sheets[0].cells[0];
    assert_eq!(cell.value, Value::Number(123.));
    let xf = &book.styles.cell_xfs[cell.xf as usize];
    assert_eq!(
        book.styles.number_format_code(xf.number_format).as_deref(),
        Some(";;")
    );
}

#[test]
fn covered_cell_format_references_are_independent_of_their_other_uses() {
    let styles = r##"<style:style style:name="C" style:family="table-cell"><style:table-cell-properties fo:background-color="#11ff22" fo:border-right="1pt solid #ff0000"/></style:style>"##;
    let input = sample(
        Kind::Spreadsheet,
        styles,
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:number-columns-spanned="2"/><table:covered-table-cell table:style-name="C"/><table:table-cell table:style-name="C" office:value-type="float" office:value="5"/></table:table-row></table:table>"#,
    );
    let options = Options::new();
    let mut rec = Recorder::new(&options);
    read(&input, &mut rec).unwrap();
    assert!(
        rec.finish(())
            .report
            .findings_in(Category::CellStyles)
            .any(|f| f.location
                == Location::Cell {
                    sheet: 0,
                    row: 0,
                    column: 1
                })
    );
}

#[test]
fn a_covered_unlocked_cell_on_a_protected_sheet_requires_a_finding() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style>"#,
        r#"<table:table table:name="S" table:protected="true"><table:table-row><table:table-cell table:number-columns-spanned="2"/><table:covered-table-cell table:style-name="Open"/><table:table-cell table:style-name="Open" office:value-type="float" office:value="1"/></table:table-row></table:table>"#,
    );
    assert!(
        matches!(inspect(&input,FileFormat::Xlsx,&Options::new().on_loss(crate::OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::Protection)
    );
}

#[test]
fn dates_with_a_clock_get_a_datetime_format_without_a_data_style() {
    let (book, _) = workbook(
        r#"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="date" office:date-value="2025-02-07T14:29:00"/><table:table-cell office:value-type="date" office:date-value="2025-02-07T14:29:35"/><table:table-cell office:value-type="date" office:date-value="2025-02-07"/></table:table-row></table:table>"#,
    );
    let formats = book.sheets[0]
        .cells
        .iter()
        .map(|c| book.styles.cell_xfs[c.xf as usize].number_format)
        .collect::<Vec<_>>();
    assert_eq!(
        book.styles.number_format_code(formats[0]).as_deref(),
        Some("mm/dd/yy hh:mm AM/PM")
    );
    assert_eq!(formats[2], 14);
    assert!(
        book.styles
            .number_format_code(formats[1])
            .unwrap()
            .contains("h:mm:ss")
    );
}

#[test]
fn hyperlink_targets_resolve_dotted_names_before_sheet_qualified_addresses() {
    let body = r##"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="string"><text:p><text:a xlink:href="#Sales.Total">Name</text:a></text:p></table:table-cell><table:table-cell office:value-type="string"><text:p><text:a xlink:href="#'Q1 Costs'.A2:.B2">Area</text:a></text:p></table:table-cell></table:table-row></table:table><table:table table:name="Q1 Costs"/><table:named-expressions><table:named-range table:name="Sales.Total" table:base-cell-address="$S.$A$1" table:cell-range-address="$S.$A$2:.$B$2"/></table:named-expressions>"##;
    let (book, report) = workbook(body);
    let links = &book.sheets[0].hyperlinks;
    assert_eq!(links[0].location.as_deref(), Some("Sales.Total"));
    assert_eq!(links[1].location.as_deref(), Some("'Q1 Costs'!A2:B2"));
    assert_eq!(report.findings_in(Category::Hyperlinks).count(), 0);
}

#[test]
fn unresolved_spreadsheet_fragments_require_a_link_finding() {
    let (_, report) = workbook(
        r##"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="string"><text:p><text:span><text:a xlink:href="#Missing.A1">Jump</text:a></text:span></text:p></table:table-cell></table:table-row></table:table>"##,
    );
    assert!(report.findings_in(Category::Hyperlinks).any(|f| f.reason
        == Reason::ReferenceNotTranslatable
        && f.location
            == Location::Cell {
                sheet: 0,
                row: 0,
                column: 0
            }));
}

#[test]
fn excel_sheet_name_restrictions_are_reported_and_references_follow_the_sheet() {
    let body = r##"<table:table table:name="Budget"><table:table-row><table:table-cell table:formula="of:=['Q1/Q2'.A1]+[BUDGET.A1]" office:value-type="float" office:value="3"/><table:table-cell office:value-type="string"><text:p><text:a xlink:href="#'Q1/Q2'.A1">jump</text:a></text:p></table:table-cell></table:table-row></table:table><table:table table:name="BUDGET"/><table:table table:name="Q1/Q2"/><table:table table:name="Sheet1"/>"##;
    let (book, report) = workbook(body);
    assert_eq!(
        report
            .findings_in(Category::SheetViews)
            .filter(|f| matches!(f.location, Location::Sheet { .. }))
            .count(),
        2
    );
    assert_eq!(book.sheets[1].name, "Sheet2");
    assert_eq!(book.sheets[2].name, "Sheet3");
    assert_eq!(
        book.sheets[0].hyperlinks[0].location.as_deref(),
        Some("Sheet3!A1")
    );
    let expr = &book.sheets[0].cells[0].formula.as_ref().unwrap().expr;
    assert_eq!(
        litchi_sheet::formula::text::print(expr),
        "Sheet3!A1+Sheet2!A1"
    );
    for target in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
        assert!(
            matches!(inspect(&ods(body),target,&Options::new().on_loss(crate::OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::SheetViews)
        );
        assert!(convert(&ods(body), target, &Options::new()).is_ok());
    }
}

#[test]
fn inspecting_sheet_fields_cannot_consume_an_attribute_on_a_different_element() {
    let rows = r#"<table:table table:name="S"><table:table-row table:display="false"><table:table-cell office:value-type="float" office:value="2"/></table:table-row></table:table>"#;
    let style = r##"<style:style style:name="X" style:family="table-cell" draw:name="extra"><style:table-cell-properties fo:background-color="#54be45"/></style:style>"##;
    let good = rows.replace(r#" table:display="false""#, "").replace(
        "office:value-type",
        r#"table:style-name="X" office:value-type"#,
    );
    for (src, field) in [
        (ods(rows), "}display"),
        (sample(Kind::Spreadsheet, style, &good), "}name"),
    ] {
        let options = Options::new();
        let mut rec = Recorder::new(&options);
        read(&src, &mut rec).unwrap();
        let report = rec.finish(()).report;
        assert!(report.findings().iter().any(|f|matches!(&f.reason,Reason::UnmappedOdf{attribute:Some(a),..} if a.ends_with(field))),"{report:?}");
    }
}

#[test]
fn partial_unlocked_rows_leave_unwritten_columns_locked() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style>"#,
        r#"<table:table table:name="S" table:protected="true"><table:table-column table:number-columns-repeated="3"/><table:table-row table:default-cell-style-name="Open"><table:table-cell office:value-type="float" office:value="18"/><table:table-cell/></table:table-row></table:table>"#,
    );
    let options = Options::new();
    let book = read(&input, &mut Recorder::new(&options)).unwrap();
    let sheet = &book.sheets[0];
    assert_eq!(sheet.cells.len(), 2);
    assert!(
        sheet
            .cells
            .iter()
            .all(|c| !book.styles.cell_xfs[c.xf as usize].locked)
    );
    assert_eq!(sheet.rows[&0].xf, Some(0));
}

#[test]
fn a_general_time_formula_carries_a_clock_format_into_binary_workbooks() {
    let (book, _) = workbook(
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=TIME(25;5;0)" office:value-type="float" office:value="0.0451388889"/></table:table-row></table:table>"#,
    );
    let xf = book.sheets[0].cells[0].xf;
    assert_eq!(
        book.styles
            .number_format_code(book.styles.cell_xfs[xf as usize].number_format)
            .as_deref(),
        Some("hh:mm:ss AM/PM")
    );
}

#[test]
fn repeated_blank_format_resets_keep_one_attribute_per_contiguous_cell() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style><style:style style:name="Locked" style:family="table-cell"><style:table-cell-properties style:cell-protect="protected"/></style:style>"#,
        r#"<table:table table:name="S" table:protected="true">
        <table:table-column table:number-columns-repeated="2" table:default-cell-style-name="Open"/>
        <table:table-column/>
        <table:table-column table:number-columns-repeated="3" table:default-cell-style-name="Open"/>
        <table:table-row><table:table-cell table:style-name="Locked" table:number-columns-repeated="2"/>
        <table:table-cell/>
        <table:table-cell table:style-name="Locked" table:number-columns-repeated="2"/>
        <table:table-cell office:value-type="float" office:value="42"/></table:table-row></table:table>"#,
    );
    let options = Options::new();
    let bytes = convert(&input, FileFormat::Xlsx, &options).unwrap().output;
    let pkg = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
    let book = crate::sheet::xlsx::read::read(&pkg, FileFormat::Xlsx, &mut Recorder::new(&options))
        .unwrap()
        .workbook;
    let cells = &book.sheets[0].cells;
    let positions = cells
        .iter()
        .map(|c| (c.column, book.styles.cell_xfs[c.xf as usize].locked))
        .collect::<Vec<_>>();
    assert_eq!(
        positions,
        [(0, true), (1, true), (3, true), (4, true), (5, false)]
    );
    assert_eq!(cells[4].value, Value::Number(42.));
    let package = pkg.into_plain_opc();
    let part = package
        .try_iter_parts()
        .map(|p| p.unwrap())
        .find(|p| p.partname().as_str() == "/xl/worksheets/sheet1.xml")
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    assert_eq!(xml.matches(r#"<c s="0"/>"#).count(), 2, "{xml}");
}

#[test]
fn protected_column_defaults_end_at_the_declared_cells() {
    let styles = r#"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style>"#;
    for width in 1..=3 {
        let input = sample(
            Kind::Spreadsheet,
            styles,
            &format!(
                r#"<table:table table:name="S" table:protected="true"><table:table-column table:number-columns-repeated="3" table:default-cell-style-name="Open"/><table:table-row><table:table-cell office:value-type="float" office:value="21" table:number-columns-repeated="{width}"/></table:table-row></table:table>"#
            ),
        );
        let options = Options::new();
        let book = read(&input, &mut Recorder::new(&options)).unwrap();
        let sheet = &book.sheets[0];
        assert!(sheet.columns.iter().all(|b| b.xf.unwrap_or(0) == 0));
        assert_eq!(sheet.cells.len(), width);
        assert!(
            sheet
                .cells
                .iter()
                .all(|c| !book.styles.cell_xfs[c.xf as usize].locked)
        );
        assert!(book.styles.cell_xfs[0].locked);
    }
}

#[test]
fn conflicting_lock_defaults_require_a_protection_finding() {
    let styles = r#"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style><style:style style:name="Closed" style:family="table-cell"><style:table-cell-properties style:cell-protect="protected"/></style:style>"#;
    for (row, column) in [("Open", "Closed"), ("Closed", "Open")] {
        for width in 1..=3 {
            let input = sample(
                Kind::Spreadsheet,
                styles,
                &format!(
                    r#"<table:table table:name="S" table:protected="true"><table:table-column table:number-columns-repeated="3" table:default-cell-style-name="{column}"/><table:table-row table:default-cell-style-name="{row}"><table:table-cell table:number-columns-repeated="{width}" office:value-type="float" office:value="22"/></table:table-row></table:table>"#
                ),
            );
            for target in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
                assert!(
                    matches!(inspect(&input,target,&Options::new().on_loss(crate::OnLoss::Fail)), Err(Error::LossRefused{finding}) if finding.category==Category::Protection)
                );
            }
        }
    }
}

#[test]
fn inherited_covered_cells_report_each_missing_lock_and_fill() {
    for (protection, property, category) in [
        ("true", r#"style:cell-protect="none""#, Category::Protection),
        (
            "false",
            r##"fo:background-color="#0000ff""##,
            Category::CellStyles,
        ),
    ] {
        for origin in ["row", "column"] {
            let styles = format!(
                r#"<style:style style:name="X" style:family="table-cell"><style:table-cell-properties {property}/></style:style>"#
            );
            let default = |kind| {
                if kind == origin {
                    r#" table:default-cell-style-name="X""#
                } else {
                    ""
                }
            };
            let body = format!(
                r#"<table:table table:name="S" table:protected="{protection}"><table:table-column table:number-columns-repeated="3"{}/><table:table-row{}><table:table-cell table:number-columns-spanned="2" office:value-type="string"><text:p>Merged</text:p></table:table-cell><table:covered-table-cell/><table:table-cell office:value-type="float" office:value="11"/></table:table-row></table:table>"#,
                default("column"),
                default("row")
            );
            let input = sample(Kind::Spreadsheet, &styles, &body);
            let opts = Options::new();
            let mut rec = Recorder::new(&opts);
            read(&input, &mut rec).unwrap();
            assert!(
                rec.finish(())
                    .report
                    .findings_in(category)
                    .any(|f| f.location
                        == Location::Cell {
                            sheet: 0,
                            row: 0,
                            column: 1
                        })
            );
        }
    }
}

#[test]
fn collapsed_outline_does_not_hide_subtotal_members() {
    for visibility in [
        "",
        r#" table:visibility="visible""#,
        r#" table:visibility="collapse""#,
    ] {
        let body = format!(
            r#"<table:table table:name="S"><table:table-row-group table:display="false"><table:table-row{visibility}><table:table-cell office:value-type="float" office:value="11"/></table:table-row></table:table-row-group><table:table-row><table:table-cell office:value-type="float" office:value="9"/></table:table-row><table:table-row><table:table-cell table:formula="of:=SUBTOTAL(109;[.A1:.A2])" office:value-type="float" office:value="20"/></table:table-row></table:table>"#
        );
        let (book, report) = workbook(&body);
        let hidden = visibility.contains("collapse");
        let rows = &book.sheets[0].rows;
        assert_eq!(rows[&0].hidden, hidden);
        assert_eq!(rows.get(&1).is_some_and(|row| row.collapsed), hidden);
        if !hidden {
            assert!(report.findings_in(Category::Calculation).next().is_some());
        }
    }
}

#[test]
fn empty_numeric_sections_still_display_text() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<number:number-style style:name="N"><number:text/></number:number-style><style:style style:name="X" style:family="table-cell" style:data-style-name="N"/>"#,
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="X" office:value-type="string"><text:p>Hi</text:p></table:table-cell><table:table-cell table:style-name="X" office:value-type="float" office:value="123"/></table:table-row></table:table>"#,
    );
    let opts = Options::new();
    let book = read(&input, &mut Recorder::new(&opts)).unwrap();
    for cell in &book.sheets[0].cells {
        let id = book.styles.cell_xfs[cell.xf as usize].number_format;
        assert_eq!(book.styles.number_format_code(id).as_deref(), Some(";;"));
    }
    assert_eq!(book.strings[0].text, "Hi");
}

#[test]
fn date_functions_and_clock_arithmetic_do_not_silently_display_serials() {
    for (formula, cache) in [
        ("DATE(2020;5;14)", "43965"),
        ("TIME(22;0;0)+1", "1.91666667"),
        ("DATE(2020;5;14)+TIME(12;15;0)", "43965.51041667"),
    ] {
        let body = format!(
            r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:={formula}" office:value-type="float" office:value="{cache}"/></table:table-row></table:table>"#
        );
        let (book, report) = workbook(&body);
        let cell = &book.sheets[0].cells[0];
        if formula.contains('+') {
            assert!(report.findings_in(Category::NumberFormats).next().is_some());
        } else {
            assert_eq!(
                book.styles
                    .number_format_code(book.styles.cell_xfs[cell.xf as usize].number_format)
                    .as_deref(),
                Some("mm/dd/yy")
            );
        }
    }
}

#[test]
fn conditional_styles_keep_number_formats_and_report_missing_properties() {
    let body = r#"<table:calculation-settings table:case-sensitive="false"/><table:table table:name="S"><table:table-row><table:table-cell table:style-name="X" office:value-type="float" office:value="3"/></table:table-row></table:table>"#;
    for (format, expected) in [
        (
            r#"<number:number-style style:name="N"><number:text/></number:number-style>"#,
            ";;",
        ),
        (
            r#"<number:percentage-style style:name="N"><number:number number:decimal-places="0"/><number:text>%</number:text></number:percentage-style>"#,
            "0%",
        ),
    ] {
        let styles = format!(
            r#"{format}<style:style style:name="Y" style:family="table-cell" style:data-style-name="N"/><style:style style:name="X" style:family="table-cell"><style:map style:condition="cell-content()&gt;0" style:apply-style-name="Y"/></style:style>"#
        );
        let input = sample(Kind::Spreadsheet, &styles, body);
        let opts = Options::new();
        let book = read(&input, &mut Recorder::new(&opts)).unwrap();
        let cf = &book.sheets[0].conditional_formats[0];
        assert_eq!(
            cf.style.number_format.as_ref().map(|(_, v)| v.as_str()),
            Some(expected)
        );
        let report = convert(&input, FileFormat::Xls, &opts).unwrap().report;
        assert!(
            report
                .findings_in(Category::ConditionalFormatting)
                .next()
                .is_some()
        );
    }
}

#[test]
fn conditional_properties_are_audited_against_the_differential_format() {
    let body = r#"<table:calculation-settings table:case-sensitive="false"/><table:table table:name="S"><table:table-row><table:table-cell table:style-name="X" office:value-type="float" office:value="3"/></table:table-row></table:table>"#;
    for (attr, loss) in [
        (r#"fo:font-size="28pt""#, true),
        (r#"style:text-line-through-style="solid""#, false),
    ] {
        let styles = format!(
            r#"<style:style style:name="X" style:family="table-cell"><style:map style:condition="cell-content()&gt;0" style:apply-style-name="Y"/></style:style><style:style style:name="Y" style:family="table-cell"><style:text-properties {attr}/></style:style>"#
        );
        let input = sample(Kind::Spreadsheet, &styles, body);
        let options = Options::new();
        let mut rec = Recorder::new(&options);
        let book = read(&input, &mut rec).unwrap();
        if loss {
            assert!(
                rec.finish(())
                    .report
                    .findings_in(Category::ConditionalFormatting)
                    .next()
                    .is_some()
            );
        } else {
            assert_eq!(
                book.sheets[0].conditional_formats[0].style.strike,
                Some(true)
            );
        }
    }
}

#[test]
fn inherited_conditional_maps_cover_the_cells_that_use_them() {
    let styles = r##"<style:style style:name="X" style:family="table-cell"><style:map style:condition="cell-content()&gt;0" style:apply-style-name="Y"/></style:style><style:style style:name="Y" style:family="table-cell"><style:table-cell-properties fo:background-color="#0000ff"/></style:style>"##;
    for origin in ["row", "column"] {
        let default = |kind| {
            if kind == origin {
                r#" table:default-cell-style-name="X""#
            } else {
                ""
            }
        };
        let input = sample(
            Kind::Spreadsheet,
            styles,
            &format!(
                r#"<table:table table:name="S"><table:table-column table:number-columns-repeated="3"{}/><table:table-row{}><table:table-cell office:value-type="float" office:value="3"/><table:table-cell table:style-name="X" office:value-type="float" office:value="4"/><table:table-cell table:style-name="X" office:value-type="float" office:value="-3"/></table:table-row></table:table>"#,
                default("column"),
                default("row")
            ),
        );
        let opts = Options::new();
        let book = read(&input, &mut Recorder::new(&opts)).unwrap();
        let ranges = book.sheets[0]
            .conditional_formats
            .iter()
            .flat_map(|cf| cf.ranges.iter().copied())
            .collect::<Vec<_>>();
        assert_eq!(
            ranges,
            [Range::cell(0, 0), Range::cell(0, 1), Range::cell(0, 2)]
        );
    }
}

#[test]
fn sheet_name_whitespace_cannot_alias_another_tab_or_break_references() {
    for code in ["&#10;", "&#9;", "&#13;"] {
        for extra in [
            "",
            r#"<table:table table:name="Foo bar"><table:table-row><table:table-cell office:value-type="float" office:value="99"/></table:table-row></table:table>"#,
        ] {
            let src = ods(&format!(
                r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=['Foo{code}bar'.A1]" office:value-type="float" office:value="51"/></table:table-row></table:table><table:table table:name="Foo{code}bar"><table:table-row><table:table-cell office:value-type="float" office:value="51"/></table:table-row></table:table>{extra}<table:named-expressions><table:named-range table:name="Revenue" table:cell-range-address="$'Foo{code}bar'.$A$1" table:base-cell-address="$S.$A$1"/></table:named-expressions>"#
            ));
            let result = convert(&src, FileFormat::Xlsx, &Options::new()).unwrap();
            assert!(
                result
                    .report
                    .findings_in(Category::SheetViews)
                    .next()
                    .is_some()
            );
            let pkg = litchi_xlsx::Package::from_bytes(&result.output).unwrap();
            let options = Options::new();
            let sheet = crate::sheet::xlsx::read::read(
                &pkg,
                FileFormat::Xlsx,
                &mut Recorder::new(&options),
            )
            .unwrap()
            .workbook;
            assert_eq!(sheet.sheets[1].name, "Sheet1");
            let print = litchi_sheet::formula::text::print;
            assert!(
                print(&sheet.sheets[0].cells[0].formula.as_ref().unwrap().expr).contains("Sheet1!")
            );
            assert!(print(sheet.names[0].formula.as_ref().unwrap()).contains("Sheet1!"));
        }
    }
}

#[test]
fn generated_sheet_names_cannot_capture_unresolved_internal_links() {
    let body = r##"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="string"><text:p><text:a xlink:href="#Sheet1.A1">Missing</text:a></text:p></table:table-cell><table:table-cell office:value-type="string"><text:p><text:a xlink:href="#'VeryLongWorksheetNameDomesticSales2025'.A1">Real</text:a></text:p></table:table-cell></table:table-row></table:table><table:table table:name="VeryLongWorksheetNameDomesticSales2025"/>"##;
    let (book, report) = workbook(body);
    assert!(report.findings_in(Category::Hyperlinks).next().is_some());
    let links = &book.sheets[0].hyperlinks;
    assert_eq!(links.len(), 1);
    assert_eq!(links[0].range.first_column, 1);
    assert_eq!(links[0].location.as_deref(), Some("Sheet1!A1"));
}

#[test]
fn formula_strings_follow_renames_and_dynamic_references_require_findings() {
    let name = "VeryLongWorksheetNameDomesticSales2025";
    let body = format!(
        r##"<table:table table:name="S"><table:table-row>
    <table:table-cell table:formula="of:=INDIRECT(ADDRESS(1;1;1;1;&quot;{name}&quot;))" office:value-type="float" office:value="125"/>
    <table:table-cell table:formula="of:=HYPERLINK(&quot;#'{name}'.A1&quot;;&quot;Go&quot;)" office:value-type="string" office:string-value="Go"/>
    <table:table-cell table:formula="of:=INDIRECT(&quot;'{name}'.A1&quot;)" office:value-type="float" office:value="125"/>
    <table:table-cell table:formula="of:=INDIRECT([.B1])" office:value-type="float" office:value="125"/>
    <table:table-cell table:formula="of:=HYPERLINK([.B1];&quot;Jump&quot;)" office:value-type="string" office:string-value="Jump"/>
    </table:table-row></table:table><table:table table:name="{name}"><table:table-row><table:table-cell office:value-type="float" office:value="125"/></table:table-row></table:table>"##
    );
    let (book, report) = workbook(&body);
    let print = |c: usize| {
        litchi_sheet::formula::text::print(&book.sheets[0].cells[c].formula.as_ref().unwrap().expr)
    };
    assert_eq!(print(0), r#"INDIRECT(ADDRESS(1,1,1,1,"Sheet1"))"#);
    assert_eq!(print(1), r##"HYPERLINK("#Sheet1!A1","Go")"##);
    assert_eq!(
        print(2),
        r#"INDIRECT("'VeryLongWorksheetNameDomesticSales2025'.A1")"#
    );
    for (column, category) in [(3, Category::Formulas), (4, Category::Hyperlinks)] {
        assert!(report.findings_in(category).any(|f| f.location
            == Location::Cell {
                sheet: 0,
                row: 0,
                column
            }));
    }
}

#[test]
fn repeating_a_formula_row_is_a_reported_expansion() {
    let src = ods(
        r#"<table:table table:name="S"><table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="2" table:formula="of:=LEN(&quot;North region&quot;)" office:value-type="float" office:value="12"/></table:table-row></table:table>"#,
    );
    let opts = Options::new().on_loss(crate::OnLoss::Fail);
    assert!(
        matches!(inspect(&src,FileFormat::Xlsx,&opts), Err(Error::LossRefused{finding}) if finding.category==Category::Formulas)
    );
}

#[test]
fn general_clocks_preserve_padded_hours_and_optional_precision_is_reported() {
    let (book, report) = workbook(
        r#"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="time" office:time-value="PT1H2M3S"/><table:table-cell office:value-type="date" office:date-value="2025-03-02T10:21:45"/></table:table-row></table:table>"#,
    );
    let xf = &book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize];
    assert_eq!(
        book.styles.number_format_code(xf.number_format).as_deref(),
        Some("hh:mm:ss AM/PM")
    );
    assert!(report.findings_in(Category::NumberFormats).next().is_some());
    let input = sample(
        Kind::Spreadsheet,
        r#"<number:number-style style:name="N"><number:number number:decimal-places="2" number:min-decimal-places="0"/></number:number-style><style:style style:name="X" style:family="table-cell" style:data-style-name="N"/>"#,
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="X" office:value-type="float" office:value="12345"/></table:table-row></table:table>"#,
    );
    let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings_in(Category::NumberFormats)
            .next()
            .is_some()
    );
}

#[test]
fn dotted_defined_names_report_the_biff_identifier_change() {
    let src = ods(
        r#"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="51"/></table:table-row></table:table><table:named-expressions><table:named-range table:name="Sale.Q1.Net" table:base-cell-address="$S.$A$1" table:cell-range-address="$S.$A$1"/></table:named-expressions>"#,
    );
    let report = convert(&src, FileFormat::Xls, &Options::new())
        .unwrap()
        .report;
    assert!(report.findings_in(Category::DefinedNames).next().is_some());
}

#[test]
fn automatic_conditional_destinations_are_not_assumed_to_be_named_styles() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<style:style style:name="X" style:family="table-cell"><style:map style:condition="cell-content()&gt;0" style:apply-style-name="Y"/></style:style><style:style style:name="Y" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>"#,
        r#"<table:calculation-settings table:case-sensitive="false"/><table:table table:name="S"><table:table-row><table:table-cell table:style-name="X" office:value-type="float" office:value="3"/></table:table-row></table:table>"#,
    );
    let report = convert(&input, FileFormat::Xlsx, &Options::new())
        .unwrap()
        .report;
    assert!(
        report
            .findings_in(Category::ConditionalFormatting)
            .next()
            .is_some()
    );
}

#[test]
fn a_column_fill_stops_after_declared_blank_cells() {
    let input = sample(
        Kind::Spreadsheet,
        r##"<style:style style:name="Blue" style:family="table-cell"><style:table-cell-properties fo:background-color="#0000ff"/></style:style>"##,
        r#"<table:table table:name="S"><table:table-column table:default-cell-style-name="Blue"/><table:table-row><table:table-cell/></table:table-row></table:table>"#,
    );
    let options = Options::new();
    let book = read(&input, &mut Recorder::new(&options)).unwrap();
    let sheet = &book.sheets[0];
    assert_eq!(sheet.columns[0].xf, None);
    assert_eq!(sheet.cells.len(), 1);
    assert_ne!(book.styles.cell_xfs[sheet.cells[0].xf as usize].fill, 0);
}

#[test]
fn a_full_height_column_default_requires_every_row_to_reach_the_band() {
    let styles = r#"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style>"#;
    for width in [1, 2] {
        let input = sample(
            Kind::Spreadsheet,
            styles,
            &format!(
                r#"<table:table table:name="S" table:protected="true"><table:table-column table:default-cell-style-name="Open" table:number-columns-repeated="2"/><table:table-row><table:table-cell table:number-columns-repeated="{width}"/></table:table-row><table:table-row table:number-rows-repeated="1048575"><table:table-cell table:number-columns-repeated="2"/></table:table-row></table:table>"#
            ),
        );
        let opts = Options::new();
        let mut rec = Recorder::new(&opts);
        let book = read(&input, &mut rec).unwrap();
        assert_eq!(book.sheets[0].columns[0].xf.is_some(), width == 2);
        assert_eq!(
            rec.finish(())
                .report
                .findings_in(Category::Protection)
                .any(|f| matches!(f.location, Location::Row { .. })),
            width == 1
        );
    }
}

#[test]
fn numeric_datevalue_and_omitted_if_branches_keep_their_result_kind() {
    let body = r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=DATEVALUE(&quot;01/01/00&quot;)" office:value-type="float" office:value="36526"/><table:table-cell table:formula="of:=IF(0;1)" office:value-type="float" office:value="0"/></table:table-row></table:table>"#;
    let (book, _) = workbook(body);
    assert_eq!(
        book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize].number_format,
        0
    );
    for target in [FileFormat::Xls, FileFormat::Xlsb] {
        let report = convert(&ods(body), target, &Options::new()).unwrap().report;
        assert!(
            report
                .findings_in(Category::NumberFormats)
                .any(|f| f.location
                    == Location::Cell {
                        sheet: 0,
                        row: 0,
                        column: 1
                    })
        );
    }
}

#[test]
fn computed_relative_name_dependencies_are_reported() {
    let (_, report) = workbook(
        r#"<table:table table:name="S"/><table:named-expressions><table:named-expression table:name="prior" table:base-cell-address="$S.$B$2" table:expression="of:=[.A1]"/></table:named-expressions>"#,
    );
    assert!(report.findings_in(Category::DefinedNames).next().is_some());
}

#[test]
fn deleted_references_and_translated_error_constants_require_findings() {
    for source in ["[#REF!]", "CEILING(-2.5;2;0)", "FLOOR(2.5;-2;1)"] {
        let (_, report) = workbook(&format!(
            r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:={source}" office:value-type="float" office:value="3"/></table:table-row></table:table>"#
        ));
        assert!(
            report.findings_in(Category::Formulas).next().is_some(),
            "{source}"
        );
    }
}

#[test]
fn last_formula_in_a_repeat_follows_the_same_reference_and_link_rules() {
    let (book, report) = workbook(
        r##"<table:table table:name="S"><table:table-row><table:table-cell table:number-columns-repeated="3" table:formula="of:=HYPERLINK(&quot;#'Q1 Plan'.A1&quot;;[.A2])" office:value-type="string" office:string-value="Open"/></table:table-row></table:table><table:table table:name="Q1 Plan"/>"##,
    );
    let text = book.sheets[0]
        .cells
        .iter()
        .map(|cell| litchi_sheet::formula::text::print(&cell.formula.as_ref().unwrap().expr))
        .collect::<Vec<_>>();
    assert_eq!(
        text,
        [
            r##"HYPERLINK("#'Q1 Plan'!A1",A2)"##,
            r##"HYPERLINK("#'Q1 Plan'!A1",B2)"##,
            r##"HYPERLINK("#'Q1 Plan'!A1",C2)"##
        ]
    );
    assert_eq!(report.findings_in(Category::Hyperlinks).count(), 0);
}

#[test]
fn mixed_visibility_outlines_do_not_emit_an_excel_hide_marker() {
    let body = r#"<table:table table:name="S"><table:table-row-group table:display="false"><table:table-row><table:table-cell office:value-type="float" office:value="11"/></table:table-row><table:table-row table:visibility="collapse"><table:table-cell office:value-type="float" office:value="1"/></table:table-row></table:table-row-group><table:table-row><table:table-cell office:value-type="float" office:value="9"/></table:table-row></table:table>"#;
    let (book, report) = workbook(body);
    let rows = &book.sheets[0].rows;
    assert!(!rows[&0].hidden);
    assert!(rows[&1].hidden);
    assert!(!rows.get(&2).is_some_and(|r| r.collapsed));
    assert!(report.findings_in(Category::Dimensions).next().is_some());
}

#[test]
fn unary_formula_arguments_do_not_retain_spare_expression_slots() {
    let (book, _) = workbook(
        r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=EXP(EXP([.A2]))+EXP([.B2])" office:value-type="float" office:value="4"/></table:table-row></table:table>"#,
    );
    let expr = &book.sheets[0].cells[0].formula.as_ref().unwrap().expr;
    let mut calls = 0;
    expr.walk(&mut |node| {
        if let Expr::Call(_, args) = node {
            assert_eq!(args.capacity(), 1);
            calls += 1;
        }
    });
    assert_eq!(calls, 3);
}

#[test]
fn indirect_keeps_literal_dialect_and_never_treats_a_sheet_name_as_a_link() {
    for address in ["Data.A1", "Data.A1:Data.A2", "Data", ".A1", "Data!A1"] {
        let body = format!(
            r#"<table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=INDIRECT(&quot;{address}&quot;)" office:value-type="float" office:value="125"/></table:table-row></table:table><table:table table:name="Data"><table:table-row><table:table-cell office:value-type="float" office:value="125"/></table:table-row></table:table>"#
        );
        let (book, report) = workbook(&body);
        let expr = &book.sheets[0].cells[0].formula.as_ref().unwrap().expr;
        assert_eq!(
            litchi_sheet::formula::text::print(expr),
            format!(r#"INDIRECT("{address}")"#)
        );
        assert!(
            report
                .findings_in(Category::Formulas)
                .any(|finding| finding.reason == Reason::ReferenceNotTranslatable)
        );
    }
}

#[test]
fn column_outlines_do_not_hide_implicitly_visible_members() {
    for visibility in [
        "",
        r#" table:visibility="visible""#,
        r#" table:visibility="collapse""#,
    ] {
        let body = format!(
            r#"<table:table table:name="S"><table:table-column/><table:table-column-group table:display="false"><table:table-column{visibility}/></table:table-column-group><table:table-column/><table:table-row><table:table-cell/><table:table-cell office:value-type="string"><text:p>BUDGET</text:p></table:table-cell></table:table-row></table:table>"#
        );
        let (book, report) = workbook(&body);
        let cols = &book.sheets[0].columns;
        let hidden = visibility.contains("collapse");
        assert_eq!(cols[1].outline, 1);
        assert_eq!(cols[1].hidden, hidden);
        assert_eq!(cols[2].collapsed, hidden);
        if !hidden {
            assert!(report.findings_in(Category::Dimensions).next().is_some());
        }
    }
}

#[test]
fn xlsb_retains_hidden_blank_rows_before_between_and_after_values() {
    let empty = r#"<table:table-row table:visibility="collapse" table:number-rows-repeated="10"><table:table-cell/></table:table-row>"#;
    let value = r#"<table:table-row><table:table-cell office:value-type="float" office:value="11"/></table:table-row>"#;
    let input = ods(&format!(
        r#"<table:table table:name="S">{empty}{value}{empty}{value}{empty}</table:table>"#
    ));
    let options = Options::new();
    let converted = convert(&input, FileFormat::Xlsb, &options).unwrap();
    let package = litchi_xlsb::Package::from_bytes(&converted.output).unwrap();
    let book =
        crate::sheet::xlsb::read::read(&package, FileFormat::Xlsx, &mut Recorder::new(&options))
            .unwrap()
            .workbook;
    for row in 0..32 {
        assert_eq!(
            book.sheets[0].rows.get(&row).is_some_and(|r| r.hidden),
            !matches!(row, 10 | 21),
            "{row}"
        );
    }
}

#[test]
fn biff_row_limit_includes_hidden_rows_without_payloads() {
    let input = ods(
        r#"<table:table table:name="S"><table:table-row table:number-rows-repeated="65536"><table:table-cell/></table:table-row><table:table-row table:visibility="collapse"><table:table-cell/></table:table-row></table:table>"#,
    );
    let opts = Options::new();
    let mut rec = Recorder::new(&opts);
    read_for_target(&input, FileFormat::Xls, None, &mut rec).unwrap();
    assert!(
        rec.finish(())
            .report
            .findings_in(Category::Dimensions)
            .any(|f| matches!(
                f.reason,
                Reason::ExceedsTargetLimit {
                    limit: TargetLimit::Rows,
                    value: 65537,
                    ..
                }
            ))
    );
}

#[test]
fn strict_export_requires_rendered_cell_and_column_combinations() {
    let body = r#"<table:table table:name="Data"><table:table-column/><table:table-row><table:table-cell office:value-type="float" office:value="42"/></table:table-row></table:table>"#;
    let strict = Options::new().on_loss(crate::OnLoss::Fail);
    for target in [FileFormat::Xlsx, FileFormat::Xls, FileFormat::Xlsb] {
        let bytes = ods(body);
        let ordinary = convert(&bytes, target, &Options::new()).unwrap();
        assert!(
            ordinary
                .report
                .findings_in(Category::Dimensions)
                .next()
                .is_some()
        );
        assert!(matches!(
            convert(&bytes, target, &strict),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn calc_number_tokens_preserve_default_fraction_exponent_and_text_display() {
    for (tag, tokens, expected) in [
        (
            "number-style",
            r#"<number:number number:decimal-places="2"/>"#,
            "#.00",
        ),
        (
            "number-style",
            r#"<number:scientific-number number:min-integer-digits="1" number:decimal-places="2" number:min-exponent-digits="2"/>"#,
            "0.00E+00",
        ),
        ("text-style", "<number:text/>", ";;"),
    ] {
        let styles = format!(
            r#"<number:{tag} style:name="N">{tokens}</number:{tag}><style:style style:name="X" style:family="table-cell" style:data-style-name="N"/>"#
        );
        let src = sample(
            Kind::Spreadsheet,
            &styles,
            r#"<table:table table:name="S"><table:table-row><table:table-cell table:style-name="X" office:value-type="float" office:value="0.1"/></table:table-row></table:table>"#,
        );
        let options = Options::new();
        let book = read(&src, &mut Recorder::new(&options)).unwrap();
        let id = book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize].number_format;
        assert_eq!(
            book.styles.number_format_code(id).as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn missing_currency_identity_does_not_invent_a_dollar_display() {
    let (book, report) = workbook(
        r#"<table:table table:name="S"><table:table-row><table:table-cell office:value-type="currency" office:value="125"/></table:table-row></table:table>"#,
    );
    let xf = book.styles.cell_xfs[book.sheets[0].cells[0].xf as usize].number_format;
    assert_eq!(xf, 0);
    assert!(
        report
            .findings_in(Category::NumberFormats)
            .any(|f| f.reason == Reason::UnreadableSource)
    );
}

#[test]
fn xlsx_literal_escapes_keep_their_text_and_unambiguous_sheet_identity() {
    for literal in ["_x0041_", "a_x0061_", "_x005F_x0041_", "_x000A_"] {
        let src = ods(&format!(
            r#"<table:table table:name="{literal}"><table:table-row><table:table-cell office:value-type="string"><text:p>{literal}</text:p></table:table-cell></table:table-row></table:table>"#
        ));
        let options = Options::new();
        let output = convert(&src, FileFormat::Xlsx, &options).unwrap().output;
        let package = litchi_xlsx::Package::from_bytes(&output).unwrap();
        let back = crate::sheet::xlsx::read::read(
            &package,
            FileFormat::Xlsx,
            &mut Recorder::new(&options),
        )
        .unwrap()
        .workbook;
        assert_eq!(back.sheets[0].name, "Sheet1");
        assert_eq!(back.strings[0].text, literal);
        let report = convert(&src, FileFormat::Xlsx, &options).unwrap().report;
        assert!(report.findings_in(Category::SheetViews).next().is_some());
    }
}

#[test]
fn repeated_blank_formats_account_for_the_binary_writer_grid() {
    let options = Options::new();
    for (count, expected) in [(50000, true), (400000, false)] {
        let input = sample(
            Kind::Spreadsheet,
            r##"<style:style style:name="Tint" style:family="table-cell"><style:table-cell-properties fo:background-color="#aa1133"/></style:style>"##,
            &format!(
                r#"<table:table table:name="Data"><table:table-column table:number-columns-repeated="10"/>
            <table:table-row table:number-rows-repeated="{count}"><table:table-cell table:style-name="Tint" table:number-columns-repeated="10"/></table:table-row></table:table>"#
            ),
        );
        let result = read_for_target(&input, FileFormat::Xlsb, None, &mut Recorder::new(&options));
        if expected {
            assert_eq!(result.unwrap().sheets[0].cells.len(), count * 10);
        } else {
            assert!(format!("{:?}", result.unwrap_err()).contains("ContentBytes"));
        }
    }
}

#[test]
fn strict_hidden_grids_reset_declared_bands_between_sheets() {
    let grid = r#"<table:table table:name="One"><table:table-column table:visibility="collapse"/><table:table-row table:visibility="collapse"><table:table-cell/></table:table-row></table:table>"#;
    let strict = Options::new().on_loss(crate::OnLoss::Fail);
    for target in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
        let second = grid.replace("One", "Two");
        inspect(&ods(&format!("{grid}{second}")), target, &strict).unwrap();
        let visible = second.replacen("collapse", "visible", 1);
        assert!(matches!(
            inspect(&ods(&format!("{grid}{visible}")), target, &strict),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn calc_fixed_print_layout_preserves_physical_dimensions() {
    use crate::shared::odf::package::{StylesXml, sample_with_styles};
    let styles = StylesXml {
        automatic_styles:r#"<style:page-layout style:name="Paper"><style:page-layout-properties fo:page-width="8.5in" fo:page-height="11in" fo:margin="2cm"/></style:page-layout>"#.into(),
        master_styles:r#"<style:master-page style:name="Default" style:page-layout-name="Paper"/>"#.into(),
        ..Default::default()
    };
    let table = r#"<table:table table:name="Sheet1" table:style-name="T"><table:table-column table:style-name="W"/><table:table-row><table:table-cell/></table:table-row></table:table>"#;
    let auto = r#"<style:style style:name="T" style:family="table" style:master-page-name="Default"/><style:style style:name="W" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>"#;
    let bytes = sample_with_styles(Kind::Spreadsheet, auto, table, &styles);
    let options = Options::new();
    let mut rec = Recorder::new(&options);
    let book = read(&bytes, &mut rec).unwrap();
    let sheet = &book.sheets[0];
    assert_eq!(sheet.page_setup.paper_size, Some(1));
    assert!((sheet.page_setup.margins.unwrap()[0] - 2.0 / 2.54).abs() < f64::EPSILON);
    assert_eq!(sheet.columns[0].width, Some(1440.0 / 111.0));
    assert!(
        !rec.finish(())
            .report
            .findings()
            .iter()
            .any(|f| matches!(f.reason, Reason::UnmappedOdf { .. }))
    );
}

#[test]
fn fixed_grid_diagnostics_check_styles_direct_references_and_covered_cells() {
    use crate::shared::odf::package::{StylesXml, sample_with_styles};
    let styles = StylesXml {
        font_faces:String::new(),
        automatic_styles:r#"<style:page-layout style:name="Paper"><style:page-layout-properties fo:page-width="8.5in" fo:page-height="11in" fo:margin="2cm"/></style:page-layout>"#.into(),
        master_styles:r#"<style:master-page style:name="Default" style:page-layout-name="Paper"/>"#.into(),
        styles:r##"<style:style style:name="Default" style:family="table-cell"><style:table-cell-properties style:vertical-align="bottom"/><style:paragraph-properties fo:text-align="start"/><style:text-properties fo:font-family="Arial" fo:font-size="10pt" fo:font-style="normal" fo:font-weight="normal" fo:color="#000000"/></style:style>"##.into(),
    };
    let auto = r##"<style:style style:name="T" style:family="table" style:master-page-name="Default"/>
        <style:style style:name="W" style:family="table-column"><style:table-column-properties style:column-width="3cm"/></style:style>
        <style:style style:name="H" style:family="table-row"><style:table-row-properties style:row-height="18pt"/></style:style>
        <style:style style:name="X" style:family="table-cell"><style:table-cell-properties style:vertical-align="bottom"/><style:paragraph-properties fo:text-align="end"/><style:text-properties fo:font-family="Liberation Sans" fo:font-size="10pt" fo:font-weight="bold" fo:color="#324655"/></style:style>"##;
    let table = r#"<table:table table:name="Budget" table:style-name="T">
        <table:table-column table:style-name="W" table:number-columns-repeated="4"/>
        <table:table-row table:style-name="H">
        <table:table-cell table:style-name="X" table:number-columns-spanned="2" office:value-type="string"><text:p>Total</text:p></table:table-cell><table:covered-table-cell/>
        <table:table-cell table:style-name="X" office:value-type="float" office:value="25"/>
        <table:table-cell table:style-name="X" office:value-type="float" office:value="50" table:formula="of:=[.C1]+[.C1]"/>
        </table:table-row></table:table>"#;
    let strict = Options::new().on_loss(crate::OnLoss::Fail);
    let mut missing = styles.clone();
    missing.styles.clear();
    let application_default = sample_with_styles(Kind::Spreadsheet, auto, table, &missing);
    assert!(
        matches!(convert(&application_default,FileFormat::Xlsx,&strict.clone().verify_output(false)),Err(Error::LossRefused{finding}) if matches!(finding.reason,Reason::IndependentSourceVerificationUnavailable{..}))
    );
    let mut extra = styles.clone();
    extra.automatic_styles.push_str(r#"<number:number-style style:name="Spare"><number:text>unused</number:text></number:number-style><style:style style:name="Extra" style:family="table-cell" style:data-style-name="Spare"/>"#);
    let repeated = table
        .replace(
            r#"table:style-name="H""#,
            r#"table:style-name="H" table:number-rows-repeated="1""#,
        )
        .replace(
            r#"table:style-name="X""#,
            r#"table:style-name="X" table:number-columns-repeated="1""#,
        );
    let shadow = format!(
        r##"{auto}<style:style style:name="Default" style:family="table-cell"><style:text-properties fo:font-size="23pt" fo:color="#aa3344"/></style:style>"##
    );
    let normalized = sample_with_styles(Kind::Spreadsheet, &shadow, &repeated, &extra);
    let original = sample_with_styles(Kind::Spreadsheet, auto, table, &styles);
    assert_eq!(
        convert(&normalized, FileFormat::Xlsx, &Options::new())
            .unwrap()
            .output,
        convert(&original, FileFormat::Xlsx, &Options::new())
            .unwrap()
            .output
    );
    for (a, b, ok) in [
        ("Budget", "Budget", true),
        (r#"office:value="50""#, r#"office:value="51""#, false),
        ("[.C1]+[.C1]", "INDIRECT(&quot;C1&quot;)", false),
        ("[.C1]+[.C1]", "[.B1]+[.C1]", false),
        (
            "covered-table-cell/",
            "covered-table-cell table:style-name=\"X\"/",
            false,
        ),
        ("table:style-name=\"W\"", "", false),
        (
            "table:style-name=\"H\"",
            "table:style-name=\"H\" table:visibility=\"filter\"",
            false,
        ),
    ] {
        let input = sample_with_styles(Kind::Spreadsheet, auto, &table.replace(a, b), &styles);
        let result = inspect(&input, FileFormat::Xlsx, &strict);
        if ok {
            result.unwrap();
        } else {
            assert!(
                matches!(result, Err(Error::LossRefused { .. })),
                "{b}: {:?}",
                result.err()
            );
        }
    }
}

#[test]
fn format_resets_omitted_by_the_binary_writer_do_not_reserve_a_second_cell() {
    let input = sample(
        Kind::Spreadsheet,
        r##"<style:style style:name="Tint" style:family="table-cell"><style:table-cell-properties fo:background-color="#aa1133"/></style:style><style:style style:name="Plain" style:family="table-cell"/>"##,
        r#"<table:table table:name="Data"><table:table-column table:number-columns-repeated="10"/>
        <table:table-row table:default-cell-style-name="Tint" table:number-rows-repeated="180000"><table:table-cell table:style-name="Plain" table:number-columns-repeated="10"/></table:table-row></table:table>"#,
    );
    let options = Options::new();
    let book =
        read_for_target(&input, FileFormat::Xlsb, None, &mut Recorder::new(&options)).unwrap();
    assert_eq!(book.sheets[0].cells.len(), 1_800_000);
    assert!(book.sheets[0].cells.iter().all(|c| c.xf == 0));
}

#[test]
fn scientific_values_keep_space_for_the_exponent_and_sign() {
    let input = sample(
        Kind::Spreadsheet,
        r#"<number:number-style style:name="N"><number:scientific-number number:decimal-places="2" number:min-exponent-digits="3"/></number:number-style>
        <style:style style:name="X" style:family="table-cell" style:data-style-name="N"/>
        <style:style style:name="W" style:family="table-column"><style:table-column-properties style:column-width="4cm"/></style:style>"#,
        r#"<table:table table:name="Data"><table:table-column table:number-columns-repeated="4"/><table:table-column table:style-name="W"/>
        <table:table-row><table:table-cell office:value-type="float" office:value="12" table:style-name="X"/>
        <table:table-cell office:value-type="float" office:value="12345" table:style-name="X"/>
        <table:table-cell office:value-type="float" office:value="0" table:style-name="X"/>
        <table:table-cell/><table:table-cell office:value-type="float" office:value="12" table:style-name="X"/></table:table-row></table:table>"#,
    );
    let opts = Options::new();
    for target in [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb] {
        let book = read_for_target(&input, target, None, &mut Recorder::new(&opts)).unwrap();
        let cols = &book.sheets[0].columns;
        assert_eq!((cols[0].first, cols[0].last), (0, 2));
        assert!(cols[0].width.unwrap() >= 12.0);
        assert_eq!(cols[1].width, None);
        assert_eq!(cols[2].width, Some(1_440_000.0 / (9525.0 * 7.0)));
    }
}

#[test]
fn binary_defaults_do_not_open_ambiguous_protected_cells() {
    use crate::shared::odf::package::{StylesXml, sample_with_styles};
    let styles=StylesXml{
        styles:r#"<style:default-style style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:default-style>"#.into(),
        ..Default::default()
    };
    let auto = r##"<style:style style:name="Open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none" fo:background-color="#00bb44"/></style:style>
        <style:style style:name="Lock" style:family="table-cell"><style:table-cell-properties style:cell-protect="protected"/></style:style>"##;
    let table = r#"<table:table table:name="Sheet" table:protected="true">
        <table:table-column table:default-cell-style-name="Open"/><table:table-column/>
        <table:table-row table:default-cell-style-name="Lock"><table:table-cell office:value-type="float" office:value="1"/></table:table-row>
        <table:table-row><table:table-cell table:style-name="Open" office:value-type="float" office:value="2"/>
        <table:table-cell office:value-type="float" office:value="3"/></table:table-row></table:table>"#;
    let bytes = sample_with_styles(Kind::Spreadsheet, auto, table, &styles);
    let result = convert(&bytes, FileFormat::Xlsb, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings_in(Category::Protection)
            .next()
            .is_some()
    );
    let pkg = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let book = pkg.workbook().unwrap();
    use litchi_core::sheet::Worksheet as _;
    let grid = book.grid(0).unwrap().unwrap();
    let locks = grid
        .worksheet()
        .cells()
        .map(|c| {
            book.style_details()
                .format(c.unwrap().style_id() as usize)
                .unwrap()
                .locked
        })
        .collect::<Vec<_>>();
    assert_eq!(locks, [true, false, true]);
}

#[test]
fn calc_color_and_alignment_inherit_independently_after_parent_styles() {
    use crate::shared::odf::package::{StylesXml, sample_with_styles};
    let common=StylesXml {
        styles:r##"<style:style style:name="Default" style:family="table-cell"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:color="#CC0080"/></style:style>
        <style:style style:name="Right" style:family="table-cell"><style:paragraph-properties fo:text-align="end"/></style:style>"##.into(),
        ..Default::default()
    };
    let styles = r##"<style:style style:name="Child" style:family="table-cell" style:parent-style-name="Right"><style:text-properties/></style:style>
        <style:style style:name="White" style:family="table-cell"><style:paragraph-properties/><style:text-properties fo:color="#FFFFFF"/></style:style>"##;
    let body = r#"<table:table table:name="Sheet"><table:table-row>
        <table:table-cell table:style-name="Child" office:value-type="float" office:value="1"/>
        <table:table-cell table:style-name="White" office:value-type="float" office:value="2"/>
        </table:table-row></table:table>"#;
    let bytes = sample_with_styles(Kind::Spreadsheet, styles, body, &common);
    let options = Options::new();
    let book = read(&bytes, &mut Recorder::new(&options)).unwrap();
    for (cell, (color, alignment)) in book.sheets[0]
        .cells
        .iter()
        .zip([("#CC0080", HAlign::Right), ("#FFFFFF", HAlign::Center)])
    {
        let xf = &book.styles.cell_xfs[cell.xf as usize];
        assert_eq!(xf.alignment.horizontal, alignment);
        assert_eq!(
            book.styles.fonts[xf.font as usize].color,
            Color::Rgb(litchi_core::RGBColor::from_hex(color).unwrap())
        );
    }
    assert_eq!(book.sheets[0].cells.len(), 2);
}
