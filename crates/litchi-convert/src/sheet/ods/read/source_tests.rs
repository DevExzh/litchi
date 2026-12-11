use super::*;
use crate::shared::odf::package::sample;
use crate::{Options, convert};
use litchi_sheet::formula::BinaryOp;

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
    assert!(limit(&hidden).contains("CachedRows"));
    let styled = (0..50)
        .map(|i| {
            format!(
                r#"<table:table table:name="S{i}"><table:table-row table:default-cell-style-name="Default" table:number-rows-repeated="1048576"><table:table-cell/></table:table-row></table:table>"#
            )
        })
        .collect::<String>();
    assert!(limit(&styled).contains("CachedRows"));
    let (book, _) = workbook(
        r#"<table:table table:name="S"><table:table-row table:visibility="collapse" table:number-rows-repeated="1000"><table:table-cell/></table:table-row></table:table>"#,
    );
    assert_eq!(book.sheets[0].rows.len(), 1000);
    assert!(book.sheets[0].rows.values().all(|r| r.hidden));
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
        "IF(SIGN(A1)*1<0,#NUM!,_xlfn.CEILING.MATH(A1,2))"
    );
    assert_eq!(
        formula("of:=CEILING([.A1];1;1)").unwrap(),
        "IF(SIGN(A1)*1<0,#NUM!,_xlfn.CEILING.MATH(A1,1,1))"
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
    assert_eq!(
        formula("of:=INDIRECT(\"Data.A1\")"),
        Err(Reason::ReferenceNotTranslatable)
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
        assert!(sheet.rows[&r].hidden);
    }
    assert!(sheet.rows[&3].collapsed);
    assert_eq!(sheet.columns[0].outline, 1);
    assert!(sheet.columns[0].hidden);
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
