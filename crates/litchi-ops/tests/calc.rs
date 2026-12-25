//! Formula evaluation through `File::evaluate` and `File::recalculate`,
//! against values the producing applications cached.
#![cfg(all(
    feature = "xlsx",
    feature = "xlsb",
    feature = "xls",
    feature = "docx",
    feature = "eval"
))]

use std::path::PathBuf;

use litchi_core::FileFormat;
use litchi_ops::calc::{ErrorValue, Options, Origin, Status, Value};
use litchi_ops::{Code, File, props};

fn corpus(relative: &str) -> File {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative);
    litchi_ops::open(&path).unwrap_or_else(|error| panic!("open {relative}: {error}"))
}

#[test]
fn computes_uncached_formulas_and_reads_literals() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb, FileFormat::Xls] {
        let file = litchi_ops::create(format)
            .expect("create")
            .set(
                "/sheet[1]/A1",
                props! { litchi_ops::Key::wire("value") => 20 },
            )
            .expect("value")
            .set(
                "/sheet[1]/A2",
                props! { litchi_ops::Key::wire("formula") => "SUM(A1,22)" },
            )
            .expect("formula")
            .set(
                "/sheet[1]/A3",
                props! { litchi_ops::Key::wire("formula") => "A2/0" },
            )
            .expect("division");
        // XLS and XLSB writers store a blank string cache with a new formula, so
        // ask for recalculation in every format.
        let recalculate = Options::new().recalculate(true);
        let evaluated = file
            .evaluate("/sheet[1]/A2", &recalculate)
            .unwrap_or_else(|error| panic!("{format:?}: {error}"));
        assert_eq!(evaluated.value(), &Value::Number(42.0), "{format:?}");
        assert_eq!(evaluated.origin(), Origin::Computed);
        let literal = file
            .evaluate("/sheet[1]/A1", &Options::new())
            .expect("literal");
        assert_eq!(
            (literal.value(), literal.origin()),
            (&Value::Number(20.0), Origin::Literal)
        );
        assert_eq!(
            file.evaluate("/sheet[1]/A3", &recalculate)
                .expect("error value")
                .value(),
            &Value::Error(ErrorValue::Div0)
        );
        // A blank cell is an empty literal.
        assert_eq!(
            file.evaluate("/sheet[1]/Z9", &Options::new())
                .expect("blank")
                .value(),
            &Value::Empty
        );
    }
}

#[test]
fn recalculation_matches_cached_results_in_each_format() {
    // The XLS workbook stores seven STRING records beside its formula caches;
    // all twelve results are now exposed by the native reader.
    for (relative, formulas, uncached) in [
        ("ooxml/xlsx/shared_formulas.xlsx", 40, 0),
        (
            "libreoffice-core/sc/qa/unit/data/xlsb/shared_formula.xlsb",
            30,
            0,
        ),
        ("ole/xls/ComplexFunctionTestCaseData.xls", 12, 0),
    ] {
        let file = corpus(relative);
        let before = file.to_bytes().expect("publish");
        let report = file.recalculate(&Options::new()).expect("recalculate");
        assert_eq!(report.formulas().len(), formulas, "{relative}");
        assert_eq!(report.uncached(), uncached, "{relative}: {report:?}");
        assert_eq!(
            report.matches(),
            formulas - uncached,
            "{relative}: {report:?}"
        );
        for formula in report.formulas() {
            assert!(!formula.text().is_empty());
            if formula.status() == Status::Match {
                assert_eq!(formula.cached(), formula.computed());
            }
        }
        if relative == "ole/xls/ComplexFunctionTestCaseData.xls" {
            let strings = report
                .formulas()
                .iter()
                .filter_map(|formula| {
                    if let Some(Value::Text(text)) = formula.cached() {
                        Some(text.as_str())
                    } else {
                        None
                    }
                })
                .collect::<Vec<_>>();
            assert_eq!(
                strings,
                ["3+4i", "3+4j", "i", "1", "2+3i", "-2-3i", "-0.5-3.2i"]
            );
        }
        // Evaluation is a read.
        assert_eq!(file.to_bytes().expect("publish"), before);
    }
}

#[test]
fn cached_values_are_preferred_unless_recalculation_is_asked_for() {
    let file = corpus("ooxml/xlsx/shared_formulas.xlsx");
    let report = file.recalculate(&Options::new()).expect("recalculate");
    let first = &report.formulas()[0];
    let path = format!(
        "/sheet[{}]/{}{}",
        first.sheet() + 1,
        column_label(first.column()),
        first.row() + 1
    );
    let cached = file
        .evaluate(path.as_str(), &Options::new())
        .expect("cached");
    assert_eq!(cached.origin(), Origin::Cached);
    assert_eq!(Some(cached.value()), first.cached());
    let computed = file
        .evaluate(path.as_str(), &Options::new().recalculate(true))
        .expect("computed");
    assert_eq!(computed.origin(), Origin::Computed);
    assert_eq!(Some(computed.value()), first.computed());
}

fn column_label(column: u32) -> String {
    let mut label = String::new();
    let mut column = column + 1;
    while column > 0 {
        label.insert(
            0,
            char::from(b'A' + u8::try_from((column - 1) % 26).unwrap()),
        );
        column = (column - 1) / 26;
    }
    label
}

#[test]
fn volatile_formulas_keep_their_cache() {
    let file = corpus("ole/xls/WithCustomViews.xls");
    let report = file.recalculate(&Options::new()).expect("recalculate");
    assert!(report.volatile() > 0);
    for formula in report.formulas() {
        if formula.status() == Status::Volatile {
            assert_eq!(formula.computed(), formula.cached());
        }
    }
    let uncached = litchi_ops::create(FileFormat::Xlsx)
        .expect("create")
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("formula") => "NOW()" },
        )
        .expect("formula");
    let error = uncached
        .evaluate("/Sheet1/A1", &Options::new())
        .expect_err("volatile without a cache");
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let report = uncached.recalculate(&Options::new()).expect("recalculate");
    assert_eq!(report.volatile(), 1);
}

#[test]
fn unsupported_syntax_is_reported_not_guessed() {
    let file = litchi_ops::create(FileFormat::Xlsx)
        .expect("create")
        .set(
            "/Sheet1/A1",
            props! { litchi_ops::Key::wire("value") => "a" },
        )
        .expect("value")
        .set(
            "/Sheet1/A2",
            props! { litchi_ops::Key::wire("formula") => "A1&\"b\"" },
        )
        .expect("formula");
    assert_eq!(
        file.evaluate("/Sheet1/A2", &Options::new())
            .expect_err("concatenation operator")
            .code(),
        Code::UnsupportedCapability
    );
    let report = file.recalculate(&Options::new()).expect("recalculate");
    assert_eq!(report.unsupported(), 1);
    assert_eq!(report.formulas()[0].computed(), None);
}

#[test]
fn chains_are_bounded_and_forward_chains_resolve_in_order() {
    // A1 = 1 and each later row adds one: a 399-formula forward chain.
    let file = litchi_ops::create(FileFormat::Xlsx)
        .expect("create")
        .edit(|edit| {
            edit.set("/Sheet1/A1", props! { litchi_ops::Key::wire("value") => 1 })?;
            for row in 2..=400 {
                edit.set(
                    format!("/Sheet1/A{row}").as_str(),
                    props! { litchi_ops::Key::wire("formula") => format!("A{}+1", row - 1) },
                )?;
            }
            Ok(())
        })
        .expect("chain")
        .into_file();
    let deep = file
        .evaluate("/Sheet1/A400", &Options::new())
        .expect("computed in sheet order");
    assert_eq!(deep.value(), &Value::Number(400.0));
    let report = file.recalculate(&Options::new()).expect("in order");
    assert_eq!(report.uncached(), 399);
    assert_eq!(
        report
            .formulas()
            .last()
            .and_then(|formula| formula.computed()),
        Some(&Value::Number(400.0))
    );

    // A backward chain (each row reads the next) cannot be ordered away.
    let backward = litchi_ops::create(FileFormat::Xlsx)
        .expect("create")
        .edit(|edit| {
            for row in 1..=12 {
                edit.set(
                    format!("/Sheet1/A{row}").as_str(),
                    props! { litchi_ops::Key::wire("formula") => format!("A{}+1", row + 1) },
                )?;
            }
            Ok(())
        })
        .expect("backward chain")
        .into_file();
    let bounded = Options::new().max_depth(8);
    assert_eq!(
        backward
            .evaluate("/Sheet1/A1", &bounded)
            .expect_err("twelve deep")
            .code(),
        Code::LimitExceeded
    );
    assert_eq!(
        backward
            .evaluate("/Sheet1/A6", &bounded)
            .expect("seven deep")
            .value(),
        &Value::Number(7.0)
    );
    assert_eq!(
        backward
            .recalculate(&bounded)
            .expect_err("the first row is twelve deep")
            .code(),
        Code::LimitExceeded
    );
}

#[test]
fn local_and_cross_sheet_ranges_keep_distinct_cached_values() {
    let file = corpus("microsoft-office/excel/excel-values-formulas-chart.xlsx")
        .set(
            "/Sheet2/D3",
            props! { litchi_ops::Key::wire("formula") =>
            "SUM(Sheet1!B2:B5,B2:B3,Sheet1!D6,ROW(),COLUMN())" },
        )
        .expect("add a total on the second worksheet");
    // Sheet1 has quantities 3, 5, 2 and 4. At B2 and B3 on Sheet2,
    // the local range has a label and a reference to the amount total.
    let total = file
        .evaluate("/Sheet2/D3", &Options::new().recalculate(true))
        .expect("evaluate both sheets");
    assert_eq!(
        total.value(),
        &Value::Number(14.0 + 49.75 + 49.75 + 3.0 + 4.0)
    );
}

#[test]
fn shared_unresolved_inputs_stay_within_the_workbook_read_budget() {
    let file = corpus("poi/test-data/spreadsheet/15228.xls");
    // Thousands of cells depend on the same unresolved names. Revisiting
    // their dependency chains for every total exhausts this read budget.
    let report = file
        .recalculate(&Options::new().max_cells(32_768))
        .expect("one calculation per distinct input");
    assert_eq!(report.formulas().len(), 11_240);
    let total = report
        .formulas()
        .iter()
        .find(|cell| {
            report.sheet_names()[cell.sheet()] == "RepLag" && (cell.row(), cell.column()) == (8, 3)
        })
        .expect("RepLag!D9");
    assert_eq!(total.cached(), Some(&Value::Number(99_219.0)));
    assert_eq!(total.computed(), None);
    assert_eq!(total.status(), Status::Unsupported);
}

#[test]
fn cell_bound_refuses_large_reads() {
    let file = corpus("ooxml/xlsx/shared_formulas.xlsx");
    assert_eq!(
        file.recalculate(&Options::new().max_cells(5))
            .expect_err("bounded")
            .code(),
        Code::LimitExceeded
    );
}

#[test]
fn targets_and_formats_are_checked() {
    let file = litchi_ops::create(FileFormat::Xlsx).expect("create");
    assert_eq!(
        file.evaluate("/Sheet1", &Options::new())
            .expect_err("a sheet")
            .code(),
        Code::InvalidArgument
    );
    let document = litchi_ops::create(FileFormat::Docx).expect("create DOCX");
    assert_eq!(
        document
            .recalculate(&Options::new())
            .expect_err("not a workbook")
            .code(),
        Code::UnsupportedCapability
    );
}

#[test]
fn chains_of_nested_calls_are_calculated_up_to_the_cell_limit() {
    // Each row reads the next one, so no order of the rows shortens the chain.
    let chain = |formula: &str, cells: u32| {
        litchi_ops::create(FileFormat::Xlsx)
            .expect("create")
            .edit(|edit| {
                edit.set("/Sheet1/B1", props! { litchi_ops::Key::wire("value") => 4 })?;
                for row in 1..=cells {
                    let next = if row == cells {
                        "B1".to_owned()
                    } else {
                        format!("A{}", row + 1)
                    };
                    edit.set(
                        format!("/Sheet1/A{row}").as_str(),
                        props! { litchi_ops::Key::wire("formula") => formula.replace('#', &next) },
                    )?;
                }
                Ok(())
            })
            .expect("chain")
            .into_file()
    };
    let nested = |levels| format!("{}#{}", "ROUND(".repeat(levels), ",2)".repeat(levels));
    for (formula, cells) in [
        ("IFERROR(ROUND(#*1,2),0)".to_owned(), 60),
        ("IF(TRUE,MAX(0,ROUND(ABS(MIN(#,9)),2)),0)".to_owned(), 60),
        (nested(20), 16),
        (nested(64), 2),
    ] {
        let file = chain(&formula, cells);
        let options = Options::new().recalculate(true);
        assert_eq!(
            file.evaluate("/Sheet1/A1", &options)
                .expect("chain")
                .value(),
            &Value::Number(4.0),
            "{formula}"
        );
        assert_eq!(
            file.recalculate(&options).expect("report").formulas().len(),
            cells as usize
        );
    }

    // The limit that stops a longer chain is the one the error names.
    let file = chain("IFERROR(ROUND(#*1,2),0)", 100);
    let error = file
        .evaluate("/Sheet1/A1", &Options::new())
        .expect_err("a hundred cells");
    assert_eq!(error.code(), Code::LimitExceeded);
    assert!(
        error.to_string().contains("calc::Options::max_depth"),
        "{error}"
    );
    let raised = Options::new().max_depth(101);
    assert_eq!(
        file.evaluate("/Sheet1/A1", &raised)
            .expect("raised")
            .value(),
        &Value::Number(4.0)
    );
}

#[test]
fn deep_chains_over_two_sheets_give_one_report_on_any_stack() {
    const CHAINS: usize = 12;
    const ROWS: u32 = 30;
    // Each cell reads the next row, and each chain of the first sheet goes on
    // in the second one, which follows it in the report.
    let formula = |next: &str| format!("IF(TRUE,MAX(0,ROUND(ABS(MIN({next}+1,99)),2)),0)");
    let file = litchi_ops::create(FileFormat::Xlsx)
        .expect("create")
        .edit(|edit| {
            edit.add(
                "/",
                litchi_ops::NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Next"),
            )?;
            for chain in 0..CHAINS {
                let column = char::from(b'A' + chain as u8);
                for row in 1..=ROWS {
                    let next = if row == ROWS {
                        format!("Next!{column}1")
                    } else {
                        format!("{column}{}", row + 1)
                    };
                    let below = format!("{column}{}", row + 1);
                    for (sheet, next) in [("Sheet1", next), ("Next", below)] {
                        edit.set(
                            format!("/{sheet}/{column}{row}").as_str(),
                            props! { litchi_ops::Key::wire("formula") => formula(&next) },
                        )?;
                    }
                }
            }
            Ok(())
        })
        .expect("chains")
        .into_file();
    let report = |stack: usize| {
        std::thread::scope(|scope| {
            std::thread::Builder::new()
                .stack_size(stack)
                .spawn_scoped(scope, || {
                    let report = file.recalculate(&Options::new()).expect("report");
                    report
                        .formulas()
                        .iter()
                        .map(|formula| {
                            let at = (formula.sheet(), formula.row(), formula.column());
                            (at, formula.computed().cloned(), formula.status())
                        })
                        .collect::<Vec<_>>()
                })
                .expect("thread")
                .join()
                .expect("recalculation")
        })
    };
    let small = report(1 << 20);
    assert_eq!(small, report(64 << 20));
    let mut expected = Vec::new();
    for sheet in 0..2 {
        for row in 0..ROWS {
            for column in 0..CHAINS as u32 {
                let left = ROWS - row + if sheet == 0 { ROWS } else { 0 };
                expected.push((
                    (sheet, row, column),
                    Some(Value::Number(f64::from(left))),
                    Status::Uncached,
                ));
            }
        }
    }
    assert_eq!(small, expected);

    // A chain past the limit is still an error of the chain limit itself.
    let error = file
        .recalculate(&Options::new().max_depth(40))
        .expect_err("sixty cells");
    assert_eq!(error.code(), Code::LimitExceeded);
}
