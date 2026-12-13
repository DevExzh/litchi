use super::*;
use crate::{Limits, OnLoss, Options};
use litchi_sheet::formula::{ErrorValue, Expr, MAX_COLUMN, MAX_ROW, text};

fn cell(row: u32, column: u32, xf: u32, value: Value) -> Cell {
    Cell {
        row,
        column,
        xf,
        value,
        formula: None,
    }
}

fn part(bytes: &[u8], name: &str) -> String {
    let package = litchi_odf_common::core::package::Package::new(bytes).unwrap();
    String::from_utf8(package.get_file(name).unwrap()).unwrap()
}

#[test]
fn sparse_rows_columns_and_vertical_merges_stay_compact() {
    let mut sheet = Sheet::new("Far & near");
    sheet.merges.push(Range::new(1, 2, 500_000, 3));
    sheet
        .cells
        .push(cell(1, 2, 0, Value::Number(1.234_567_890_123_456_7)));
    sheet
        .cells
        .push(cell(MAX_ROW, MAX_COLUMN, 0, Value::Bool(false)));
    let book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    let options = Options::new().on_loss(OnLoss::Fail);
    let bytes = write(&book, &Default::default(), &mut Recorder::new(&options)).unwrap();
    let xml = part(&bytes, "content.xml");
    assert!(xml.len() < 8_000);
    assert!(xml.contains(r#"t:number-rows-repeated="499999""#));
    assert!(xml.contains(r#"t:number-columns-repeated="16383""#));
    let reopened = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    let sheet = &reopened.sheets()[0];
    assert!(sheet.rows.len() < 10);
    assert_eq!(
        sheet
            .cell(MAX_ROW as usize, MAX_COLUMN as usize)
            .unwrap()
            .value,
        litchi_ods::CellValue::Boolean(false)
    );
}

#[test]
fn rich_text_styles_dates_names_and_views_round_trip() {
    let mut book = Workbook {
        date1904: true,
        active_sheet: 1,
        ..Default::default()
    };
    let font = Font {
        bold: true,
        italic: true,
        color: Color::Rgb(litchi_core::RGBColor::new(0x12, 0x34, 0x56)),
        ..Font::default()
    };
    book.styles.fonts.push(font);
    book.styles.fills.push(Fill {
        pattern: Pattern::Solid,
        foreground: Color::Rgb(litchi_core::RGBColor::new(0xee, 0xee, 0xee)),
        ..Fill::default()
    });
    book.styles.borders.push(Border {
        bottom: Line {
            style: LineStyle::Double,
            color: Color::Auto,
        },
        ..Default::default()
    });
    let xf = Xf {
        font: 1,
        fill: 2,
        border: 1,
        number_format: 14,
        alignment: Alignment {
            horizontal: HAlign::Center,
            wrap: true,
            ..Default::default()
        },
        ..Xf::default()
    };
    book.styles.cell_xfs.extend([
        xf.clone(),
        xf,
        Xf {
            number_format: 46,
            ..Xf::default()
        },
    ]);
    book.strings.push(RichText {
        text: " 🌴 A  &\t\nZ".into(),
        runs: vec![Run { start: 3, font: 1 }],
        phonetic: None,
    });
    let mut hidden = Sheet::new("O'Brien & Q");
    hidden.visibility = Visibility::Hidden;
    book.sheets.push(hidden);
    let mut sheet = Sheet::new("Main");
    sheet.view.pane = Some(Pane::Frozen {
        rows: 1,
        columns: 2,
        top_row: 4,
        left_column: 2,
    });
    sheet.columns.push(ColumnInfo {
        first: 1,
        last: 8,
        width: Some(16.),
        hidden: false,
        outline: 0,
        collapsed: false,
        xf: None,
    });
    sheet.rows.insert(
        0,
        RowInfo {
            height: Some(350),
            ..Default::default()
        },
    );
    sheet.cells.extend([
        cell(0, 0, 1, Value::Number(0.)),
        cell(0, 1, 2, Value::Number(1.5)),
        cell(0, 2, 3, Value::Number(1.25)),
        cell(0, 3, 0, Value::Text(0)),
        cell(0, 4, 0, Value::Error(ErrorValue::Div0)),
    ]);
    book.sheets.push(sheet);
    for (scope, name, formula) in [
        (NameScope::Workbook, "Rate", "2+3"),
        (NameScope::Sheet(1), "LocalName", "'O''Brien & Q'!$A$1"),
    ] {
        book.names.push(DefinedName {
            name: name.into(),
            scope,
            builtin: None,
            hidden: false,
            function: false,
            comment: None,
            formula: Some(text::parse(formula).unwrap()),
        });
    }
    let options = Options::new();
    let bytes = write(&book, &Default::default(), &mut Recorder::new(&options)).unwrap();
    let xml = part(&bytes, "content.xml");
    for expected in [
        "table:display=\"false\"",
        "style:row-height=\"17.5pt\"",
        "style:column-width=",
        "fo:font-weight=\"bold\"",
        "fo:font-style=\"italic\"",
        "fo:wrap-option=\"wrap\"",
        "fo:border-bottom=",
        "fo:background-color=",
        "fo:text-align=\"center\"",
        "<text:span ",
        "o:string-value=\"",
        "table:named-expression ",
        "table:named-range ",
        "1904-01-02T12:00:00",
        "PT30H0M0S",
    ] {
        assert!(xml.contains(expected), "{expected}");
    }
    assert!(part(&bytes, "styles.xml").contains("<number:time-style"));
    let settings = part(&bytes, "settings.xml");
    assert!(settings.contains(r#"config:name="ActiveTable" config:type="string">Main<"#));
    assert!(settings.contains(r#"config:name="HorizontalSplitPosition" config:type="int">2<"#));
    let ods = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    let row = &ods.sheets()[1].rows[0];
    assert_eq!(row.cells[0].style_name, row.cells[1].style_name);
    assert_eq!(
        row.cells[3].value,
        litchi_ods::CellValue::Text(book.strings[0].text.clone())
    );
}

#[test]
fn lossy_formulas_keep_their_cache_and_honor_refusal() {
    let mut s = Sheet::new("Data");
    let cached = |column, expr| Cell {
        formula: Some(Box::new(Formula {
            expr,
            kind: FormulaKind::Normal,
        })),
        ..cell(0, column, 0, Value::Number(42.))
    };
    s.cells.extend([
        cached(0, Expr::Structured("Data[Q]".into())),
        cached(1, Expr::Error(ErrorValue::Value)),
    ]);
    let book = Workbook {
        sheets: vec![s],
        ..Default::default()
    };
    let options = Options::new();
    let mut rec = Recorder::new(&options);
    let bytes = write(&book, &Default::default(), &mut rec).unwrap();
    let report = rec.finish(()).report;
    assert!(
        report
            .findings()
            .iter()
            .any(|f| f.reason == Reason::ReferenceNotTranslatable)
    );
    assert!(
        report
            .findings()
            .iter()
            .any(|f| f.reason == Reason::CachedValueOnly)
    );
    let ods = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    for c in &ods.sheets()[0].rows[0].cells {
        assert_eq!(c.value, litchi_ods::CellValue::Number(42.));
        assert!(c.formula.is_none());
    }
    let strict = Options::new().on_loss(OnLoss::Fail);
    assert!(
        matches!(write(&book,&Default::default(),&mut Recorder::new(&strict)),Err(Error::LossRefused{finding}) if finding.category==Category::Formulas)
    );
    let small = Options::new().limits(Limits::new().max_output_bytes(128));
    assert!(matches!(
        write(&book, &Default::default(), &mut Recorder::new(&small)),
        Err(Error::LimitExceeded { maximum: 128, .. })
    ));
}

#[test]
fn number_styles_and_the_excel_leap_day() {
    use super::numfmt::{Kind, data_style};
    for (code, kind, markup) in [
        ("0.00", Kind::Number, "number:decimal-places=\"2\""),
        ("#,##0", Kind::Number, "number:grouping=\"true\""),
        ("0.0%", Kind::Percentage, "percentage-style"),
        ("€#,##0.00", Kind::Currency("EUR"), "currency-symbol"),
        ("yyyy-mm-dd hh:mm:ss", Kind::Date, "<number:minutes"),
        ("mm:ss.000", Kind::Time, "number:decimal-places=\"3\""),
        ("[h]:mm:ss", Kind::Time, "truncate-on-overflow=\"false\""),
        ("@", Kind::Text, "text-content"),
        ("0.00E+00", Kind::Number, "scientific-number"),
        ("# ??/??", Kind::Number, "number:fraction"),
        ("0;[Red](0);0", Kind::Number, "style:map"),
    ] {
        let mut xml = String::new();
        assert!(data_style(code, "N", &mut xml) == (kind, false), "{code}");
        assert!(xml.contains(markup), "{code} produces {xml}");
    }
    assert_eq!(
        cells::iso_value(59., Kind::Date, false).as_deref(),
        Some("1900-02-28")
    );
    assert!(cells::iso_value(60., Kind::Date, false).is_none());
    assert_eq!(
        cells::iso_value(61., Kind::Date, false).as_deref(),
        Some("1900-03-01")
    );
}

#[test]
fn consecutive_styled_blank_rows_are_one_run() {
    let mut sheet = Sheet::new("Blanks");
    for row in 1..10_001 {
        sheet.cells.push(cell(row, 4, 0, Value::Blank));
    }
    let book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    let bytes = write(
        &book,
        &Default::default(),
        &mut Recorder::new(&Options::new()),
    )
    .unwrap();
    assert!(part(&bytes, "content.xml").contains(r#"t:number-rows-repeated="10000""#));
}

#[test]
fn an_untranslatable_formula_keeps_an_error_cache_as_an_error() {
    let mut sheet = Sheet::new("Data");
    sheet.cells.push(Cell {
        formula: Some(Box::new(Formula {
            expr: Expr::Structured("T[Q]".into()),
            kind: FormulaKind::Normal,
        })),
        ..cell(0, 0, 0, Value::Error(ErrorValue::NA))
    });
    let book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    let opts = Options::new();
    let mut rec = Recorder::new(&opts);
    let bytes = write(&book, &Default::default(), &mut rec).unwrap();
    assert!(
        rec.finish(())
            .report
            .findings()
            .iter()
            .any(|f| f.reason == Reason::ReferenceNotTranslatable)
    );
    let ods = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    let cell = ods.sheets()[0].cell(0, 0).unwrap();
    assert_eq!(cell.value, litchi_ods::CellValue::Text("#N/A".into()));
    assert_eq!(cell.formula.as_deref(), Some("of:=#N/A"));
}

#[test]
fn valid_defined_names_recalculate_and_unprintable_references_keep_the_cache() {
    use litchi_sheet::formula::{NameRef, SheetScope};
    let mut sheet = Sheet::new("Data");
    let mut book = Workbook::default();
    for (column, name) in [(0, "Tax.Rate"), (1, r"\Price")] {
        book.names.push(DefinedName {
            name: name.into(),
            scope: NameScope::Workbook,
            builtin: None,
            hidden: false,
            function: false,
            comment: None,
            formula: Some(Expr::Number(0.5)),
        });
        sheet.cells.push(Cell {
            formula: Some(Box::new(Formula {
                expr: Expr::Name(NameRef {
                    scope: SheetScope::Local,
                    name: name.into(),
                }),
                kind: FormulaKind::Normal,
            })),
            ..cell(0, column, 0, Value::Number(0.5))
        });
    }
    book.sheets.push(sheet);
    let options = Options::new();
    let mut rec = Recorder::new(&options);
    let bytes = write(&book, &Default::default(), &mut rec).unwrap();
    let sheet = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    let cells = &sheet.sheets()[0].rows[0].cells;
    assert_eq!(cells[0].formula.as_deref(), Some("of:=Tax.Rate"));
    assert_eq!(cells[1].formula, None);
    assert_eq!(cells[1].value, litchi_ods::CellValue::Number(0.5));
    let report = rec.finish(()).report;
    for (category, location) in [
        (
            Category::Formulas,
            Location::Cell {
                sheet: 0,
                row: 0,
                column: 1,
            },
        ),
        (Category::DefinedNames, Location::DefinedName { index: 1 }),
    ] {
        assert!(report.findings().iter().any(|f| f.category == category
            && f.location == location
            && f.reason == Reason::FormulaNotTranslatable));
    }
}

#[test]
fn case_comparisons_and_criteria_use_excel_calculation_settings() {
    for sheets in [
        vec![Sheet::new("One")],
        vec![Sheet::new("One"), Sheet::new("Two")],
    ] {
        let book = Workbook {
            sheets,
            ..Default::default()
        };
        let options = Options::new();
        let bytes = write(&book, &Default::default(), &mut Recorder::new(&options)).unwrap();
        let xml = part(&bytes, "content.xml");
        let (_, settings) = xml.split_once("<table:calculation-settings ").unwrap();
        let (settings, _) = settings.split_once('>').unwrap();
        for attribute in [
            r#"table:case-sensitive="false""#,
            r#"table:automatic-find-labels="false""#,
            r#"table:use-regular-expressions="false""#,
            r#"table:use-wildcards="true""#,
        ] {
            assert!(settings.contains(attribute), "{attribute}");
        }
    }
}

#[test]
fn scaled_general_engineering_and_year_formats_preserve_the_display() {
    use super::numfmt::{Kind, data_style};
    for (code, kind, attributes, absent) in [
        (
            r#"#,##0.0,,"M""#,
            Kind::Number,
            &[
                r#"number:display-factor="1000000""#,
                r#"number:grouping="true""#,
                r#"number:decimal-places="1""#,
            ][..],
            "decimal-places=\"3\"",
        ),
        (
            "0,",
            Kind::Number,
            &[r#"number:display-factor="1000""#][..],
            "number:grouping",
        ),
        (
            "gEnErAl;[Red]-General",
            Kind::Number,
            &[
                r#"<number:number number:min-integer-digits="1"/>"#,
                r##"fo:color="#ff0000""##,
            ][..],
            "decimal-places",
        ),
        (
            "##0.0E+0",
            Kind::Number,
            &[
                r#"number:exponent-interval="3""#,
                r#"number:min-exponent-digits="1""#,
            ][..],
            "number:display-factor",
        ),
        (
            "yyy",
            Kind::Date,
            &[r#"<number:year number:style="long"/>"#][..],
            "short",
        ),
        (
            "yy",
            Kind::Date,
            &[r#"<number:year number:style="short"/>"#][..],
            "long",
        ),
    ] {
        let mut xml = String::new();
        assert!(data_style(code, "N", &mut xml) == (kind, false), "{code}");
        for expected in attributes {
            assert!(xml.contains(expected), "{code}: {xml}");
        }
        assert!(!xml.contains(absent), "{code}: {xml}");
    }
}

#[test]
fn scientific_formats_keep_padding_separate_from_the_engineering_interval() {
    use super::numfmt::{Kind, data_style};
    for (code, digits, interval, approximate) in [
        ("##0.0E+0", 1, Some(3), false),
        ("#00.0E+0", 2, Some(3), false),
        ("0.0E+0", 1, None, false),
        ("00.0E+0", 2, None, true),
        ("00.0#E+00", 2, None, true),
        ("000.0E+0", 3, None, true),
    ] {
        let mut xml = String::new();
        assert!(
            data_style(code, "N", &mut xml) == (Kind::Number, approximate),
            "{code}"
        );
        assert!(
            xml.contains(&format!(r#"number:min-integer-digits="{digits}""#)),
            "{code}"
        );
        match interval {
            Some(n) => assert!(
                xml.contains(&format!(r#"number:exponent-interval="{n}""#)),
                "{code}"
            ),
            None => assert!(!xml.contains("number:exponent-interval"), "{code}"),
        }
    }

    let mut sheet = Sheet::new("Scientific");
    sheet.cells.push(cell(0, 0, 1, Value::Number(2_000_000.)));
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    book.styles.number_formats.push((164, "00.0E+0".into()));
    book.styles.cell_xfs.push(Xf {
        number_format: 164,
        ..Default::default()
    });
    let strict = Options::new().on_loss(OnLoss::Fail);
    assert!(matches!(
        write(&book, &Default::default(), &mut Recorder::new(&strict)),
        Err(Error::LossRefused { finding })
            if finding.category == Category::NumberFormats && finding.reason == Reason::Approximated
    ));
}

#[test]
fn excel_only_errors_keep_their_tokens_without_an_unrecognized_formula() {
    let mut sheet = Sheet::new("Errors");
    for error in [ErrorValue::Spill, ErrorValue::Calc, ErrorValue::GettingData] {
        for expr in [
            None,
            Some(Expr::Error(error)),
            Some(Expr::Array(vec![vec![
                litchi_sheet::formula::Constant::Error(error),
            ]])),
        ] {
            let mut c = cell(0, sheet.cells.len() as u32, 0, Value::Error(error));
            c.formula = expr.map(|expr| {
                Box::new(Formula {
                    expr,
                    kind: FormulaKind::Normal,
                })
            });
            sheet.cells.push(c);
        }
    }
    let book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    let options = Options::new();
    let mut rec = Recorder::new(&options);
    let bytes = write(&book, &Default::default(), &mut rec).unwrap();
    let report = rec.finish(()).report;
    let ods = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    for c in &book.sheets[0].cells {
        let Value::Error(e) = c.value else {
            unreachable!()
        };
        let at = Location::Cell {
            sheet: 0,
            row: 0,
            column: c.column,
        };
        let target = ods.sheets()[0].cell(0, c.column as usize).unwrap();
        assert_eq!(target.value, litchi_ods::CellValue::Text(e.text().into()));
        assert!(target.formula.is_none());
        assert!(report.findings().iter().any(|f| f.location == at
            && f.category == Category::Cells
            && f.reason == Reason::NotRepresentable));
        if c.formula.is_some() {
            assert!(report.findings().iter().any(|f| f.location == at
                && f.category == Category::Formulas
                && f.reason == Reason::FormulaNotTranslatable));
        }
    }
}

#[test]
fn pre_epoch_date_cells_retain_the_exact_serial_and_report_the_format_loss() {
    use super::numfmt::Kind;
    for (date1904, minimum, first_date) in [(false, 1., "1900-01-01"), (true, 0., "1904-01-01")] {
        let mut sheet = Sheet::new("Dates");
        let values = [minimum - 1., minimum - 0.25, minimum];
        for (col, n) in values.iter().enumerate() {
            sheet.cells.push(cell(0, col as u32, 1, Value::Number(*n)));
        }
        let mut book = Workbook {
            date1904,
            sheets: vec![sheet],
            ..Default::default()
        };
        book.styles.cell_xfs.push(Xf {
            number_format: 14,
            ..Xf::default()
        });
        let options = Options::new();
        let mut rec = Recorder::new(&options);
        let bytes = write(&book, &Default::default(), &mut rec).unwrap();
        let report = rec.finish(()).report;
        let ods = litchi_ods::Package::from_bytes(&bytes)
            .unwrap()
            .workbook()
            .unwrap();
        let (category, reason) = if date1904 {
            (Category::NumberFormats, Reason::NotRepresentable)
        } else {
            (Category::Calculation, Reason::Approximated)
        };
        for (col, value) in values[..2].iter().enumerate() {
            assert_eq!(
                ods.sheets()[0].cell(0, col).unwrap().value,
                litchi_ods::CellValue::Number(*value)
            );
            assert!(report.findings().iter().any(|f| f.category == category
                && f.reason == reason
                && f.location
                    == Location::Cell {
                        sheet: 0,
                        row: 0,
                        column: col as u32
                    }));
        }
        assert_eq!(
            ods.sheets()[0].cell(0, 2).unwrap().value,
            litchi_ods::CellValue::Date(first_date.into())
        );
        assert_eq!(
            cells::iso_value(0.5, Kind::Time, date1904).as_deref(),
            Some("PT12H0M0S")
        );
    }
}

#[test]
fn column_defaults_reduce_attribute_usage_and_report_the_caller_limit() {
    let mut sheet = Sheet::new("Grid");
    sheet.columns.push(ColumnInfo {
        first: 2,
        last: 3,
        width: None,
        hidden: false,
        outline: 0,
        collapsed: false,
        xf: Some(1),
    });
    for (row, styles) in [(0, [0, 1, 1, 0]), (1, [1, 0, 1, 1])] {
        for (col, xf) in styles.into_iter().enumerate() {
            sheet
                .cells
                .push(cell(row, col as u32, xf, Value::Number(col as f64)));
        }
    }
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    book.styles.cell_xfs.push(Xf {
        number_format: 2,
        ..Xf::default()
    });
    let opts = Options::new();
    let b = write(&book, &Default::default(), &mut Recorder::new(&opts)).unwrap();
    let xml = part(&b, "content.xml");
    assert!(xml.contains("table:default-cell-style-name="));
    let ods = litchi_ods::Package::from_bytes(&b)
        .unwrap()
        .workbook()
        .unwrap();
    let sheet = &ods.sheets()[0];
    for (row, col, needs_style) in [
        (0, 0, false),
        (0, 1, true),
        (0, 2, false),
        (0, 3, true),
        (1, 0, true),
        (1, 1, false),
        (1, 2, false),
    ] {
        assert_eq!(
            sheet.cell(row, col).unwrap().style_name.is_some(),
            needs_style,
            "{row}/{col}"
        );
    }
    // Admit the shell and the first row, then exceed the aggregate budget.
    let budget = xml.matches(r#"=""#).count() - 2;
    let opts = Options::new().limits(Limits::new().max_xml_attributes(budget));
    let err = write(&book, &Default::default(), &mut Recorder::new(&opts)).unwrap_err();
    assert!(
        matches!(err,Error::LimitExceeded{limit:crate::LimitKind::XmlAttributes,observed,maximum} if maximum==budget as u64 && observed>maximum),
        "{err:?}"
    );
}

#[test]
fn formatted_columns_cover_short_and_empty_rows_to_the_grid_edge() {
    let mut book = Workbook::default();
    book.styles.cell_xfs.extend([
        Xf {
            number_format: 9,
            ..Default::default()
        },
        Xf::default(),
    ]);
    for (name, xf, last) in [
        ("Empty", 1, None),
        ("Short rows", 1, Some(9)),
        ("Last row", 1, Some(MAX_ROW)),
        ("Plain", 2, None),
    ] {
        let mut sheet = Sheet::new(name);
        sheet.columns.push(ColumnInfo {
            first: 1,
            last: 2,
            width: None,
            hidden: false,
            outline: 0,
            collapsed: false,
            xf: Some(xf),
        });
        if let Some(row) = last {
            sheet.cells.push(cell(row, 0, 0, Value::Number(7.)));
        }
        book.sheets.push(sheet);
    }
    let options = Options::new().on_loss(OnLoss::Fail);
    let bytes = write(&book, &Default::default(), &mut Recorder::new(&options)).unwrap();
    let styles = styles::Styles::new(&book, &mut Recorder::new(&options)).unwrap();
    let plain = styles.cell(0).0;
    let default_columns = format!(
        r#"<table:table-column t:number-columns-repeated="16381" table:default-cell-style-name="{plain}"/>"#
    );
    assert_eq!(
        part(&bytes, "content.xml")
            .matches(&default_columns)
            .count(),
        3
    );
    let doc = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    for (sheet, last) in doc.sheets()[..3].iter().zip([None, Some(9), Some(MAX_ROW)]) {
        assert_eq!(
            sheet.rows.iter().map(|r| r.repeat()).sum::<usize>(),
            litchi_sheet::ROWS as usize
        );
        assert!(sheet.rows.len() <= 3);
        for row in [0, 8, 9, MAX_ROW] {
            let cell = sheet.cell(row as usize, 2).unwrap();
            assert_eq!(cell.value, litchi_ods::CellValue::Empty);
            assert!(cell.style_name.is_none());
        }
        let final_row = sheet.row(MAX_ROW as usize).unwrap();
        assert_eq!(
            final_row.logical_cell_count(),
            litchi_sheet::COLUMNS as usize
        );
        assert!(final_row.default_cell_style_name.is_none());
        if last != Some(MAX_ROW) {
            assert_eq!(final_row.cells.len(), 1);
            assert_eq!(
                final_row.repeat(),
                (litchi_sheet::ROWS - last.map_or(0, |i| i + 1)) as usize
            );
        }
    }
    assert_eq!(doc.sheets()[3].rows.len(), 1);
    assert_eq!(doc.sheets()[3].rows[0].repeat(), 1);
}

#[test]
fn mixed_row_and_column_defaults_keep_explicit_styles_on_stored_cells() {
    let mut sheet = Sheet::new("Formats");
    sheet.columns.push(ColumnInfo {
        first: 2,
        last: 2,
        width: None,
        hidden: false,
        outline: 0,
        collapsed: false,
        xf: Some(2),
    });
    for row in [37, 40] {
        sheet.rows.insert(
            row,
            RowInfo {
                xf: Some(1),
                ..Default::default()
            },
        );
    }
    sheet.cells.extend([
        cell(36, 0, 0, Value::Number(0.5)),
        cell(36, 2, 2, Value::Number(2.)),
        cell(37, 0, 1, Value::Number(0.25)),
        cell(37, 1, 1, Value::Number(0.5)),
        cell(37, 2, 2, Value::Number(2.)),
        cell(37, 4, 0, Value::Blank),
        cell(38, 0, 0, Value::Number(0.5)),
    ]);
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    book.styles.number_formats.push((164, "0.0%".into()));
    book.styles
        .cell_xfs
        .extend([164, 2].map(|number_format| Xf {
            number_format,
            ..Default::default()
        }));
    let options = Options::new();
    let styles = styles::Styles::new(&book, &mut Recorder::new(&options)).unwrap();
    let bytes = write(&book, &Default::default(), &mut Recorder::new(&options)).unwrap();
    let ods = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    let sheet = &ods.sheets()[0];
    assert_eq!(
        sheet.row(37).unwrap().default_cell_style_name.as_deref(),
        Some(styles.cell(1).0)
    );
    for cell in &book.sheets[0].cells {
        let actual = sheet.cell(cell.row as usize, cell.column as usize).unwrap();
        assert_eq!(
            actual.style_name.as_deref(),
            Some(styles.cell(cell.xf).0),
            "row {}, column {}",
            cell.row,
            cell.column
        );
    }
    let row_style = Some(styles.cell(1).0);
    assert_eq!(
        sheet.cell(36, 1).unwrap().style_name.as_deref(),
        Some(styles.cell(0).0)
    );
    assert!(sheet.cell(35, 2).unwrap().style_name.is_none());
    assert_eq!(sheet.cell(37, 3).unwrap().style_name.as_deref(), row_style);
    for (row, used) in [(37, 5), (40, 0)] {
        let run = sheet.cell(row, MAX_COLUMN as usize).unwrap();
        assert_eq!(run.style_name.as_deref(), row_style);
        assert_eq!(run.repeat(), litchi_sheet::COLUMNS as usize - used);
    }
}

#[test]
fn formatted_blank_runs_leave_room_for_source_cells_and_merges() {
    let mut sheet = Sheet::new("Formatted rows");
    for row in 0..300 {
        sheet.rows.insert(
            row,
            RowInfo {
                xf: Some(1),
                ..Default::default()
            },
        );
    }
    sheet.cells.push(cell(301, 0, 0, Value::Number(7.)));
    sheet.merges.push(Range::new(302, 0, 303, 3));
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    book.styles.cell_xfs.push(Xf {
        number_format: 2,
        ..Xf::default()
    });

    let options = Options::new();
    let mut recorder = Recorder::new(&options);
    let bytes = write(&book, &Default::default(), &mut recorder).unwrap();
    let report = recorder.finish(()).report;
    assert_eq!(
        report
            .findings()
            .iter()
            .filter(|f| f.category == Category::CellStyles
                && f.reason == Reason::Approximated
                && f.location == Location::Sheet { sheet: 0 })
            .count(),
        1
    );
    let ods = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    let tab = &ods.sheets()[0];
    let row = tab.row(299).unwrap();
    assert_eq!(row.cells.len(), 1);
    assert_eq!(row.cells[0].style_name, row.default_cell_style_name);
    let width = row.cells[0].repeat();
    assert!(width > 1 && width < litchi_sheet::COLUMNS as usize);
    assert_eq!(
        tab.cell(301, 0).unwrap().value,
        litchi_ods::CellValue::Number(7.)
    );

    // A cell beyond the per-row share must still survive at its original coordinate.
    book.sheets[0].cells[0].column = MAX_COLUMN;
    let strict = Options::new().on_loss(OnLoss::Fail);
    assert!(
        matches!(write(&book, &Default::default(), &mut Recorder::new(&strict)),
        Err(Error::LossRefused { finding }) if finding.category == Category::CellStyles)
    );
    let bytes = write(&book, &Default::default(), &mut Recorder::new(&options)).unwrap();
    let ods = litchi_ods::Package::from_bytes(&bytes)
        .unwrap()
        .workbook()
        .unwrap();
    let tab = &ods.sheets()[0];
    assert_eq!(tab.row(299).unwrap().cells[0].repeat(), 1);
    assert_eq!(
        tab.cell(301, MAX_COLUMN as usize).unwrap().value,
        litchi_ods::CellValue::Number(7.)
    );
}

#[test]
fn plain_row_defaults_only_report_truncated_column_overrides() {
    let mut sheet = Sheet::new("Plain rows");
    for row in 0..300 {
        sheet.rows.insert(
            row,
            RowInfo {
                xf: Some(row % 2),
                ..Default::default()
            },
        );
    }
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    book.styles.cell_xfs.extend([
        Xf::default(),
        Xf {
            number_format: 9,
            ..Default::default()
        },
    ]);
    let strict = Options::new().on_loss(OnLoss::Fail);
    let convert = |book: &Workbook| write(book, &Default::default(), &mut Recorder::new(&strict));
    convert(&book).unwrap();

    book.sheets[0].columns.push(ColumnInfo {
        first: 1,
        last: 1,
        width: None,
        hidden: false,
        outline: 0,
        collapsed: false,
        xf: Some(2),
    });
    convert(&book).unwrap();
    book.sheets[0].columns[0].first = MAX_COLUMN;
    book.sheets[0].columns[0].last = MAX_COLUMN;
    assert!(matches!(
        convert(&book),
        Err(Error::LossRefused { finding }) if finding.category == Category::CellStyles
            && finding.reason == Reason::Approximated && finding.location == Location::Sheet { sheet: 0 }
    ));
}

#[test]
fn ods_content_accepts_sixteen_mib_and_reports_one_byte_over() {
    const ROWS: u32 = 1024;
    let mut sheet = Sheet::new("Text");
    for row in 0..ROWS {
        sheet.cells.push(cell(row, 0, 0, Value::Text(0)));
    }
    sheet.cells.push(cell(ROWS, 0, 0, Value::Text(1)));
    let mut book = Workbook {
        sheets: vec![sheet],
        strings: vec![RichText::plain("x"), RichText::plain("y")],
        ..Default::default()
    };
    let options = Options::new();
    let convert = |book: &Workbook| write(book, &Default::default(), &mut Recorder::new(&options));
    let missing = MAX_CONTENT_BYTES - part(&convert(&book).unwrap(), "content.xml").len();
    book.strings[0]
        .text
        .push_str(&"x".repeat(missing / ROWS as usize));
    book.strings[1]
        .text
        .push_str(&"y".repeat(missing % ROWS as usize));
    assert_eq!(
        part(&convert(&book).unwrap(), "content.xml").len(),
        16 * 1024 * 1024
    );
    book.strings[1].text.push('!');
    assert!(matches!(
        convert(&book),
        Err(Error::LimitExceeded {
            limit: crate::LimitKind::EntryBytes,
            observed: 16_777_217,
            maximum: 16_777_216
        })
    ));
}

#[test]
fn smaller_entry_limits_apply_to_both_ods_content_writers() {
    let mut book = Workbook {
        strings: vec![RichText::plain("x".repeat(16_384))],
        ..Default::default()
    };
    let options = Options::new().reopen_limits(crate::ReopenLimits::new().max_entry_bytes(8_192));
    for name in ["Single", "Second"] {
        let mut sheet = Sheet::new(name);
        sheet.cells.push(cell(0, 0, 0, Value::Text(0)));
        book.sheets.push(sheet);
        assert!(matches!(
            write(&book, &Default::default(), &mut Recorder::new(&options)),
            Err(Error::LimitExceeded {limit: crate::LimitKind::EntryBytes, observed, maximum: 8_192})
                if observed > 16_384
        ));
    }
}

#[test]
fn workbook_structure_protection_round_trips_as_an_odf_document_flag() {
    let mut book = Workbook::default();
    book.sheets.push(Sheet::new("S"));
    book.protection.structure = true;
    let opts = Options::new().on_loss(OnLoss::Fail);
    assert!(
        matches!(write(&book,&Default::default(),&mut Recorder::new(&opts)),Err(Error::LossRefused{finding}) if finding.category==Category::Protection)
    );
    let ods = write(
        &book,
        &Default::default(),
        &mut Recorder::new(&Options::new()),
    )
    .unwrap();
    assert!(part(&ods, "content.xml").contains(r#"table:structure-protected="true""#));
    assert!(
        matches!(crate::convert(&ods, FileFormat::Xlsx, &opts),Err(Error::LossRefused{finding}) if matches!(finding.reason,Reason::IndependentSourceVerificationUnavailable{..}))
    );
    let converted = crate::convert(&ods, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings_in(Category::Protection)
            .next()
            .is_some()
    );
    let xlsx = converted.output;
    assert!(
        litchi_xlsx::Package::from_bytes(&xlsx)
            .unwrap()
            .workbook()
            .workbook_protection_metadata()
            .unwrap()
            .unwrap()
            .structure_locked()
    );
}

#[test]
fn error_cache_uses_standard_string_attributes_and_an_error_formula() {
    let mut sheet = Sheet::new("S");
    sheet
        .cells
        .push(cell(0, 0, 0, Value::Error(ErrorValue::Num)));
    let book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    let strict = Options::new().on_loss(OnLoss::Fail);
    let legacy = write(&book, &Default::default(), &mut Recorder::new(&strict)).unwrap();
    assert!(part(&legacy, "content.xml").contains(r#"calcext:value-type="error""#));
    let bytes = write(
        &book,
        &Default::default(),
        &mut Recorder::new(&Options::new()),
    )
    .unwrap();
    let xml = part(&bytes, "content.xml");
    assert!(!xml.contains("calcext:value-type"));
    assert!(xml.contains(r##"o:string-value="#NUM!""##));
}

#[test]
fn complete_number_masks_consume_the_entire_format_or_use_the_established_translation() {
    for code in [
        r#"00"-"00.00"-"00;yyyy0"#,
        "00\\\"00",
        "00-0\\\"000",
        "0.0\\\"00",
        "00\\\"00.0#",
        "0.##\\\"###",
        "##\\\"##0",
        "0.0\\\"00%",
        "00\\\"00%",
        "00\\\"00.0\\\"0",
        "0\\\"0\" \"\\\"0",
        "0.0\\\"0\\\"##",
        "##0.00\\\"##",
        "00\\\"0\\\"00",
        "00\\\"00\" kg\"",
        r#"00""""00"#,
        r#"00"☃"00"#,
        "00-00-00-00-00",
        "0.00E+000",
        "[$$-409]0.0E+00",
        "0@",
        "yyyy0",
        "0.0E+00%",
        "0?0",
        "000-###",
        r#"00"-"00,"#,
        r#"0% "x" 0%"#,
        r#"0.00" : "0.00"#,
        r#"00"unterminated"#,
        r#"00-000[Red]"#,
        r#"0.00"kg"\;"#,
        r#"0\"#,
    ] {
        let mut original = String::new();
        let mut actual = String::new();
        let (kind, loss) = numfmt::data_style(code, "N", &mut original);
        let (fallback, reported) = numfmt::export_style(code, "N", &mut actual, true);
        assert!(kind == fallback && loss == reported, "{code}");
        assert_eq!(actual, original, "{code}");
    }
}

#[test]
fn elapsed_seconds_and_currency_tokens_resolve_the_display_kind() {
    for (code, kind, fragment) in [
        (
            "[ss].00",
            numfmt::Kind::Time,
            r#"<number:seconds number:style="long" number:decimal-places="2"/>"#,
        ),
        (
            "$0.00E+00",
            numfmt::Kind::Number,
            "<number:text>$</number:text><number:scientific-number",
        ),
        (
            r#"00" "00%"#,
            numfmt::Kind::Percentage,
            r#"<number:embedded-text number:position="2">&#32;</number:embedded-text>"#,
        ),
        (
            "€0.0%",
            numfmt::Kind::Percentage,
            "<number:text>€</number:text>",
        ),
        (
            "[$$-409]0.0%",
            numfmt::Kind::Number,
            "<number:text>%</number:text>",
        ),
    ] {
        let mut xml = String::new();
        let (actual, loss) = numfmt::export_style(code, "N", &mut xml, true);
        assert!(
            !loss && actual == kind && xml.contains(fragment),
            "{code}: {xml}"
        );
        if kind == numfmt::Kind::Time {
            assert!(xml.contains(r#"number:truncate-on-overflow="false""#));
        }
    }
}

#[test]
fn workbook_names_can_follow_the_calling_sheet() {
    let mut book = Workbook {
        sheets: vec![Sheet::new("First"), Sheet::new("Second")],
        ..Default::default()
    };
    book.names.push(DefinedName {
        name: "here".into(),
        builtin: None,
        scope: NameScope::Workbook,
        hidden: false,
        function: false,
        comment: None,
        formula: Some(text::parse("$A$1").unwrap()),
    });
    let opts = Options::new();
    let bytes = write(&book, &Default::default(), &mut Recorder::new(&opts)).unwrap();
    assert!(part(&bytes, "content.xml").contains(r#"table:expression="of:=[.$A$1]""#));
    let strict = Options::new().on_loss(OnLoss::Fail);
    let legacy = write(&book, &Default::default(), &mut Recorder::new(&strict)).unwrap();
    assert!(part(&legacy, "content.xml").contains("table:cell-range-address="));
}

#[test]
fn repeating_column_formats_survive_style_cache_collisions() {
    let mut book = Workbook::default();
    book.styles.cell_xfs.resize(66, Xf::default());
    book.styles.cell_xfs[1].number_format = 14;
    book.styles.cell_xfs[65].number_format = 10;
    let mut sheet = Sheet::new("Formats");
    for row in 0..100 {
        for (column, xf) in [0, 1, 65, 1].into_iter().enumerate() {
            sheet.cells.push(cell(row, column as u32, xf, Value::Blank));
        }
    }
    book.sheets.push(sheet);
    let options = Options::new();
    let styles = styles::Styles::new(&book, &mut Recorder::new(&options)).unwrap();
    assert!(styles.cell(0).1 == numfmt::Kind::Number);
    assert!(styles.cell(1).1 == numfmt::Kind::Date);
    assert!(styles.cell(65).1 == numfmt::Kind::Percentage);
}

#[test]
fn identifiers_have_one_numeric_field_with_positioned_separators() {
    for (code, digits, places, positions) in [
        (r#"000"-"00.00"#, 5, 2, &[2][..]),
        (r#"00"-"00.00"-"00"#, 4, 4, &[-3, 2][..]),
        ("#00-00-0000", 8, 0, &[4, 6][..]),
        ("000-00-0000", 9, 0, &[4, 6][..]),
        (r#"00000"-"0000"#, 9, 0, &[4][..]),
        (r#"0000\-0000"#, 8, 0, &[4][..]),
        (r#""("000") "000"-"0000"#, 10, 0, &[4, 7][..]),
        (r#"00" / "0000"#, 6, 0, &[4][..]),
        (r#"0.00 "per "0"#, 1, 3, &[-3][..]),
    ] {
        let mut xml = String::new();
        let (kind, loss) = numfmt::export_style(code, "N", &mut xml, true);
        assert!(!loss && kind == numfmt::Kind::Number, "{code}: {xml}");
        assert_eq!(xml.matches("<number:number ").count(), 1);
        assert!(xml.contains(&format!(
            r#"number:min-integer-digits="{digits}" number:decimal-places="{places}""#
        )));
        assert_eq!(
            xml.matches("<number:embedded-text ").count(),
            positions.len()
        );
        for pos in positions {
            assert!(
                xml.contains(&format!(r#"number:position="{pos}""#)),
                "{code}: {xml}"
            );
        }
    }
    let mut xml = String::new();
    let (_, loss) = numfmt::export_style(r#""USD"0.00"USD""#, "N", &mut xml, true);
    assert!(!loss);
    assert_eq!(xml.matches(">USD</number:text>").count(), 2);
    xml.clear();
    numfmt::export_style(r#"00"&"00"#, "N", &mut xml, true);
    assert!(xml.contains(">&amp;</number:embedded-text>"));
}

#[test]
fn strict_number_styles_keep_separate_literal_and_field_tokens() {
    let mut xml = String::new();
    numfmt::export_style(r#"0.0 "kg""#, "N", &mut xml, false);
    assert!(xml.contains("</number:text><number:text>kg</number:text>"));
    xml.clear();
    numfmt::export_style("000-00-0000", "N", &mut xml, false);
    assert_eq!(xml.matches("<number:number ").count(), 3);
}

#[test]
fn an_interior_percent_keeps_the_original_mask_instead_of_freezing_a_label() {
    let mut sheet = Sheet::new("Values");
    for (i, v) in [0.125, 0.125, 0.46].into_iter().enumerate() {
        sheet.cells.push(cell(i as u32, 0, 1, Value::Number(v)));
    }
    let mut book = Workbook {
        sheets: vec![sheet],
        ..Default::default()
    };
    book.styles.cell_xfs.push(Xf {
        number_format: 164,
        ..Default::default()
    });
    book.styles
        .number_formats
        .push((164, r#"0% "of "0"#.into()));
    let opts = Options::new();
    let mut rec = Recorder::new(&opts);
    let output = write(&book, &Default::default(), &mut rec).unwrap();
    let styles = part(&output, "styles.xml");
    assert!(!styles.contains("style:condition="));
    assert!(styles.contains("<number:percentage-style"));
    assert_eq!(styles.matches("<number:number ").count(), 2);
    assert!(part(&output, "content.xml").contains(r#"o:value="0.125""#));
}
