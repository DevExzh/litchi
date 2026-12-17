//! Round trips (A -> B -> A keeps A's content), output validity, BIFF8
//! limit findings and the `OnLoss::Fail` policy of the sheet converters.

#![cfg(feature = "sheet")]

mod common;

use common::sheet::book;
use litchi_convert::{Category, Error, FileFormat, OnLoss, Options, Reason, TargetLimit, convert};
use litchi_sheet::view::{Pane, Split, State};

const FORMATS: [FileFormat; 3] = [FileFormat::Xls, FileFormat::Xlsx, FileFormat::Xlsb];

fn replace_xlsx_xml(input: &[u8], path: &str, from: &str, to: &str) -> Vec<u8> {
    let mut package = litchi_opc::OpcPackage::from_bytes(input, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new(path).unwrap();
    let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
    assert_eq!(xml.matches(from).count(), 1);
    let updated = xml.replace(from, to);
    package
        .replace_part_payloads(vec![(uri, updated.into_bytes())])
        .unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    bytes
}

#[test]
fn binary_returns_to_xml_keep_literal_cell_and_cached_formula_escapes() {
    use litchi_xlsx::{Cell, Value};

    let input = replace_xlsx_xml(
        include_bytes!("../../../test-data/ooxml/xlsx/InlineString.xlsx"),
        "/xl/worksheets/sheet1.xml",
        "</x:row>",
        concat!(
            r#"<x:c r="B1" t="inlineStr"><x:is><x:t>z_x005F_x0041_w</x:t></x:is></x:c>"#,
            r#"<x:c r="C1" t="inlineStr"><x:is><x:r><x:rPr><x:b/></x:rPr><x:t>_x005F_x000D_</x:t></x:r>"#,
            r#"<x:r><x:t>&amp;_x000D_😀</x:t></x:r></x:is></x:c>"#,
            r#"<x:c r="D1" t="str"><x:f>B1</x:f><x:v>z_x005F_x0041_w</x:v></x:c>"#,
            r#"<x:c r="E1" t="inlineStr"><x:is><x:t>_x005F_x0041_x000B_</x:t></x:is></x:c>"#,
            r#"<x:c r="F1" t="str"><x:f>"_x005F_"</x:f><x:v>_x005F_x005F_</x:v></x:c>"#,
            "</x:row>",
        ),
    );
    let check = |bytes: &[u8]| {
        let document = litchi_xlsx::Package::from_bytes(bytes).unwrap();
        let sheet = document.workbook().sheet(0usize).unwrap().unwrap();
        let mut strings = Vec::new();
        for address in ["B1", "C1", "D1", "E1", "F1"] {
            let value = match sheet.cell(address).unwrap().stored().unwrap() {
                Cell::Value(value) if matches!(address, "B1" | "C1" | "E1") => value,
                Cell::Formula(formula) if matches!(address, "D1" | "F1") => {
                    assert_eq!(
                        formula.text(),
                        if address == "D1" {
                            "B1"
                        } else {
                            r#""_x005F_""#
                        }
                    );
                    formula.cached().unwrap().value()
                },
                other => panic!("unexpected {address} cell: {other:?}"),
            };
            let Value::Text(text) = value else {
                panic!("expected text in {address}");
            };
            strings.push(text.as_str());
        }
        assert_eq!(
            strings,
            [
                "z_x0041_w",
                "_x000D_&\r😀",
                "z_x0041_w",
                "_x0041\u{b}",
                "_x005F_"
            ]
        );
    };
    check(&input);
    let strict = Options::new().on_loss(OnLoss::Fail);
    for target in [FileFormat::Xls, FileFormat::Xlsb] {
        let binary = convert(&input, target, &strict).unwrap();
        let xml = convert(&binary.output, FileFormat::Xlsx, &strict).unwrap();
        check(&xml.output);
    }
}

#[test]
fn unresolved_shared_formulas_report_the_follower_without_discarding_the_master() {
    use litchi_convert::Location;

    let source = include_bytes!("../../../test-data/ooxml/xlsx/FormatConditionTests.xlsx");
    // The shared groups start above the cells that actually carry expressions.
    // The reader can preserve those expressions, but cannot infer their followers.
    for target in [
        FileFormat::Xls,
        FileFormat::Xlsb,
        #[cfg(feature = "ods")]
        FileFormat::Ods,
    ] {
        let result = convert(source, target, &Options::new()).unwrap();
        let mut rows = result
            .report
            .findings()
            .iter()
            .filter_map(|item| match item.location {
                Location::Cell {
                    sheet: 1,
                    row,
                    column: 0,
                } if item.category == Category::Formulas
                    && item.reason == Reason::CachedValueOnly =>
                {
                    Some(row + 1)
                },
                _ => None,
            })
            .collect::<Vec<_>>();
        rows.sort_unstable();
        assert_eq!(rows, [25, 30, 31], "{target:?}");
    }
}

#[test]
fn shared_formula_loss_distinguishes_saved_results_and_refuses_strict_exports() {
    use litchi_convert::Location;

    let source = include_bytes!("../../../test-data/ooxml/xlsx/InlineString.xlsx");
    let strict = Options::new().on_loss(OnLoss::Fail);
    for (cache, expected) in [
        ("<x:v>0</x:v>", Reason::CachedValueOnly),
        ("", Reason::FormulaNotTranslatable),
    ] {
        let input = replace_xlsx_xml(
            source,
            "/xl/worksheets/sheet1.xml",
            "</x:row>",
            &format!(r#"<x:c r="B1"><x:f t="shared" si="7"/>{cache}</x:c></x:row>"#),
        );
        for target in [FileFormat::Xls, FileFormat::Xlsb] {
            let result = convert(&input, target, &Options::new()).unwrap();
            let findings = result.report.findings();
            assert_eq!(findings.len(), 1, "{findings:?}");
            assert_eq!(findings[0].category, Category::Formulas);
            assert_eq!(
                findings[0].location,
                Location::Cell {
                    sheet: 0,
                    row: 0,
                    column: 1
                }
            );
            assert_eq!(findings[0].reason, expected);
            assert!(matches!(
                convert(&input, target, &strict),
                Err(Error::LossRefused { finding }) if *finding == findings[0]
            ));
        }
    }
}

#[test]
fn shared_formula_loss_survives_a_full_sample_of_repaired_masters() {
    use std::fmt::Write;

    let source = include_bytes!("../../../test-data/ooxml/xlsx/InlineString.xlsx");
    let strict = Options::new().on_loss(OnLoss::Fail);
    let mut rows = String::new();
    for row in 2..=1025 {
        write!(rows, r#"<x:row r="{row}"><x:c r="A{row}"><x:f t="shared" si="{row}">1+1</x:f><x:v>2</x:v></x:c></x:row>"#).unwrap();
    }
    let with_rows = |rows: &str| {
        replace_xlsx_xml(
            source,
            "/xl/worksheets/sheet1.xml",
            "</x:sheetData>",
            &format!("{rows}</x:sheetData>"),
        )
    };
    // Each malformed master still carries its own complete expression.
    convert(&with_rows(&rows), FileFormat::Xls, &strict).unwrap();
    rows.push_str(
        r#"<x:row r="1026"><x:c r="A1026"><x:f t="shared" si="1"/><x:v>2</x:v></x:c></x:row>"#,
    );
    let input = with_rows(&rows);
    let source = litchi_xlsx::Package::from_bytes(&input).unwrap();
    let sheet = source.workbook().sheet(0usize).unwrap().unwrap();
    assert_eq!(sheet.tolerance_report().unwrap().unrecorded(), 1);
    assert_eq!(
        sheet
            .tolerance_report()
            .unwrap()
            .discarded_shared_formulas(),
        1
    );
    assert!(matches!(
        convert(&input, FileFormat::Xls, &strict),
        Err(Error::LossRefused { finding }) if finding.category == Category::Formulas
    ));
}

#[test]
fn implicit_inline_cells_keep_run_boundaries_in_strict_conversions() {
    let input = include_bytes!("../../../test-data/ooxml/xlsx/InlineString.xlsx");
    let strict = Options::new().on_loss(OnLoss::Fail);
    let formatted = replace_xlsx_xml(
        input,
        "/xl/worksheets/sheet1.xml",
        r#"<x:t xml:space="preserve">more text"#,
        r#"<x:rPr><x:b/></x:rPr><x:t xml:space="preserve">more text"#,
    );
    for (source, bold) in [(input.as_slice(), false), (formatted.as_slice(), true)] {
        let package = litchi_xlsx::Package::from_bytes(source).unwrap();
        let sheet = package.workbook().sheet(0usize).unwrap().unwrap();
        let rich = sheet.rich_text("A1").unwrap().unwrap();
        assert_eq!(rich.text(), "😜more text");
        assert_eq!(rich.runs().len(), 2);
        assert_eq!(rich.runs()[1].is_formatted(), bold);
        convert(source, FileFormat::Xls, &strict).unwrap();
        let converted = convert(source, FileFormat::Xlsb, &strict).unwrap();
        let package = litchi_xlsb::Package::from_bytes(&converted.output).unwrap();
        let book = package.workbook().unwrap();
        let sheet = book.worksheet(0).unwrap();
        let cell = sheet.get_cell(0, 0).unwrap();
        let text = &book.shared_strings()[cell.shared_string_index().unwrap()];
        assert_eq!(text.text, rich.text());
        assert_eq!(text.runs.len(), 1);
        assert_eq!(text.runs[0].character_index, 2);
        let font = book
            .styles()
            .get_font(usize::from(text.runs[0].font_id))
            .unwrap();
        assert_eq!(font.bold, bold);
    }
}

#[test]
fn indexed_rich_strings_and_readings_allow_a_utf8_byte_order_mark() {
    let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let item = r#"<r><rPr><b/></rPr><t>南</t></r><r><t>北</t></r>"#;
    let reading = r#"<rPh sb="0" eb="2"><t>なんぼく</t></rPh><phoneticPr fontId="0"/>"#;
    let shared = "/xl/sharedStrings.xml";
    let worksheet = "/xl/worksheets/sheet1.xml";
    let source = replace_xlsx_xml(input, shared, "<t>EXCEL_REVISIONS_014</t>", item);
    let source = replace_xlsx_xml(
        &source,
        shared,
        "<t>Value_014</t>",
        &format!("{item}{reading}"),
    );
    let source = replace_xlsx_xml(
        &source,
        worksheet,
        r#"<c r="B1" t="s"><v>1</v></c>"#,
        &format!(r#"<c t="inlineStr"><is>{item}</is></c>"#),
    );
    let source = replace_xlsx_xml(&source, shared, "<?xml", "\u{feff}<?xml");
    let source = replace_xlsx_xml(&source, worksheet, "<?xml", "\u{feff}<?xml");
    let package = litchi_xlsx::Package::from_bytes(&source).unwrap();
    let sheet = package.workbook().sheet(0usize).unwrap().unwrap();
    for cell in ["B1", "A1", "A1", "B1"] {
        let rich = sheet.rich_text(cell).unwrap().unwrap();
        assert_eq!(rich.text(), "南北");
        assert!(rich.runs()[0].font().unwrap().bold);
    }
    let readings = sheet.readings().unwrap();
    let annotated = readings
        .get(litchi_xlsx::Address::from_a1("A2").unwrap())
        .unwrap()
        .unwrap();
    assert_eq!(annotated.guide.text, "なんぼく");
    assert_eq!(annotated.rich_text.unwrap().text(), "南北");
    let result = convert(
        &source,
        FileFormat::Xlsb,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let workbook = package.workbook().unwrap();
    let sheet = workbook.worksheet(0).unwrap();
    for (row, column) in [(0, 0), (0, 1), (1, 0)] {
        let cell = sheet.get_cell(row, column).unwrap();
        let rich = &workbook.shared_strings()[cell.shared_string_index().unwrap()];
        assert_eq!(rich.text, "南北");
        assert_eq!(rich.runs.len(), 2);
        assert_eq!(rich.phonetic.is_some(), row == 1);
    }
}

#[test]
fn extension_runs_cannot_add_text_or_formatting_to_excel_cells() {
    let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let shared = "/xl/sharedStrings.xml";
    let sheet = "/xl/worksheets/sheet1.xml";
    let item = concat!(
        "<other:r><other:t>hidden</other:t></other:r>",
        "<r><rPr><b/><other:i/></rPr><t>Alpha</t><other:t>unrelated</other:t></r>",
        "<s:r><s:t>Omega</s:t></s:r>",
    );
    let bindings = r#"xmlns:other="urn:extension" xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main""#;
    let source = replace_xlsx_xml(input, shared, "<sst ", &format!("<sst {bindings} "));
    let source = replace_xlsx_xml(&source, shared, "<t>EXCEL_REVISIONS_014</t>", item);
    let source = replace_xlsx_xml(
        &source,
        sheet,
        r#"<c r="B1" t="s"><v>1</v></c>"#,
        &format!(r#"<c r="B1" t="inlineStr" {bindings}><is>{item}</is></c>"#),
    );
    let package = litchi_xlsx::Package::from_bytes(&source).unwrap();
    let worksheet = package.workbook().sheet(0usize).unwrap().unwrap();
    let result = convert(
        &source,
        FileFormat::Xlsb,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let workbook = package.workbook().unwrap();
    let sheet = workbook.worksheet(0).unwrap();
    for (column, cell) in [(0, "A1"), (1, "B1")] {
        let value = sheet.get_cell(0, column).unwrap();
        let text = &workbook.shared_strings()[value.shared_string_index().unwrap()];
        assert_eq!(text.text, "AlphaOmega");
        assert_eq!(text.runs.len(), 2);
        assert_eq!(text.runs[1].character_index, 5);
        let font = workbook
            .styles()
            .get_font(usize::from(text.runs[0].font_id))
            .unwrap();
        assert!(font.bold && !font.italic);
        // A run rewrite would discard extension elements.
        assert!(worksheet.has_rich_text(cell).unwrap());
        assert!(worksheet.rich_text(cell).unwrap().is_none());
    }
}

#[test]
fn formatted_inline_cells_resolve_source_addresses_and_ignore_empty_run_offsets() {
    let input = include_bytes!("../../../test-data/ooxml/xlsx/InlineString.xlsx");
    let path = "/xl/worksheets/sheet1.xml";
    let source = replace_xlsx_xml(
        input,
        path,
        r#"<x:t xml:space="preserve">more text"#,
        r#"<x:rPr><x:i/></x:rPr><x:t xml:space="preserve">more text"#,
    );
    let empty = "<x:r><x:rPr><x:b/></x:rPr><x:t/></x:r>";
    let source = replace_xlsx_xml(
        &source,
        path,
        "<x:rPr><x:i/>",
        &format!("<x:t/></x:r>{empty}<x:r><x:rPr><x:i/>"),
    );
    let source = replace_xlsx_xml(&source, path, "</x:is>", &format!("{empty}</x:is>"));
    for reference in ["a1", "&#65;1", "A1"] {
        let source = replace_xlsx_xml(
            &source,
            path,
            r#"<x:c t="inlineStr">"#,
            &format!(r#"<x:c r="{reference}" t="inlineStr">"#),
        );
        let package = litchi_xlsx::Package::from_bytes(&source).unwrap();
        let sheet = package.workbook().sheet(0usize).unwrap().unwrap();
        assert_eq!(sheet.rich_text("A1").unwrap().is_some(), reference == "A1");
        let result = convert(
            &source,
            FileFormat::Xlsb,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
        let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
        let workbook = package.workbook().unwrap();
        let sheet = workbook.worksheet(0).unwrap();
        let value = sheet.get_cell(0, 0).unwrap();
        let text = &workbook.shared_strings()[value.shared_string_index().unwrap()];
        assert_eq!(text.text, "😜more text");
        assert_eq!(text.runs.len(), 1);
        assert_eq!(text.runs[0].character_index, 2);
        let font = workbook
            .styles()
            .get_font(usize::from(text.runs[0].font_id))
            .unwrap();
        assert!(font.italic && !font.bold);
    }
}

#[test]
fn excel_runs_follow_the_selected_compatibility_branch() {
    let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let shared = "/xl/sharedStrings.xml";
    let worksheet = "/xl/worksheets/sheet1.xml";
    let source = replace_xlsx_xml(
        input,
        shared,
        "<sst ",
        concat!(
            r#"<sst xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
            r#"xmlns:future="urn:future" mc:Ignorable="future" "#,
        ),
    );
    let source = replace_xlsx_xml(
        &source,
        worksheet,
        "<worksheet ",
        r#"<worksheet xmlns:future="urn:future" "#,
    );
    let first = "<r><rPr><b/></rPr><t>Alpha</t></r>";
    let second = "<r><rPr><i/></rPr><t>Omega</t></r>";
    let alternate = |content: &str| {
        format!(
            r#"<mc:AlternateContent><mc:Choice Requires="future">{}</mc:Choice><mc:Fallback>{content}</mc:Fallback></mc:AlternateContent>"#,
            content.replace("Omega", "inactive")
        )
    };
    for entire in [true, false] {
        let item = |name: &str| {
            if entire {
                alternate(&format!("<{name}>{first}{second}</{name}>"))
            } else {
                format!("<{name}>{first}{}</{name}>", alternate(second))
            }
        };
        let shared = replace_xlsx_xml(
            &source,
            shared,
            "<si><t>EXCEL_REVISIONS_014</t></si>",
            &item("si"),
        );
        let bytes = replace_xlsx_xml(
            &shared,
            worksheet,
            r#"<c r="B1" t="s"><v>1</v></c>"#,
            &format!(r#"<c r="B1" t="inlineStr">{}</c>"#, item("is")),
        );
        let package = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
        let sheet = package.workbook().sheet(0usize).unwrap().unwrap();
        for address in ["A1", "B1"] {
            assert!(sheet.has_rich_text(address).unwrap());
            let runs = sheet.display_runs(address).unwrap().unwrap();
            assert_eq!(runs.text(), "AlphaOmega");
            assert!(sheet.rich_text(address).unwrap().is_none());
        }
        let result = convert(
            &bytes,
            FileFormat::Xlsb,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
        let binary = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
        let book = binary.workbook().unwrap();
        let sheet = book.worksheet(0).unwrap();
        for col in 0..2 {
            let c = sheet.get_cell(0, col).unwrap();
            let rich = &book.shared_strings()[c.shared_string_index().unwrap()];
            assert_eq!(rich.text, "AlphaOmega");
            assert_eq!(rich.runs.len(), 2);
            let first = book
                .styles()
                .get_font(usize::from(rich.runs[0].font_id))
                .unwrap();
            let second = book
                .styles()
                .get_font(usize::from(rich.runs[1].font_id))
                .unwrap();
            assert!(first.bold && second.italic);
        }
    }
}

#[test]
fn shared_run_identity_keeps_equal_text_with_distinct_fonts_across_sheets() {
    let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let shared = "/xl/sharedStrings.xml";
    let input = replace_xlsx_xml(
        input,
        shared,
        "<t>EXCEL_REVISIONS_014</t>",
        "<r><rPr><b/></rPr><t>same</t></r>",
    );
    let input = replace_xlsx_xml(
        &input,
        shared,
        "<t>Fixture ID: excel-revisions-014</t>",
        "<r><rPr><i/></rPr><t>same</t></r>",
    );
    let input = replace_xlsx_xml(
        &input,
        "/xl/worksheets/sheet2.xml",
        r#"<c r="A1" t="s"><v>7</v></c><c r="B1" t="s"><v>8</v></c>"#,
        r#"<c r="A1" t="s"><v>1</v></c><c r="B1" t="s"><v>0</v></c>"#,
    );
    let package = litchi_xlsx::Package::from_bytes(&input).unwrap();
    let keys = |sheet: usize| {
        let sheet = package.workbook().sheet(sheet).unwrap().unwrap();
        let readings = sheet.readings().unwrap();
        [0, 1].map(|col| {
            readings
                .shared_key(litchi_xlsx::Address::at(0, col).unwrap())
                .unwrap()
        })
    };
    let [a, b] = keys(0);
    assert_ne!(a, b);
    assert_eq!(keys(1), [b, a]);

    let output = convert(
        &input,
        FileFormat::Xlsb,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    let binary = litchi_xlsb::Package::from_bytes(&output.output).unwrap();
    let book = binary.workbook().unwrap();
    for sheet in 0..2 {
        let page = book.worksheet(sheet).unwrap();
        for column in 0..2 {
            let cell = page.get_cell(0, column).unwrap();
            let item = &book.shared_strings()[cell.shared_string_index().unwrap()];
            assert_eq!(item.text, "same");
            assert_eq!(item.runs.len(), 1);
            let font = book
                .styles()
                .get_font(usize::from(item.runs[0].font_id))
                .unwrap();
            assert_eq!(font.bold, sheet == column as usize);
            assert_ne!(font.bold, font.italic);
        }
    }
}

#[test]
fn xlsb_import_keeps_the_formatting_in_native_shared_strings() {
    let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsb");
    for target in [FileFormat::Xlsx, FileFormat::Xls] {
        let converted = convert(input, target, &Options::new()).unwrap();
        let bytes = if target == FileFormat::Xls {
            convert(&converted.output, FileFormat::Xlsx, &Options::new())
                .unwrap()
                .output
        } else {
            converted.output
        };
        let package = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
        let sheet = package.workbook().sheet("Sheet1").unwrap().unwrap();
        let rich = sheet.rich_text("A2").unwrap().unwrap();
        assert_eq!(rich.text(), "RICH_TEXT_015 bold italic");
        let runs = rich.runs();
        assert_eq!(
            runs.iter().map(|run| run.text()).collect::<Vec<_>>(),
            ["RICH_TEXT_015 ", "bold", " ", "italic"]
        );
        for (run, expected) in runs[1..]
            .iter()
            .zip([(true, false), (false, false), (false, true)])
        {
            let font = run.font().unwrap();
            assert_eq!((font.bold, font.italic), expected);
            assert_eq!(font.name.as_deref(), Some("Aptos Narrow"));
            assert_eq!(font.size, Some(12.0));
            if target == FileFormat::Xlsx {
                assert_eq!(
                    font.scheme,
                    Some(litchi_xlsx::style::cell_format::Scheme::Minor)
                );
            }
        }
    }
}

#[test]
fn xlsb_export_preserves_native_font_changes_and_plain_prefixes() {
    for input in [
        include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsx").as_slice(),
        include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xls").as_slice(),
    ] {
        let converted = convert(input, FileFormat::Xlsb, &Options::new()).unwrap();
        let package = litchi_xlsb::Package::from_bytes(&converted.output).unwrap();
        let book = package.workbook().unwrap();
        let sheet = book.worksheet(0).unwrap();
        let cell = sheet.get_cell(1, 0).unwrap();
        let rich = &book.shared_strings()[cell.shared_string_index().unwrap()];
        assert_eq!(rich.text, "RICH_TEXT_015 bold italic");
        assert_eq!(
            rich.runs
                .iter()
                .map(|run| run.character_index)
                .collect::<Vec<_>>(),
            [14, 18, 19]
        );
        for (run, expected) in rich
            .runs
            .iter()
            .zip([(true, false), (false, false), (false, true)])
        {
            let font = book.styles().get_font(usize::from(run.font_id)).unwrap();
            assert_eq!((font.bold, font.italic), expected);
            assert_eq!((&*font.name, font.size), ("Aptos Narrow", 12.0));
        }
        assert_eq!(converted.report.converted(Category::CharacterFormatting), 1);
    }
}

#[test]
fn excel_theme_schemes_distinguish_matching_run_and_reading_fonts() {
    use litchi_xlsx::style::cell_format::Scheme;

    let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let input = replace_xlsx_xml(
        input,
        "/xl/sharedStrings.xml",
        "<t>EXCEL_REVISIONS_014</t>",
        concat!(
            r#"<r><rPr><rFont val="Calibri"/><scheme val="major"/></rPr><t>上</t></r>"#,
            r#"<r><rPr><rFont val="Calibri"/></rPr><t>中</t></r>"#,
            r#"<r><rPr><rFont val="Calibri"/><scheme val="minor"/></rPr><t>下</t></r>"#,
            r#"<r><t>。</t></r>"#,
            r#"<rPh sb="0" eb="1"><t>うえ</t></rPh><phoneticPr fontId="0"/>"#,
        ),
    );
    for (scheme, xml, code) in [
        (Scheme::None, "", 0),
        (Scheme::Major, r#"<scheme val="major"/>"#, 1),
        (Scheme::Minor, r#"<scheme val="minor"/>"#, 2),
    ] {
        let input = replace_xlsx_xml(&input, "/xl/styles.xml", r#"<scheme val="minor"/>"#, xml);
        let strict = Options::new().on_loss(OnLoss::Fail);
        let output = convert(&input, FileFormat::Xlsb, &strict).unwrap();
        let package = litchi_xlsb::Package::from_bytes(&output.output).unwrap();
        let book = package.workbook().unwrap();
        let sheet = book.worksheet(0).unwrap();
        let cell = sheet.get_cell(0, 0).unwrap();
        let rich = &book.shared_strings()[cell.shared_string_index().unwrap()];
        let theme = |id| book.style_details().font(usize::from(id)).unwrap().scheme;
        assert_eq!(
            rich.runs
                .iter()
                .map(|r| theme(r.font_id))
                .collect::<Vec<_>>(),
            [1, 0, 2, code]
        );
        assert_eq!(theme(rich.phonetic.as_ref().unwrap().font_id), code);

        let back = convert(&output.output, FileFormat::Xlsx, &strict).unwrap();
        let package = litchi_xlsx::Package::from_bytes(&back.output).unwrap();
        let sheet = package.workbook().sheet(0).unwrap().unwrap();
        let readings = sheet.readings().unwrap();
        let reading = readings
            .get(litchi_xlsx::Address::at(0, 0).unwrap())
            .unwrap()
            .unwrap();
        assert_eq!(
            reading.font.unwrap().scheme().unwrap_or(Scheme::None),
            scheme
        );
        let runs = reading.rich_text.unwrap().runs();
        assert_eq!(
            runs.iter()
                .map(|r| r.font().unwrap().scheme)
                .collect::<Vec<_>>(),
            [
                Some(Scheme::Major),
                None,
                Some(Scheme::Minor),
                (scheme != Scheme::None).then_some(scheme)
            ]
        );
    }
}

#[test]
fn xlsb_text_offsets_use_utf16_and_report_unrepresentable_fonts() {
    let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    for (properties, loss) in [
        ("<b/>", None),
        ("<b></b>", None),
        (
            r#"<vertAlign val="superscript"/><outline/><shadow val="0"/><charset val="128"/>"#,
            None,
        ),
        (r#"<vertAlign val="subscript"/><shadow/>"#, None),
        (r#"<u val="double"/>"#, Some(Reason::Approximated)),
        (
            r#"<rFont val="An exceptionally long typeface name"/>"#,
            Some(Reason::NotYetSupported),
        ),
    ] {
        let source = replace_xlsx_xml(
            input,
            "/xl/sharedStrings.xml",
            "<t>EXCEL_REVISIONS_014</t>",
            &format!("<r><t>🎼</t></r><r><rPr>{properties}</rPr><t>音</t></r>"),
        );
        let result = convert(&source, FileFormat::Xlsb, &Options::new()).unwrap();
        let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
        let workbook = package.workbook().unwrap();
        let sheet = workbook.worksheet(0).unwrap();
        let value = sheet.get_cell(0, 0).unwrap();
        let text = &workbook.shared_strings()[value.shared_string_index().unwrap()];
        assert_eq!(text.text, "🎼音");
        let strict = convert(
            &source,
            FileFormat::Xlsb,
            &Options::new().on_loss(OnLoss::Fail),
        );
        if let Some(loss) = loss {
            assert!(
                result.report.findings().iter().any(|item| {
                    item.category == Category::CharacterFormatting && item.reason == loss
                }),
                "{properties} {:?}",
                result.report.findings()
            );
            assert!(matches!(strict, Err(Error::LossRefused { finding })
                if finding.category == Category::CharacterFormatting && finding.reason == loss));
            if loss == Reason::NotYetSupported {
                assert!(text.runs.is_empty());
                continue;
            }
        } else {
            strict.unwrap();
        }
        assert_eq!(text.runs.len(), 1);
        assert_eq!(text.runs[0].character_index, 2);
        if properties.starts_with("<b") {
            assert!(
                workbook
                    .styles()
                    .get_font(usize::from(text.runs[0].font_id))
                    .unwrap()
                    .bold
            );
        }
        let details = workbook
            .style_details()
            .font(usize::from(text.runs[0].font_id))
            .unwrap();
        if properties.contains("superscript") {
            assert_eq!(
                (details.script, details.effects & 0x30, details.charset),
                (1, 0x10, 128)
            );
        } else if properties.contains("subscript") {
            assert_eq!((details.script, details.effects & 0x30), (2, 0x20));
        }
    }
}

#[test]
fn xlsb_pronunciation_guides_preserve_mappings_and_report_missing_ranges() {
    let input = include_bytes!("../../../test-data/ooxml/xlsb/51519.xlsb");
    for (target, lost) in [
        (FileFormat::Xlsx, 8),
        (FileFormat::Xls, 24),
        #[cfg(feature = "ods")]
        (FileFormat::Ods, 24),
    ] {
        let result = convert(input, target, &Options::new()).unwrap();
        if target == FileFormat::Xlsx {
            let package =
                litchi_opc::OpcPackage::from_bytes(&result.output, Default::default()).unwrap();
            let uri = litchi_opc::PackURI::new("/xl/sharedStrings.xml").unwrap();
            let text = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
            assert!(text.contains(concat!(
                r#"<rPh sb="0" eb="1"><t>トヨ</t></rPh>"#,
                r#"<rPh sb="1" eb="2"><t>タ</t></rPh>"#,
                r#"<phoneticPr fontId="1"/>"#,
            )));
            assert!(text.contains(r#"<rPh sb="4" eb="6"><t>ニホン</t></rPh>"#));
            assert_eq!(text.matches("<rPh ").count(), 28);
        }
        let losses: Vec<_> = result
            .report
            .findings()
            .iter()
            .filter(|item| item.category == Category::CharacterFormatting)
            .collect();
        assert_eq!(losses.len(), lost, "{target:?}");
        assert!(
            losses
                .iter()
                .all(|item| item.reason == Reason::NotYetSupported
                    && matches!(item.location, litchi_convert::Location::Cell { .. }))
        );
        let capped = Options::new().limits(litchi_convert::Limits::new().max_findings(0));
        let limited = convert(input, target, &capped).unwrap();
        assert_eq!(limited.output, result.output);
        assert!(limited.report.omitted_findings() >= lost as u64);
        assert!(matches!(
            convert(input, target, &capped.on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { finding })
                if finding.category == Category::CharacterFormatting
        ));
    }
}

#[test]
fn xlsx_unsupported_run_content_is_reported_before_plain_text_fallback() {
    let fixture = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let source = replace_xlsx_xml(
        fixture,
        "/xl/sharedStrings.xml",
        "<t>EXCEL_REVISIONS_014</t>",
        "<r><rPr><b>unexpected</b></rPr><t>keep this text</t></r>",
    );
    for target in [FileFormat::Xls, FileFormat::Xlsb] {
        assert!(matches!(
            convert(&source, target, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { finding })
                if finding.category == Category::CharacterFormatting && finding.reason == Reason::UnreadableSource
        ));
        let result = convert(&source, target, &Options::new()).unwrap();
        let reopened = convert(&result.output, FileFormat::Xlsx, &Options::new()).unwrap();
        let package =
            litchi_opc::OpcPackage::from_bytes(&reopened.output, Default::default()).unwrap();
        let uri = litchi_opc::PackURI::new("/xl/sharedStrings.xml").unwrap();
        let strings = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
        assert!(strings.contains("<t>keep this text</t>"));
    }
}

#[test]
fn xlsx_readings_round_trip_through_binary_shared_strings() {
    let source = include_bytes!("../../../test-data/ooxml/xlsb/51519.xlsb");
    let xml = convert(source, FileFormat::Xlsx, &Options::new()).unwrap();
    let binary = convert(
        &xml.output,
        FileFormat::Xlsb,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    let original = litchi_xlsb::Package::from_bytes(source).unwrap();
    let copy = litchi_xlsb::Package::from_bytes(&binary.output).unwrap();
    let before = original.workbook().unwrap();
    let after = copy.workbook().unwrap();
    let sheet = before.worksheet(0).unwrap();
    let target = after.worksheet(0).unwrap();
    let mut count = 0;
    for row in 0..18 {
        for col in 0..4 {
            let Some(i) = sheet
                .get_cell(row, col)
                .and_then(|c| c.shared_string_index())
            else {
                continue;
            };
            let source = &before.shared_strings()[i];
            let Some(guide) = source.phonetic.as_ref().filter(|p| !p.runs.is_empty()) else {
                continue;
            };
            let converted = target.get_cell(row, col).unwrap();
            let item = &after.shared_strings()[converted.shared_string_index().unwrap()];
            assert_eq!(item.text, source.text);
            let reading = item.phonetic.as_ref().unwrap();
            let mut expected = guide.clone();
            expected.font_id = reading.font_id;
            assert_eq!(reading, &expected);
            let index = usize::from(reading.font_id);
            let font = after.styles().get_font(index).unwrap();
            assert_eq!((&*font.name, font.size), ("Calibri", 6.0));
            assert_eq!(after.style_details().font(index).unwrap().charset, 128);
            count += 1;
        }
    }
    assert_eq!(count, 16);
    for dest in [
        FileFormat::Xls,
        #[cfg(feature = "ods")]
        FileFormat::Ods,
    ] {
        let report = convert(&xml.output, dest, &Options::new()).unwrap().report;
        assert_eq!(
            report
                .findings()
                .iter()
                .filter(|f| f.category == Category::CharacterFormatting)
                .count(),
            16
        );
    }
}

#[test]
fn inline_and_shared_guides_keep_base_formatting_and_cell_visibility() {
    let input = include_bytes!("../../../test-data/microsoft-office/excel/excel-revisions.xlsx");
    let item = concat!(
        r#"<r><t>🎼</t></r><r><rPr><b/></rPr><t>音</t></r>"#,
        r#"<rPh sb="2" eb="3"><t>お&#x3068;</t></rPh>"#,
        r#"<phoneticPr fontId="0" type="Hiragana" alignment="center"/>"#
    );
    let shared = replace_xlsx_xml(
        input,
        "/xl/sharedStrings.xml",
        "<t>EXCEL_REVISIONS_014</t>",
        item,
    );
    let source = replace_xlsx_xml(
        &shared,
        "/xl/worksheets/sheet1.xml",
        r#"<c r="B1" t="s"><v>1</v></c>"#,
        &format!(r#"<c r="B1" t="inlineStr" ph="1"><is>{item}</is></c>"#),
    );
    // Revisit the first shared string after the inline string. Each reuse
    // has its own visibility flag, including after the format is cached.
    let source = replace_xlsx_xml(
        &source,
        "/xl/worksheets/sheet1.xml",
        r#"<c r="A2" t="s"><v>2</v></c>"#,
        r#"<c r="A2" t="s" ph="1"><v>0</v></c>"#,
    );
    let source = replace_xlsx_xml(
        &source,
        "/xl/worksheets/sheet1.xml",
        r#"<c r="A3" t="s"><v>3</v></c>"#,
        r#"<c r="A3" t="s"><v>0</v></c>"#,
    );
    let xml = litchi_xlsx::Package::from_bytes(&source).unwrap();
    let cells = xml.workbook().sheet(0usize).unwrap().unwrap();
    let readings = cells.readings().unwrap();
    for column in 0..=1 {
        let entry = readings
            .get(litchi_xlsx::Address::at(0, column).unwrap())
            .unwrap()
            .unwrap();
        assert_eq!(entry.guide.text, "おと");
        assert_eq!(entry.guide.runs, [(2, 3, 0, 2)]);
        assert_eq!(entry.rich_text.unwrap().text(), "🎼音");
        assert!(entry.font.is_some());
        assert_eq!(entry.visible, column == 1);
    }
    let strict = Options::new().on_loss(OnLoss::Fail);
    let result = convert(&source, FileFormat::Xlsb, &strict).unwrap();
    let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let workbook = package.workbook().unwrap();
    let sheet = workbook.worksheet(0).unwrap();
    let a = sheet.get_cell(0, 0).unwrap();
    let b = sheet.get_cell(0, 1).unwrap();
    assert!(!a.show_phonetic() && b.show_phonetic());
    assert_eq!(a.shared_string_index(), b.shared_string_index());
    for (row, visible) in [(1, true), (2, false)] {
        let repeated = sheet.get_cell(row, 0).unwrap();
        assert_eq!(repeated.shared_string_index(), a.shared_string_index());
        assert_eq!(repeated.show_phonetic(), visible);
    }
    let text = &workbook.shared_strings()[a.shared_string_index().unwrap()];
    assert_eq!(text.text, "🎼音");
    assert_eq!(text.runs[0].character_index, 2);
    assert!(
        workbook
            .styles()
            .get_font(usize::from(text.runs[0].font_id))
            .unwrap()
            .bold
    );
    let guide = text.phonetic.as_ref().unwrap();
    assert_eq!(guide.text, "おと");
    assert_eq!(guide.runs[0].base_character_index, 2);
    assert_eq!(guide.runs[0].base_character_count, 1);
    assert_eq!(
        guide.phonetic_type,
        litchi_xlsb::package::PhoneticType::Hiragana
    );
    assert_eq!(
        guide.alignment,
        litchi_xlsb::package::PhoneticAlignment::Center
    );

    let broken = replace_xlsx_xml(&source, "/xl/sharedStrings.xml", r#"sb="2""#, r#"sb="1""#);
    assert!(matches!(convert(&broken, FileFormat::Xlsb, &strict),
        Err(Error::LossRefused { finding }) if finding.category == Category::CharacterFormatting && finding.reason == Reason::UnreadableSource));
    let kept = convert(&broken, FileFormat::Xlsb, &Options::new()).unwrap();
    let package = litchi_xlsb::Package::from_bytes(&kept.output).unwrap();
    let book = package.workbook().unwrap();
    let sheet = book.worksheet(0).unwrap();
    let shared = |col| {
        &book.shared_strings()[sheet
            .get_cell(0, col)
            .unwrap()
            .shared_string_index()
            .unwrap()]
    };
    assert_eq!(shared(0).text, "🎼音");
    assert_eq!(shared(0).runs, text.runs);
    assert!(shared(0).phonetic.is_none());
    assert_eq!(shared(1).phonetic.as_ref(), Some(guide));
}

#[test]
fn xlsb_guide_boundaries_cannot_split_a_surrogate_pair() {
    use litchi_opc::{OpcPackage, PackURI};
    use litchi_xlsb::raw::{Limits, Records, kind};
    let input = include_bytes!("../../../test-data/ooxml/xlsb/51519.xlsb");
    // The second shared item has two base characters and two readings
    // starting at UTF-16 offsets zero and two. Keep both string lengths.
    for (offset, invalid) in [(5, true), (15, true), (13, false)] {
        let mut package = OpcPackage::from_bytes(input, Default::default()).unwrap();
        let uri = PackURI::new("/xl/sharedStrings.bin").unwrap();
        let mut data = package.get_part(&uri).unwrap().blob().to_vec();
        let mut records = Records::new(&data, Limits::DEFAULT);
        let entry = records
            .by_ref()
            .map(Result::unwrap)
            .filter(|r| r.kind() == kind::SST_ITEM)
            .nth(1)
            .unwrap();
        let at = records.offset() - entry.payload().len() + offset;
        let units: Vec<_> = "🍁".encode_utf16().flat_map(u16::to_le_bytes).collect();
        data[at..at + 4].copy_from_slice(&units);
        package.replace_part_payloads(vec![(uri, data)]).unwrap();
        let mut source = Vec::new();
        package.write_to(&mut source).unwrap();
        let result = convert(&source, FileFormat::Xlsx, &Options::new()).unwrap();
        let found = result.report.findings().iter().any(|item| {
            item.category == Category::CharacterFormatting
                && item.reason == Reason::UnreadableSource
                && matches!(
                    item.location,
                    litchi_convert::Location::Cell {
                        row: 1,
                        column: 1,
                        ..
                    }
                )
        });
        assert_eq!(found, invalid);
        let output = OpcPackage::from_bytes(&result.output, Default::default()).unwrap();
        let part = output
            .get_part(&PackURI::new("/xl/sharedStrings.xml").unwrap())
            .unwrap();
        let xml = std::str::from_utf8(part.blob()).unwrap();
        assert!(!xml.contains('\u{fffd}'));
        assert_eq!(
            xml.contains(r#"<rPh sb="0" eb="1"><t>🍁</t></rPh>"#),
            !invalid
        );
    }
}

#[test]
fn legacy_excel_exports_report_cached_formulas_names_and_removed_chart_tabs() {
    use litchi_convert::Location;
    let files: [(&[u8], u32, u32, u32); 3] = [
        (
            include_bytes!("../../../test-data/govdocs1/xls/107188.xls"),
            4,
            9,
            0,
        ),
        (
            include_bytes!("../../../test-data/govdocs1/xls/600796.xls"),
            74,
            0,
            4,
        ),
        (
            include_bytes!("../../../test-data/govdocs1/xls/618148.xls"),
            5,
            0,
            0,
        ),
    ];
    for (source, formula_count, name_count, chart_count) in files {
        for target in [
            FileFormat::Xlsx,
            FileFormat::Xlsb,
            #[cfg(feature = "ods")]
            FileFormat::Ods,
        ] {
            let result = convert(source, target, &Options::new()).unwrap();
            let counted = |category, reason| {
                result
                    .report
                    .findings()
                    .iter()
                    .filter_map(|finding| {
                        if finding.category != category || finding.reason != reason {
                            return None;
                        }
                        let Location::BiffRecords {
                            offset,
                            record_type,
                            count,
                            ..
                        } = finding.location
                        else {
                            return None;
                        };
                        if category == Category::Charts {
                            assert_eq!(record_type, Some(0x0085));
                            assert!(matches!(offset, 2175 | 2200 | 2241 | 2266));
                        }
                        Some(count)
                    })
                    .sum::<u32>()
            };
            assert_eq!(
                counted(Category::Formulas, Reason::CachedValueOnly),
                formula_count
            );
            assert_eq!(
                counted(Category::DefinedNames, Reason::NotYetSupported),
                name_count
            );
            assert_eq!(
                counted(Category::Charts, Reason::NotYetSupported),
                chart_count
            );
            let capped = Options::new().limits(litchi_convert::Limits::new().max_findings(0));
            let limited = convert(source, target, &capped).unwrap();
            assert!(limited.report.findings().is_empty());
            assert!(limited.report.omitted_findings() > 0);
            assert!(limited.output == result.output);
            assert!(matches!(
                convert(source, target, &capped.on_loss(OnLoss::Fail)),
                Err(Error::LossRefused { finding }) if matches!(finding.location, Location::BiffRecords{..})
            ));
        }
    }
}

#[test]
fn legacy_formula_loss_outlives_the_readers_repair_sample() {
    let original = include_bytes!("../../../test-data/govdocs1/xls/618148.xls");
    // Insert short NUMBER records after the BIFF4 BOF. These fill the
    // bounded repair list before the sheet's formula records are tallied.
    let header = 4 + usize::from(u16::from_le_bytes([original[2], original[3]]));
    let mut input = original[..header].to_vec();
    for _ in 0..=litchi_xls::ToleranceReport::RECORD_LIMIT {
        input.extend_from_slice(&[0x03, 0x02, 0x00, 0x00]);
    }
    input.extend_from_slice(&original[header..]);
    let source = litchi_xls::Package::from_bytes(&input).unwrap();
    let report = source.workbook().tolerance_report().unwrap();
    assert!(report.unrecorded() > 0);
    assert_eq!(report.count(litchi_xls::biff4::Defect::FormulaText), 0);
    assert!(source.to_bytes().unwrap() == input);
    let strict = Options::new().on_loss(OnLoss::Fail);
    assert!(matches!(
        convert(&input, FileFormat::Xlsx, &strict),
        Err(Error::LossRefused { finding }) if finding.category == Category::Formulas
            && matches!(finding.location, litchi_convert::Location::BiffRecords { count: 5, .. })
    ));
}

#[test]
fn excel_calculation_modes_survive_every_workbook_pair() {
    use litchi_xls::CalculationMode as Binary;
    use litchi_xlsb::calc::Mode as Package;
    use litchi_xlsx::calculation_properties::Mode as Xml;

    let manual = include_bytes!("../../../test-data/ooxml/xlsx/DataValidationEvaluations.xlsx");
    for (setting, xml, binary, package) in [
        (
            r#" calcMode="manual""#,
            Xml::Manual,
            Binary::Manual,
            Package::Manual,
        ),
        (
            r#" calcMode="autoNoTable""#,
            Xml::AutomaticExceptTables,
            Binary::AutomaticExceptTables,
            Package::AutoNoTables,
        ),
        ("", Xml::Automatic, Binary::Automatic, Package::Auto),
    ] {
        let input = replace_xlsx_xml(manual, "/xl/workbook.xml", r#" calcMode="manual""#, setting);
        let check = |data: &[u8], format| match format {
            FileFormat::Xlsx => {
                let doc = litchi_xlsx::Package::from_bytes(data).unwrap();
                assert_eq!(
                    doc.workbook_ref()
                        .calculation_mode()
                        .unwrap()
                        .unwrap_or_default(),
                    xml
                );
            },
            FileFormat::Xls => {
                let doc = litchi_xls::Package::from_bytes(data).unwrap();
                let reader = doc.reader_ref().unwrap();
                assert!(!reader.sheets().is_empty());
                for index in 0..reader.sheets().len() {
                    assert_eq!(
                        reader.xls_worksheet(index).unwrap().calculation().mode(),
                        binary
                    );
                }
            },
            FileFormat::Xlsb => {
                let doc = litchi_xlsb::Package::from_bytes(data).unwrap();
                assert_eq!(doc.workbook().unwrap().calc().mode(), package);
            },
            _ => unreachable!(),
        };
        check(&input, FileFormat::Xlsx);
        for via in [FileFormat::Xls, FileFormat::Xlsb] {
            let converted = convert(&input, via, &Options::new()).unwrap();
            check(&converted.output, via);
            for target in FORMATS.into_iter().filter(|&fmt| fmt != via) {
                let again = convert(&converted.output, target, &Options::new()).unwrap();
                check(&again.output, target);
            }
        }
    }
}

#[test]
fn conflicting_xls_calculation_modes_report_the_sheet_that_loses_its_setting() {
    use std::io::Cursor;
    let input =
        include_bytes!("../../../test-data/poi/test-data/spreadsheet/TwoSheetsOneHidden.xls");
    let mut ole = litchi_cfb::OleFile::open(Cursor::new(input), Default::default()).unwrap();
    let mut stream = ole.open_stream(&["Workbook"]).unwrap();
    let mut rest = stream.as_mut_slice();
    let mut modes = 0;
    while rest.len() >= 4 {
        let kind = u16::from_le_bytes(rest[..2].try_into().unwrap());
        let length = usize::from(u16::from_le_bytes(rest[2..4].try_into().unwrap()));
        if kind == 0x000D {
            assert_eq!(length, 2);
            if modes == 0 {
                rest[4..6].copy_from_slice(&0_u16.to_le_bytes());
            }
            modes += 1;
        }
        rest = &mut rest[4 + length..];
    }
    assert_eq!(modes, 2);
    let mut out = litchi_cfb::writer::OleWriter::new();
    out.create_stream_owned(&["Workbook"], stream).unwrap();
    let mut bytes = Cursor::new(Vec::new());
    out.write_to(&mut bytes).unwrap();
    for target in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let converted = convert(bytes.get_ref(), target, &Options::new()).unwrap();
        assert!(
            converted
                .report
                .findings()
                .iter()
                .any(|f| f.category == Category::Calculation
                    && f.reason == Reason::NotRepresentable
                    && f.location == litchi_convert::Location::Sheet { sheet: 1 })
        );
        if target == FileFormat::Xlsx {
            let doc = litchi_xlsx::Package::from_bytes(&converted.output).unwrap();
            assert_eq!(
                doc.workbook_ref().calculation_mode().unwrap(),
                Some(litchi_xlsx::calculation_properties::Mode::Manual)
            );
        } else {
            let doc = litchi_xlsb::Package::from_bytes(&converted.output).unwrap();
            assert_eq!(
                doc.workbook().unwrap().calc().mode(),
                litchi_xlsb::calc::Mode::Manual
            );
        }
        assert!(matches!(
            convert(
                bytes.get_ref(),
                target,
                &Options::new().on_loss(OnLoss::Fail)
            ),
            Err(Error::LossRefused { finding }) if finding.category == Category::Calculation
                && finding.reason == Reason::NotRepresentable
        ));
    }
}

#[test]
fn unreadable_and_unexported_calculation_modes_are_reported() {
    let manual = include_bytes!("../../../test-data/ooxml/xlsx/DataValidationEvaluations.xlsx");
    let invalid = replace_xlsx_xml(
        manual,
        "/xl/workbook.xml",
        r#" calcMode="manual""#,
        r#" calcMode="undefined""#,
    );
    for target in [FileFormat::Xls, FileFormat::Xlsb] {
        let result = convert(&invalid, target, &Options::new()).unwrap();
        assert!(
            result.report.findings().iter().any(
                |f| f.category == Category::Calculation && f.reason == Reason::UnreadableSource
            )
        );
    }
    #[cfg(feature = "ods")]
    {
        let result = convert(manual, FileFormat::Ods, &Options::new()).unwrap();
        assert!(result.report.findings().iter().any(|f|
            f.category == Category::Calculation && f.reason == Reason::NotYetSupported));
    }
}

#[test]
fn xlsx_to_xls_and_xlsb_read_libreoffice_signed_first_pages() {
    let original = include_bytes!(
        "../../../test-data/poi/test-data/spreadsheet/LIBRE_OFFICE-128382-0-small-media.xlsx"
    );
    let mut canonical = original.to_vec();
    for path in ["/xl/worksheets/sheet1.xml", "/xl/worksheets/sheet2.xml"] {
        canonical = replace_xlsx_xml(
            &canonical,
            path,
            r#"firstPageNumber="-1""#,
            r#"firstPageNumber="4294967295""#,
        );
    }
    for target in [FileFormat::Xls, FileFormat::Xlsb] {
        let converted = convert(original, target, &Options::new()).unwrap();
        let expected = convert(&canonical, target, &Options::new()).unwrap();
        assert_eq!(converted.report.findings(), expected.report.findings());
        assert!(converted.output == expected.output);
        assert_eq!(book(&converted.output, target).sheets.len(), 2);
    }
}

#[test]
fn xlsx_to_xls_preserves_array_results_and_expressions() {
    // Numbers exports even a scalar IF as a one-cell array.
    let original = include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsx"
    );
    for expr in [
        "IF(B2&gt;0,B2*C2,0)",
        "IF(B2&gt;0,B2*C2,0)+0",
        "INDEX(B2:B3,1)*C2",
        "CHOOSE(2,B2,C2)*B2",
        "B2:OFFSET(B2,0,0)*C2",
    ] {
        let input = replace_xlsx_xml(
            original,
            "/xl/worksheets/sheet1.xml",
            "<f>B2*C2</f>",
            &format!(r#"<f t="array" ref="D2">{expr}</f>"#),
        );
        let converted = convert(&input, FileFormat::Xls, &Options::new()).unwrap();
        let source = book(&input, FileFormat::Xlsx);
        let target = book(&converted.output, FileFormat::Xls);
        let address = (1, 3);
        // The first tab is a chart. D2 is on the following worksheet.
        let expected = &source.sheets[1].cells[&address];
        assert!(expected.formula.is_some());
        assert_eq!(&target.sheets[1].cells[&address], expected, "{expr}");
        let pkg = litchi_xls::Package::from_bytes(&converted.output).unwrap();
        let reader = pkg.reader_ref().unwrap();
        let position = reader.sheets()[1].parsed_worksheet_index().unwrap();
        let sheet = reader.xls_worksheet(position).unwrap();
        let cell = sheet.get_cell(1, 3).unwrap();
        let range = cell.array_formula().unwrap().range();
        assert_eq!(range.first(), range.last());
    }
}

#[test]
fn xlsx_to_xls_keeps_caches_without_an_unencodable_array_anchor() {
    let input = replace_xlsx_xml(
        include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xlsx"),
        "/xl/worksheets/sheet1.xml",
        "A4:A7*B4:B7",
        "XFD4:XFD7*B4:B7",
    );
    let converted = convert(&input, FileFormat::Xls, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings()
            .iter()
            .any(|finding| finding.category == Category::Formulas
                && finding.reason == Reason::CachedValueOnly
                && finding.location
                    == litchi_convert::Location::Cell {
                        sheet: 0,
                        row: 3,
                        column: 2
                    })
    );
    let source = book(&input, FileFormat::Xlsx);
    let target = book(&converted.output, FileFormat::Xls);
    for row in 3..=6 {
        let result = &target.sheets[0].cells[&(row, 2)];
        assert_eq!(result.value, source.sheets[0].cells[&(row, 2)].value);
        assert_eq!(result.formula, None);
    }
}

#[test]
fn leftmost_and_active_tabs_survive_conversions_through_xlsb() {
    let hidden = include_bytes!("../../../test-data/ooxml/xlsx/TwoSheetsOneHidden.xlsx");
    let visible = replace_xlsx_xml(hidden, "/xl/workbook.xml", r#" state="hidden""#, "");
    let scrolled = replace_xlsx_xml(
        &visible,
        "/xl/workbook.xml",
        r#" activeTab="1""#,
        r#" activeTab="0""#,
    );
    let implicit = replace_xlsx_xml(hidden, "/xl/workbook.xml", r#" firstSheet="1""#, "");
    for (source, input, active) in [
        (FileFormat::Xlsx, hidden.as_slice(), 1),
        (FileFormat::Xlsx, implicit.as_slice(), 1),
        (FileFormat::Xlsx, scrolled.as_slice(), 0),
        (
            FileFormat::Xls,
            include_bytes!("../../../test-data/poi/test-data/spreadsheet/TwoSheetsOneHidden.xls")
                .as_slice(),
            1,
        ),
    ] {
        let binary = convert(input, FileFormat::Xlsb, &Options::new()).unwrap();
        let result = convert(&binary.output, FileFormat::Xlsx, &Options::new()).unwrap();
        let pkg = litchi_xlsx::Package::from_bytes(&result.output).unwrap();
        let view = pkg.workbook_ref();
        assert_eq!(view.first_sheet().unwrap(), Some(1), "{source:?}");
        assert_eq!(view.active_sheet().unwrap().position(), active);
        let result = convert(&binary.output, FileFormat::Xls, &Options::new()).unwrap();
        let pkg = litchi_xls::Package::from_bytes(&result.output).unwrap();
        let reader = pkg.reader_ref().unwrap();
        let view = reader.workbook_view().primary_window().unwrap();
        assert_eq!(view.first_visible_sheet_index(), 1);
        assert_eq!(usize::from(view.active_sheet_index()), active);
    }
}

#[test]
fn unreadable_and_unexported_leftmost_tabs_are_reported() {
    let hidden = include_bytes!("../../../test-data/ooxml/xlsx/TwoSheetsOneHidden.xlsx");
    let invalid = replace_xlsx_xml(
        hidden,
        "/xl/workbook.xml",
        r#" firstSheet="1""#,
        r#" firstSheet="NaN""#,
    );
    for target in [FileFormat::Xls, FileFormat::Xlsb] {
        let result = convert(&invalid, target, &Options::new()).unwrap();
        assert!(result.report.findings().iter().any(|f|
            f.category == Category::SheetViews && f.reason == Reason::UnreadableSource));
    }
    #[cfg(feature = "ods")]
    {
        let result = convert(hidden, FileFormat::Ods, &Options::new()).unwrap();
        assert!(
            result
                .report
                .findings()
                .iter()
                .any(|f| f.category == Category::SheetViews && f.reason == Reason::NotYetSupported)
        );
    }
}

#[test]
fn xlsx_to_xls_uses_visible_tab_indices() {
    let hidden = include_bytes!("../../../test-data/ooxml/xlsx/TwoSheetsOneHidden.xlsx");
    let implicit = replace_xlsx_xml(hidden, "/xl/workbook.xml", r#" firstSheet="1""#, "");
    let defaults = replace_xlsx_xml(&implicit, "/xl/workbook.xml", r#" activeTab="1""#, "");
    let scrolled = replace_xlsx_xml(hidden, "/xl/workbook.xml", r#" state="hidden""#, "");
    for (input, first_hidden) in [
        (hidden.as_slice(), true),
        (implicit.as_slice(), true),
        (defaults.as_slice(), true),
        (scrolled.as_slice(), false),
    ] {
        let converted = convert(input, FileFormat::Xls, &Options::new()).unwrap();
        let pkg = litchi_xls::Package::from_bytes(&converted.output).unwrap();
        let reader = pkg.reader_ref().unwrap();
        let view = reader.workbook_view().primary_window().unwrap();
        assert_eq!(view.active_sheet_index(), 1);
        assert_eq!(view.first_visible_sheet_index(), 1);
        assert_eq!(
            reader.sheets()[0].visibility() == litchi_xls::SheetVisibility::Hidden,
            first_hidden
        );
        assert_eq!(
            reader.sheets()[1].visibility(),
            litchi_xls::SheetVisibility::Visible
        );
    }
}

fn assert_frozen_at_c2(pane: &Pane) {
    assert_eq!(pane.state, State::Frozen);
    assert_eq!(pane.horizontal.unwrap().get(), 2.0);
    assert_eq!(pane.vertical.unwrap().get(), 1.0);
    assert_eq!(pane.top_left.to_string(), "C2");
}

fn xlsx_pane(package: &litchi_xlsx::Package, sheet: &str) -> Pane {
    let sheet = package.workbook_ref().sheet(sheet).unwrap().unwrap();
    let views = sheet.views().unwrap().unwrap();
    views.entries()[0].view().pane.unwrap()
}

#[test]
fn xlsx_to_xlsb_keeps_frozen_pane_axes() {
    let path = common::corpus_root().join("excel/excel-date1904-breaks.xlsx");
    let source = litchi_xlsx::Package::open(path).unwrap();
    let mut edit = source.edit_worksheet_settings(Default::default()).unwrap();
    let change = litchi_xlsx::sheet::settings::Change {
        freeze: Some(Some(litchi_sheet::Cell::from_a1("C2").unwrap())),
        ..Default::default()
    };
    edit.set(0, &change).unwrap();
    let source = edit.commit().unwrap().into_package().to_bytes().unwrap();

    let converted = convert(&source, FileFormat::Xlsb, &Options::new()).unwrap();
    let binary =
        litchi_xlsb::SourceBackedWorkbook::from_reader(converted.output.as_slice()).unwrap();
    let sheet = binary.worksheet_by_name("Sheet1").unwrap().unwrap();
    let features = sheet
        .features(litchi_xlsb::sheet::FeatureSet::VIEW)
        .unwrap();
    assert_frozen_at_c2(&features.view.unwrap().pane.unwrap());
}

#[test]
fn excel_print_start_keeps_automatic_reset_and_signed_values_without_margins() {
    let source = litchi_xlsx::Package::new().unwrap().to_bytes().unwrap();
    for (attrs, expected) in [
        (r#"firstPageNumber="-1" useFirstPageNumber="0""#, None),
        (r#"firstPageNumber="8""#, None),
        (r#"useFirstPageNumber="1""#, Some(1)),
        (
            r#"firstPageNumber="-1" useFirstPageNumber="true""#,
            Some(-1),
        ),
        (
            r#"firstPageNumber="4294934529" useFirstPageNumber="1""#,
            Some(-32_767),
        ),
        (
            r#"firstPageNumber="32767" useFirstPageNumber="1""#,
            Some(32_767),
        ),
    ] {
        let input = replace_xlsx_xml(
            &source,
            "/xl/worksheets/sheet1.xml",
            "</worksheet>",
            &format!("<pageSetup {attrs}/></worksheet>"),
        );
        for target in [FileFormat::Xls, FileFormat::Xlsb] {
            let out = convert(&input, target, &Options::new()).unwrap();
            assert_eq!(
                print_fields(&out.output, target).0,
                expected,
                "{attrs}, {target:?}"
            );
            let back = convert(&out.output, FileFormat::Xlsx, &Options::new()).unwrap();
            assert_eq!(
                print_fields(&back.output, FileFormat::Xlsx).0,
                expected,
                "{attrs}, {target:?}"
            );
        }
        #[cfg(feature = "ods")]
        if expected.is_some() {
            let out = convert(&input, FileFormat::Ods, &Options::new()).unwrap();
            assert_eq!(
                out.report
                    .findings()
                    .iter()
                    .filter(|f| f.category == Category::PrintSettings)
                    .count(),
                1
            );
        }
    }
}

#[test]
fn excel_print_page_numbers_and_fields_survive_every_native_conversion() {
    let inputs = [
        (
            FileFormat::Xls,
            include_bytes!("../../../test-data/microsoft-office/excel/excel-interaction-print.xls")
                .as_slice(),
        ),
        (
            FileFormat::Xlsb,
            include_bytes!(
                "../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb"
            )
            .as_slice(),
        ),
        (
            FileFormat::Xlsx,
            include_bytes!(
                "../../../test-data/microsoft-office/excel/excel-interaction-print.xlsx"
            )
            .as_slice(),
        ),
    ];
    for (source, input) in inputs {
        let original = print_fields(input, source);
        assert_eq!(original.0, Some(3), "{source:?}");
        assert!(original.1.contains("Native Excel print fixture"));
        assert!(original.2.contains("Page &P of &N"));
        for target in FORMATS {
            if target == source {
                continue;
            }
            let converted = convert(input, target, &Options::new()).unwrap();
            assert_eq!(
                print_fields(&converted.output, target),
                original,
                "{source:?} to {target:?}"
            );
        }
    }
}

fn print_fields(input: &[u8], format: FileFormat) -> (Option<i32>, String, String) {
    sheet_print_fields(input, format, 0)
}

fn sheet_print_fields(
    input: &[u8],
    format: FileFormat,
    index: usize,
) -> (Option<i32>, String, String) {
    match format {
        FileFormat::Xls => {
            let package = litchi_xls::Package::from_bytes(input).unwrap();
            let sheet = package.reader_ref().unwrap().xls_worksheet(index).unwrap();
            let setup = sheet.page_setup().unwrap();
            (
                setup.print_setup().starting_page_number().map(i32::from),
                setup.header().to_owned(),
                setup.footer().to_owned(),
            )
        },
        FileFormat::Xlsb => {
            let package = litchi_xlsb::Package::from_bytes(input).unwrap();
            let workbook = package.workbook().unwrap();
            let features = workbook
                .sheet_features(index, litchi_xlsb::sheet::FeatureSet::PAGE_SETUP)
                .unwrap();
            let text = workbook.sheet_print_settings(index).unwrap();
            (
                features.starting_page_number,
                text.header.unwrap_or_default(),
                text.footer.unwrap_or_default(),
            )
        },
        FileFormat::Xlsx => {
            let package = litchi_xlsx::Package::from_bytes(input).unwrap();
            let sheet = package.workbook_ref().sheet(index).unwrap().unwrap();
            let setup = sheet.page_setup().unwrap().unwrap_or_default();
            let text = sheet.print_settings().unwrap();
            let number = (setup.use_first_page == Some(true))
                .then(|| i32::from(setup.first_page.unwrap_or_default().get()));
            (
                number,
                text.header.unwrap_or_default(),
                text.footer.unwrap_or_default(),
            )
        },
        _ => unreachable!(),
    }
}

#[test]
fn excel_print_picture_loss_keeps_the_other_fields_on_the_same_sheet() {
    for (source, input) in [
        (
            FileFormat::Xls,
            include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xls")
                .as_slice(),
        ),
        (
            FileFormat::Xlsb,
            include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsb")
                .as_slice(),
        ),
        (
            FileFormat::Xlsx,
            include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsx")
                .as_slice(),
        ),
    ] {
        let (number, header, footer) = sheet_print_fields(input, source, 4);
        assert!(header.contains("&G") && footer.contains("&G"));
        assert!(header.contains("Page &P of &N"));
        let text_only = (number, header.replace("&G", ""), footer.replace("&G", ""));
        let raw = (number, header, footer);
        for target in FORMATS {
            if source == target {
                continue;
            }
            let expected = if target == FileFormat::Xlsb {
                &text_only
            } else {
                &raw
            };
            let result = convert(input, target, &Options::new()).unwrap();
            assert_eq!(
                &sheet_print_fields(&result.output, target, 4),
                expected,
                "{source:?} to {target:?}"
            );
            assert!(result.report.findings().iter().any(|f| {
                f.category == Category::HeadersFooters
                    && f.location == litchi_convert::Location::Sheet { sheet: 4 }
            }));
            assert!(matches!(
                convert(input, target, &Options::new().on_loss(OnLoss::Fail)),
                Err(Error::LossRefused { .. })
            ));
        }
    }
}

#[test]
fn repeating_headers_and_footers_survive_both_excel_packages() {
    let mut text = litchi_sheet::print::Settings::default();
    text.header = Some("&LQuarterly &&Growth\nYearly&R&D".into());
    text.footer = Some("&CPage &P / &N".into());
    text.landscape = Some(false);
    let source = litchi_xlsx::Package::new().unwrap();
    let mut edit = source.edit_worksheet_settings(Default::default()).unwrap();
    edit.set_print_settings(0, &text).unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let strict = Options::new().on_loss(OnLoss::Fail);
    let binary = convert(&bytes, FileFormat::Xlsb, &strict).unwrap();
    let workbook = litchi_xlsb::Package::from_bytes(&binary.output).unwrap();
    assert_eq!(
        workbook
            .workbook()
            .unwrap()
            .sheet_print_settings(0)
            .unwrap(),
        text
    );
    let back = convert(&binary.output, FileFormat::Xlsx, &strict).unwrap();
    let workbook = litchi_xlsx::Package::from_bytes(&back.output).unwrap();
    let sheet = workbook.workbook_ref().sheet(0usize).unwrap().unwrap();
    assert_eq!(sheet.print_settings().unwrap(), text);
}

#[test]
fn landscape_keeps_the_orientation_flag_and_reports_the_print_layout_difference() {
    let mut print = litchi_sheet::print::Settings::default();
    print.landscape = Some(true);
    let source = litchi_xlsx::Package::new().unwrap();
    let mut edit = source.edit_worksheet_settings(Default::default()).unwrap();
    edit.set_print_settings(0, &print).unwrap();
    let mut bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let strict = Options::new().on_loss(OnLoss::Fail);
    for target in [FileFormat::Xlsb, FileFormat::Xlsx] {
        let converted = convert(&bytes, target, &Options::new()).unwrap();
        let expected = litchi_convert::Finding::degraded(
            Category::PrintSettings,
            litchi_convert::Location::Sheet { sheet: 0 },
            Reason::Approximated,
        );
        assert!(converted.report.findings().contains(&expected));
        assert!(
            matches!(convert(&bytes, target, &strict), Err(Error::LossRefused { finding }) if *finding == expected)
        );
        bytes = converted.output;
    }
    let package = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
    let sheet = package.workbook_ref().sheet(0usize).unwrap().unwrap();
    assert_eq!(sheet.print_settings().unwrap().landscape, Some(true));
}

#[test]
fn xlsb_alternate_print_sections_are_reported() {
    let bytes = include_bytes!("../../../test-data/poi/test-data/spreadsheet/testVarious.xlsb");
    let result = convert(bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings()
            .iter()
            .any(|finding| finding.category == Category::HeadersFooters
                && finding.reason == Reason::NotYetSupported)
    );
}

fn xlsx_with_pane(pane: litchi_xlsx::authoring::Pane) -> Vec<u8> {
    use litchi_xlsx::authoring::{self, Sheet, Workbook, Xf};
    let mut sheet = Sheet::new("Data");
    sheet.view.pane = Some(pane);
    let mut workbook = Workbook {
        sheets: vec![sheet],
        ..Workbook::default()
    };
    workbook.styles.cell_xfs.push(Xf::default());
    authoring::write(&workbook, &authoring::Options::default()).unwrap()
}

#[test]
fn xlsx_to_xlsb_distinguishes_scroll_origin_from_frozen_counts() {
    for (rows, columns, top_row, left_column) in [(2, 1, 10, 4), (2, 0, 10, 0), (0, 1, 0, 4)] {
        let input = xlsx_with_pane(litchi_xlsx::authoring::Pane::Frozen {
            rows,
            columns,
            top_row,
            left_column,
        });
        let source = litchi_xlsx::Package::from_bytes(&input).unwrap();
        let expected = xlsx_pane(&source, "Data");
        let options = Options::new().on_loss(OnLoss::Fail);
        let converted = convert(&input, FileFormat::Xlsb, &options).unwrap();
        let binary =
            litchi_xlsb::SourceBackedWorkbook::from_reader(converted.output.as_slice()).unwrap();
        let features = binary
            .worksheet_by_name("Data")
            .unwrap()
            .unwrap()
            .features(litchi_xlsb::sheet::FeatureSet::VIEW)
            .unwrap();
        assert_eq!(features.view.unwrap().pane, Some(expected));
        let back = convert(&converted.output, FileFormat::Xlsx, &options).unwrap();
        let xml = litchi_xlsx::Package::from_bytes(&back.output).unwrap();
        assert_eq!(xlsx_pane(&xml, "Data"), expected);
    }
}

#[test]
fn xlsx_to_xlsb_reports_split_panes_and_refuses_strict_loss() {
    let input = xlsx_with_pane(litchi_xlsx::authoring::Pane::Split {
        x: 2000.0,
        y: 750.0,
        top_row: 4,
        left_column: 3,
    });
    let converted = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
    let expected = litchi_convert::Finding::dropped(
        Category::SheetViews,
        litchi_convert::Location::Sheet { sheet: 0 },
        Reason::NotYetSupported,
    );
    assert_eq!(converted.report.findings(), std::slice::from_ref(&expected));
    assert!(matches!(
        convert(&input, FileFormat::Xlsb, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused { finding }) if *finding == expected
    ));
}

#[test]
fn xlsb_to_xlsx_keeps_frozen_pane_axes() {
    let path = common::corpus_root().join("excel/excel-date1904-breaks.xlsb");
    let source = litchi_xlsb::Package::open(path).unwrap();
    let mut edit = source
        .edit_worksheet_settings_with_options(Default::default())
        .unwrap();
    let change = litchi_xlsb::sheet::settings::Change {
        freeze: Some(Some(litchi_sheet::Cell::from_a1("C2").unwrap())),
        ..Default::default()
    };
    edit.set(0, &change).unwrap();
    let source = edit.commit().unwrap().into_package().to_bytes().unwrap();

    let converted = convert(&source, FileFormat::Xlsx, &Options::new()).unwrap();
    let xml = litchi_xlsx::Package::from_bytes(&converted.output).unwrap();
    assert_frozen_at_c2(&xlsx_pane(&xml, "Sheet1"));
}

#[test]
fn xls_to_xlsx_keeps_frozen_pane_axes() {
    let source = common::read(
        &std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/spreadsheet/54016.xls"),
    );
    let converted = convert(&source, FileFormat::Xlsx, &Options::new()).unwrap();
    let xml = litchi_xlsx::Package::from_bytes(&converted.output).unwrap();
    assert_frozen_at_c2(&xlsx_pane(&xml, "Sheet1"));
}

#[test]
fn xls_to_xlsx_keeps_split_pane_axes() {
    let source = common::read(
        &std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/xls/FormulaEvalTestData.xls"),
    );
    let converted = convert(&source, FileFormat::Xlsx, &Options::new()).unwrap();
    let xml = litchi_xlsx::Package::from_bytes(&converted.output).unwrap();
    for (sheet, x, y) in [
        ("EverythingTests", None, Some(4635.0)),
        ("FinanceLibTests", Some(12540.0), None),
    ] {
        let pane = xlsx_pane(&xml, sheet);
        assert_eq!(pane.state, State::Split, "{sheet}");
        assert_eq!(pane.horizontal.map(Split::get), x, "{sheet}");
        assert_eq!(pane.vertical.map(Split::get), y, "{sheet}");
    }
}

#[test]
fn explicit_reserved_workbook_names_survive_excel_round_trips() {
    use litchi_xlsx::raw::DefinedName;

    let path = common::corpus_root().join("excel/excel-date1904-breaks.xlsx");
    let source = litchi_xlsx::Package::open(path).unwrap();
    let mut names = source.workbook_ref().defined_names().to_vec();
    let print_area = names
        .iter()
        .find(|n| n.name == "_xlnm.Print_Area")
        .unwrap()
        .clone();
    let mut expected = vec![print_area];
    for (name, reference, scope) in [
        ("_xlpm.x", "#NAME?", None),
        ("_xlfn.CustomRate", "42", Some(0)),
        ("_xlnm.LocalRate", "7", Some(0)),
        ("Print_Area", "3", None),
    ] {
        let declaration = DefinedName {
            name: name.to_owned(),
            reference: reference.to_owned(),
            local_sheet_id: scope,
            hidden: true,
            ..Default::default()
        };
        names.push(declaration.clone());
        expected.push(declaration);
    }
    let mut edit = source.edit_worksheet_settings(Default::default()).unwrap();
    edit.replace_defined_names(&names).unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();

    for via in [FileFormat::Xlsb, FileFormat::Xls] {
        let there = convert(&bytes, via, &Options::new()).unwrap();
        let back = convert(&there.output, FileFormat::Xlsx, &Options::new()).unwrap();
        let reopened = litchi_xlsx::Package::from_bytes(&back.output).unwrap();
        let declarations = reopened.workbook_ref().defined_names();
        for original in &expected {
            let retained = declarations
                .iter()
                .find(|n| n.name == original.name && n.local_sheet_id == original.local_sheet_id)
                .unwrap_or_else(|| panic!("missing {} via {via:?}", original.name));
            assert_eq!(
                retained.hidden, original.hidden,
                "{} via {via:?}",
                original.name
            );
            assert_eq!(
                retained.reference, original.reference,
                "{} via {via:?}",
                original.name
            );
        }
    }
}

#[test]
fn xls_user_name_with_a_builtin_spelling_keeps_its_formula_references() {
    use litchi_xls::writer::book::{Book, Cell, DefinedName, Formula, NameScope, Sheet, Value};
    let mut sheet = Sheet::new("Data");
    sheet.cells.push(Cell {
        row: 0,
        column: 0,
        xf: 0,
        value: Value::Number(7.0),
        formula: Some(Box::new(Formula::parse("_xlnm.Print_Area+1").unwrap())),
    });
    let declaration = |name: &str, builtin, body: &str| DefinedName {
        name: name.to_owned(),
        builtin,
        scope: NameScope::Sheet(0),
        hidden: false,
        function: false,
        formula: Some(Formula::parse(body).unwrap().expr),
    };
    let source = Book {
        sheets: vec![sheet],
        names: vec![
            declaration("_xlnm.Print_Area", None, "6"),
            declaration(
                "Print_Area",
                Some(litchi_xls::BuiltInName::PrintArea),
                "Data!$A$1",
            ),
            declaration("_user_print_area", None, "8"),
        ],
        ..Book::default()
    };
    let input = litchi_xls::writer::book::write(&source)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    for target in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let converted = convert(&input, target, &Options::new()).unwrap();
        let names = book(&converted.output, target);
        assert_eq!(names.names.len(), 3, "{target:?} {:?}", names.names);
        for (name, body) in [("_User_Print_Area_2", "6"), ("_user_print_area", "8")] {
            assert!(
                names
                    .names
                    .contains(&(name.to_owned(), Some(0), body.to_owned())),
                "{target:?} {:?}",
                names.names
            );
        }
        assert!(
            names
                .names
                .iter()
                .any(|(name, scope, _)| name == "PrintArea" && *scope == Some(0))
        );
        let cell = &names.sheets[0].cells[&(0, 0)];
        assert_eq!(cell.value, "7");
        if target == FileFormat::Xlsx {
            assert_eq!(cell.formula.as_deref(), Some("DATA!_USER_PRINT_AREA_2+1"));
        } else {
            assert_eq!(cell.formula, None);
            assert!(
                converted
                    .report
                    .findings()
                    .contains(&litchi_convert::Finding::degraded(
                        Category::Formulas,
                        litchi_convert::Location::Cell {
                            sheet: 0,
                            row: 0,
                            column: 0
                        },
                        Reason::CachedValueOnly,
                    ))
            );
        }
        let expected = litchi_convert::Finding::degraded(
            Category::DefinedNames,
            litchi_convert::Location::DefinedName { index: 0 },
            Reason::Approximated,
        );
        assert!(converted.report.findings().contains(&expected));
        assert!(matches!(
            convert(&input, target, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { finding }) if *finding == expected
        ));
    }
}

/// Native fixtures of `format` (one per stem).
fn fixtures(format: FileFormat) -> Vec<common::Pair> {
    let twin = if format == FileFormat::Xlsx {
        FileFormat::Xls
    } else {
        FileFormat::Xlsx
    };
    common::pairs(format, twin)
}

/// Differences a round trip through `via` may show, as substrings, with
/// the reason each is expected.
fn expected(from: FileFormat, via: FileFormat) -> Vec<&'static str> {
    let mut patterns = expected_via(via).to_vec();
    patterns.extend_from_slice(expected_from(from));
    patterns
}

fn expected_via(via: FileFormat) -> &'static [&'static str] {
    match via {
        // XLSB: union and external references are not compiled, array
        // formulas lose cached results, whole-line names render as #REF!;
        // every case is reported as a finding.
        FileFormat::Xlsb => &[
            "name (\"PrintTitles\"",
            "name (\"Z_1340DBFB",
            "Sheet1!B2: formula",
            "Sheet1!B3: formula",
            "Sheet1!C4: value",
            "Sheet2!B4: formula",
            "Sheet2!F4",
            "Sheet2!A4: formula",
            "Sheet2!D4: formula",
            "Sheet1!J4: formula",
            "Sheet1!M4: formula",
            // Validations, conditional formats and hyperlinks are reported
            // by the XLSB writer.
            ": dv ",
            ": cf ",
            ": header ",
            ": footer ",
            "break ",
        ],
        // XLS: structured references, LET and dynamic-array functions
        // keep only their cached values (reported).
        FileFormat::Xls => &[
            "Sheet2!B4: formula",
            "Sheet2!F4: formula",
            "Sheet1!J4: formula",
            "Sheet1!M4: formula",
            // Data bars, colour scales, icon sets and other Excel 2007
            // rule types are reported; BIFF8 CF12 expression formulas are
            // not rendered by the XLS reader.
            " other ",
            "expression  only",
        ],
        _ => &[],
    }
}

fn expected_from(from: FileFormat) -> &'static [&'static str] {
    match from {
        // XLS sources: data bars, colour scales, icon sets and CF12
        // expression rules are reported when read.
        FileFormat::Xls => &[" other ", "expression  only"],
        // XLSB sources: the leaf reader renders no external references.
        FileFormat::Xlsb => &[
            "Sheet1!B2: formula",
            "Sheet1!B3: formula",
            "Sheet2!B4: formula",
            "Sheet1!C4: value",
            "name (\"PrintTitles\"",
        ],
        // Data tables keep their cached values only (reported).
        FileFormat::Xlsx => &["Sheet1!J4: formula", "Sheet1!M4: formula"],
        _ => &[],
    }
}

#[test]
fn round_trips_keep_the_source_content() {
    let mut failures = Vec::new();
    for from in FORMATS {
        for via in FORMATS {
            if from == via {
                continue;
            }
            for fixture in fixtures(from) {
                let source = fixture.source_bytes();
                let there = match convert(&source, via, &Options::new()) {
                    Ok(converted) => converted.output,
                    Err(error) => {
                        failures.push(format!("{} {from:?}->{via:?}: {error}", fixture.stem));
                        continue;
                    },
                };
                let back = match convert(&there, from, &Options::new()) {
                    Ok(converted) => converted.output,
                    Err(error) => {
                        failures.push(format!("{} {via:?}->{from:?}: {error}", fixture.stem));
                        continue;
                    },
                };
                let lines: Vec<String> = book(&back, from)
                    .differences(&book(&source, from))
                    .into_iter()
                    .filter(|line| {
                        !expected(from, via)
                            .iter()
                            .any(|pattern| line.contains(pattern))
                    })
                    .collect();
                if !lines.is_empty() {
                    failures.push(format!(
                        "{} {from:?}->{via:?}->{from:?}:\n  {}",
                        fixture.stem,
                        lines
                            .iter()
                            .take(10)
                            .cloned()
                            .collect::<Vec<_>>()
                            .join("\n  ")
                    ));
                }
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn outputs_reopen_without_tolerance_warnings() {
    for from in FORMATS {
        for to in FORMATS {
            if from == to {
                continue;
            }
            for fixture in fixtures(from) {
                let output = convert(&fixture.source_bytes(), to, &Options::new())
                    .unwrap_or_else(|error| panic!("{} {from:?}->{to:?}: {error}", fixture.stem))
                    .output;
                match to {
                    FileFormat::Xls => {
                        let package =
                            litchi_xls::Package::from_bytes(&output).expect("XLS reopens");
                        let report = package
                            .workbook()
                            .tolerance_report()
                            .expect("tolerance report");
                        assert!(
                            report.is_clean(),
                            "{} {from:?}->{to:?}: {report:?}",
                            fixture.stem
                        );
                    },
                    FileFormat::Xlsx => {
                        litchi_xlsx::Package::from_bytes(&output).expect("XLSX reopens");
                    },
                    _ => {
                        let package =
                            litchi_xlsb::Package::from_bytes(&output).expect("XLSB reopens");
                        let workbook = package.workbook().expect("XLSB workbook");
                        for tab in workbook.sheets() {
                            if tab.worksheet_position().is_some() {
                                workbook
                                    .grid(tab.position().get())
                                    .expect("XLSB sheet reads");
                            }
                        }
                    },
                }
            }
        }
    }
}

/// An XLSX workbook with content beyond the BIFF8 grid and text limits.
fn oversized_xlsx() -> Vec<u8> {
    let mut edit = litchi_xlsx::Package::new().unwrap().edit().unwrap();
    {
        let mut sheet = edit.sheet(0_usize).unwrap().unwrap();
        sheet.set("A1", "kept").unwrap();
        sheet.set("A70000", "beyond the rows").unwrap();
        sheet.set("IW1", "beyond the columns").unwrap();
    }
    edit.commit().unwrap().into_package().to_bytes().unwrap()
}

#[test]
fn biff8_limits_are_reported() {
    let converted = convert(&oversized_xlsx(), FileFormat::Xls, &Options::new()).unwrap();
    let findings = converted.report.findings();
    assert!(
        findings
            .iter()
            .any(|finding| finding.category == Category::Cells
                && matches!(
                    finding.reason,
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::Rows,
                        ..
                    }
                ))
    );
    assert!(
        findings
            .iter()
            .any(|finding| finding.category == Category::Cells
                && matches!(
                    finding.reason,
                    Reason::ExceedsTargetLimit {
                        limit: TargetLimit::Rows | TargetLimit::Columns,
                        ..
                    }
                ))
    );
    let output = book(&converted.output, FileFormat::Xls);
    let sheet = &output.sheets[0];
    assert_eq!(sheet.cells[&(0, 0)].value, "s:kept");
    assert!(!sheet.cells.contains_key(&(0, 256)));
    assert!(!sheet.cells.contains_key(&(69_999, 0)));
}

#[test]
fn fail_policy_refuses_the_first_loss() {
    let options = Options::new().on_loss(OnLoss::Fail);
    let error = convert(&oversized_xlsx(), FileFormat::Xls, &options).unwrap_err();
    assert!(matches!(error, Error::LossRefused { .. }), "{error}");
    // A lossless conversion still succeeds under the policy.
    let mut edit = litchi_xlsx::Package::new().unwrap().edit().unwrap();
    edit.sheet(0_usize).unwrap().unwrap().set("A1", 42).unwrap();
    let small = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let converted = convert(&small, FileFormat::Xls, &options).unwrap();
    assert!(
        converted.report.is_lossless(),
        "{:?}",
        converted.report.findings()
    );
}

#[test]
fn xml_attribute_budget_is_applied_to_generated_xlsx() {
    let fixture = fixtures(FileFormat::Xls)
        .into_iter()
        .next()
        .expect("an XLS fixture");
    let options = Options::new().limits(litchi_convert::Limits::new().max_xml_attributes(1));
    let error = convert(&fixture.source_bytes(), FileFormat::Xlsx, &options).unwrap_err();
    assert!(matches!(error, Error::Write { .. }), "{error}");

    let maximum = litchi_xlsx::XML_ATTRIBUTE_CEILING;
    assert_eq!(Options::new().limits.max_xml_attributes, maximum);
    let options = litchi_xlsx::authoring::Options::new().max_xml_attributes(maximum + 1);
    let error = litchi_xlsx::authoring::write(&Default::default(), &options).unwrap_err();
    let detail = error
        .into_inner()
        .unwrap()
        .downcast::<litchi_xlsx::Error>()
        .unwrap();
    assert!(
        matches!(*detail, litchi_xlsx::Error::InvalidLimit {kind: litchi_xlsx::LimitKind::XmlAttributes, value, maximum: cap} if value == maximum as u64 + 1 && cap == maximum as u64)
    );
}

#[test]
fn reopen_entry_budget_reaches_each_sheet_reader() {
    let options =
        Options::new().reopen_limits(litchi_convert::ReopenLimits::new().max_entry_bytes(1));
    for (source, target) in [
        (FileFormat::Xls, FileFormat::Xlsx),
        (FileFormat::Xlsx, FileFormat::Xls),
        (FileFormat::Xlsb, FileFormat::Xlsx),
    ] {
        let fixture = fixtures(source)
            .into_iter()
            .next()
            .expect("a sheet fixture");
        let error = convert(&fixture.source_bytes(), target, &options).unwrap_err();
        assert!(
            matches!(error, Error::Read { format, .. } if format == source),
            "{source:?} -> {target:?}: {error}"
        );
    }
}

#[tokio::test]
async fn evaluator_checks_a_formula_after_xlsb_conversion() {
    let source = include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsx"
    ));
    let converted = convert(source, FileFormat::Xlsb, &Options::new()).unwrap();
    let package = litchi_xlsb::Package::from_bytes(&converted.output).unwrap();
    let workbook = package.workbook().unwrap();
    let evaluator = litchi_eval::FormulaEvaluator::new(workbook);
    let value = evaluator.evaluate_cell("Sheet2", 4, 2).await.unwrap();
    assert!(
        matches!(value, litchi_core::sheet::CellValue::Float(number) if (number - 14.0).abs() < f64::EPSILON)
    );
}

/// An XLS sheet whose second merged range overlaps its first converts to
/// XLSX with the first kept and the second dropped and reported, as Excel
/// and LibreOffice merge them.
#[test]
fn overlapping_xls_merges_keep_the_first_and_report_the_rest() {
    use litchi_xls::writer::book::{Book, Range, Sheet};
    let range = |first_row, first_column, last_row, last_column| Range {
        first_row,
        first_column,
        last_row,
        last_column,
    };
    let mut sheet = Sheet::new("Merged");
    // B2:B3, then B2:D2 over its first cell, then the disjoint B4:E4.
    sheet.merges = vec![range(1, 1, 2, 1), range(1, 1, 1, 3), range(3, 1, 3, 4)];
    let workbook = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let xls = litchi_xls::writer::book::write(&workbook)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let converted = convert(&xls, FileFormat::Xlsx, &Options::new()).unwrap();
    let dropped: Vec<_> = converted
        .report
        .findings()
        .iter()
        .filter(|finding| finding.category == Category::Merges)
        .collect();
    assert_eq!(dropped.len(), 1, "{dropped:?}");
    assert_eq!(dropped[0].reason, Reason::NotRepresentable);
    assert!(matches!(
        dropped[0].location,
        litchi_convert::Location::Range {
            first_row: 1,
            first_column: 1,
            last_row: 1,
            last_column: 3,
            ..
        }
    ));
    let output = book(&converted.output, FileFormat::Xlsx);
    assert_eq!(
        output.sheets[0].merges.iter().copied().collect::<Vec<_>>(),
        [(1, 1, 2, 1), (3, 1, 3, 4)]
    );
}

/// A sheet past the default XML audit of earlier releases (250,000
/// attributes, 1,000,000 events in one part) converts to XLSX and reopens,
/// as the reader accepts it.
#[test]
fn a_large_xls_sheet_converts_to_xlsx_the_reader_accepts() {
    use litchi_xls::writer::book::{Book, Cell, RichText, Sheet, Value};
    let mut sheet = Sheet::new("Large");
    sheet.cells = (0..210_000_u32)
        .map(|index| Cell {
            row: index / 10,
            column: index % 10,
            xf: 0,
            value: Value::Text(RichText::plain(format!("t{}", index % 97))),
            formula: None,
        })
        .collect();
    let workbook = Book {
        sheets: vec![sheet],
        ..Book::default()
    };
    let xls = litchi_xls::writer::book::write(&workbook)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let converted = convert(&xls, FileFormat::Xlsx, &Options::new()).unwrap();
    let output = book(&converted.output, FileFormat::Xlsx);
    assert_eq!(output.sheets[0].cells.len(), 210_000);
}

/// A user-defined name stored empty, which XLSX cannot hold, converts under
/// a generated name the formulas that refer to it share, and is reported.
#[test]
fn an_empty_xls_defined_name_converts_under_a_generated_name() {
    let xls = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/govdocs1/xls/627436.xls"
    ))
    .unwrap();
    let converted = convert(&xls, FileFormat::Xlsx, &Options::new()).unwrap();
    let renamed: Vec<_> = converted
        .report
        .findings()
        .iter()
        .filter(|finding| {
            finding.category == Category::DefinedNames && finding.reason == Reason::Approximated
        })
        .collect();
    assert_eq!(renamed.len(), 1, "{renamed:?}");
    let output = book(&converted.output, FileFormat::Xlsx);
    assert!(
        output
            .names
            .iter()
            .any(|(name, _, _)| name == "_EmptyName1"),
        "{:?}",
        output.names
    );
    assert!(output.names.iter().all(|(name, _, _)| !name.is_empty()));
}

/// A formula that refers to a user name stored empty refers, in the XLSX
/// output, to the generated name the empty one converts under.
#[test]
fn a_formula_naming_an_empty_xls_defined_name_refers_to_the_generated_name() {
    use litchi_xls::writer::book::{Book, Cell, DefinedName, Formula, NameScope, Sheet, Value};
    let mut sheet = Sheet::new("Data");
    sheet.cells = vec![
        Cell {
            row: 0,
            column: 0,
            xf: 0,
            value: Value::Number(3.0),
            formula: None,
        },
        Cell {
            row: 0,
            column: 1,
            xf: 0,
            value: Value::Number(6.0),
            formula: Some(Box::new(Formula::parse("Q*2").unwrap())),
        },
    ];
    let workbook = Book {
        sheets: vec![sheet],
        names: vec![DefinedName {
            name: "Q".to_owned(),
            builtin: None,
            scope: NameScope::Workbook,
            hidden: false,
            function: false,
            formula: Some(Formula::parse("Data!$A$1").unwrap().expr),
        }],
        ..Book::default()
    };
    let written = litchi_xls::writer::book::write(&workbook)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let xls = with_empty_first_name(&written);
    let converted = convert(&xls, FileFormat::Xlsx, &Options::new()).unwrap();
    let output = book(&converted.output, FileFormat::Xlsx);
    assert!(
        output
            .names
            .iter()
            .any(|(name, _, _)| name == "_EmptyName1"),
        "{:?}",
        output.names
    );
    // The snapshot normalizes formula text to upper case.
    let formula = output.sheets[0].cells[&(0, 1)].formula.as_deref();
    assert_eq!(
        formula,
        Some("_EMPTYNAME1*2"),
        "{:?}",
        output.sheets[0].cells
    );
}

/// `bytes` with the one-character name of its first `Lbl` record
/// ([MS-XLS] 2.4.150) stored empty, as Excel 97 files hold it: `cch` 0 and
/// the character removed, with the stream positions after it
/// (`BoundSheet8.lbPlyPos`, `Index`, `ExtSST`) moved back by one byte.
fn with_empty_first_name(bytes: &[u8]) -> Vec<u8> {
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let stream = ole.open_stream(&["Workbook"]).unwrap();
    let mut records = Vec::new();
    let mut offset = 0;
    while offset < stream.len() {
        let kind = u16::from_le_bytes([stream[offset], stream[offset + 1]]);
        let len = usize::from(u16::from_le_bytes([stream[offset + 2], stream[offset + 3]]));
        records.push((offset, kind, stream[offset + 4..offset + 4 + len].to_vec()));
        offset += 4 + len;
    }
    let (at, _, name) = records
        .iter_mut()
        .find(|(_, kind, _)| *kind == 0x0018)
        .unwrap();
    let at = *at;
    assert_eq!((name[3], name[14], name[15]), (1, 0, b'Q'));
    name[3] = 0;
    name.remove(15);
    let moved = |position: u32| {
        if usize::try_from(position).unwrap() > at {
            position - 1
        } else {
            position
        }
    };
    let mut patched = Vec::new();
    for (_, kind, mut body) in records {
        let positions = match kind {
            0x0085 => vec![0],
            0x020B => (12..body.len()).step_by(4).collect(),
            0x00FF => (2..body.len()).step_by(8).collect(),
            _ => Vec::new(),
        };
        for index in positions {
            let value = u32::from_le_bytes(body[index..index + 4].try_into().unwrap());
            if value != 0 {
                body[index..index + 4].copy_from_slice(&moved(value).to_le_bytes());
            }
        }
        patched.extend_from_slice(&kind.to_le_bytes());
        patched.extend_from_slice(&u16::try_from(body.len()).unwrap().to_le_bytes());
        patched.extend_from_slice(&body);
    }
    let mut writer = litchi_cfb::writer::OleWriter::new();
    writer.create_stream(&["Workbook"], &patched).unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

/// An XLS source past a default external-link bound converts only under
/// the bound the caller raises.
#[test]
fn xls_external_link_limits_reach_the_source_read() {
    let source = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/govdocs1/xls/728515.xls"
    ))
    .unwrap();
    let error = convert(&source, FileFormat::Xlsx, &Options::new()).unwrap_err();
    assert!(
        matches!(
            &error,
            Error::Read {
                format: FileFormat::Xls,
                ..
            }
        ),
        "{error:?}"
    );
    let limits = litchi_xls::ExternalLinkLimits::new()
        .with_max_external_sheets(342)
        .unwrap();
    let converted = convert(
        &source,
        FileFormat::Xlsx,
        &Options::new().xls_external_link_limits(limits),
    )
    .unwrap();
    assert!(!converted.output.is_empty());
}

#[test]
fn xlsb_reports_a_cell_whose_local_name_binding_cannot_be_carried() {
    use litchi_xls::writer::book::{Book, Cell, DefinedName, Formula, NameScope, Sheet, Value};
    let mut sheet = Sheet::new("Data");
    let other = Sheet::new("Other");
    sheet.cells.push(Cell {
        row: 0,
        column: 0,
        xf: 0,
        value: Value::Number(7.0),
        formula: Some(Box::new(Formula::parse("Rate+1").unwrap())),
    });
    let input = litchi_xls::writer::book::write(&Book {
        sheets: vec![sheet, other],
        names: vec![DefinedName {
            name: "Rate".into(),
            builtin: None,
            scope: NameScope::Sheet(0),
            hidden: false,
            function: false,
            formula: Some(Formula::parse("6").unwrap().expr),
        }],
        ..Book::default()
    })
    .unwrap()
    .package
    .to_bytes()
    .unwrap();
    let expected = litchi_convert::Finding::degraded(
        Category::Formulas,
        litchi_convert::Location::Cell {
            sheet: 0,
            row: 0,
            column: 0,
        },
        Reason::CachedValueOnly,
    );
    let converted = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
    assert!(converted.report.findings().contains(&expected));
    let output = book(&converted.output, FileFormat::Xlsb);
    assert_eq!(output.sheets[0].cells[&(0, 0)].value, "7");
    assert_eq!(output.sheets[0].cells[&(0, 0)].formula, None);
    assert!(
        matches!(convert(&input, FileFormat::Xlsb, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused { finding }) if *finding == expected)
    );
}

#[test]
fn xls_print_area_becomes_a_native_xlsb_builtin() {
    use litchi_xls::writer::book::{Book, DefinedName, Formula, NameScope, Sheet};
    let input = litchi_xls::writer::book::write(&Book {
        sheets: vec![Sheet::new("Data")],
        names: vec![DefinedName {
            name: "Print_Area".into(),
            builtin: Some(litchi_xls::BuiltInName::PrintArea),
            scope: NameScope::Sheet(0),
            hidden: false,
            function: false,
            formula: Some(Formula::parse("Data!$B$2:$D$9").unwrap().expr),
        }],
        ..Book::default()
    })
    .unwrap()
    .package
    .to_bytes()
    .unwrap();
    let converted = convert(
        &input,
        FileFormat::Xlsb,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    let output =
        litchi_xlsb::workbook::Workbook::new(std::io::Cursor::new(converted.output)).unwrap();
    let names = output.defined_name_entries().unwrap();
    assert_eq!(names.len(), 1);
    assert!(names[0].built_in);
    assert_eq!(names[0].name, "Print_Area");
    assert_eq!(names[0].scope, Some(0));
    assert_eq!(names[0].formula.as_deref(), Some("Data!$B$2:$D$9"));
}

#[test]
fn xls_conditional_and_validation_formulas_follow_renamed_names_by_index() {
    use litchi_xls::writer::book::{
        Book, CompareOp, ConditionalFormat, DefinedName, FormatRule, FormatStyle, Formula,
        NameScope, Range, Sheet, Validation, ValidationKind,
    };
    let mut sheet = Sheet::new("Data");
    let range = Range::new(1, 0, 9, 0);
    let parse = |s: &str| Formula::parse(s).unwrap().expr;
    sheet.validations.push(Validation {
        ranges: vec![range],
        kind: ValidationKind::Whole,
        operator: CompareOp::Between,
        formula1: Some(parse("_xlnm.Print_Area")),
        formula2: Some(parse("_xlnm.Print_Area+10")),
        show_error: true,
        ..Validation::default()
    });
    sheet.conditional_formats.push(ConditionalFormat {
        ranges: vec![range],
        rule: FormatRule::Expression(parse("A2>_xlnm.Print_Area")),
        style: FormatStyle {
            bold: Some(true),
            ..Default::default()
        },
        stop_if_true: false,
    });
    let input = litchi_xls::writer::book::write(&Book {
        sheets: vec![sheet],
        names: vec![DefinedName {
            name: "_xlnm.Print_Area".into(),
            builtin: None,
            scope: NameScope::Sheet(0),
            hidden: false,
            function: false,
            formula: Some(parse("6")),
        }],
        ..Book::default()
    })
    .unwrap()
    .package
    .to_bytes()
    .unwrap();
    let converted = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    let output = litchi_xlsx::Package::from_bytes(&converted.output).unwrap();
    let sheet = output.workbook_ref().sheet("Data").unwrap().unwrap();
    let cf = sheet.conditional_formattings().unwrap();
    assert_eq!(cf[0].rules[0].formulas[0], "A2>Data!_User_Print_Area");
    let rules = sheet.data_validations().unwrap();
    let dv = &rules[0].validations()[0];
    assert!(
        matches!(dv.formula1(), Some(litchi_xlsx::data_validation::ListSource::Formula(f)) if f.as_str()=="Data!_User_Print_Area")
    );
    assert_eq!(dv.formula2().unwrap().as_str(), "Data!_User_Print_Area+10");
}

#[test]
fn xls_unresolved_validation_threshold_drops_the_rule_and_strictly_refuses() {
    use litchi_xls::writer::book::{
        Book, CompareOp, Formula, Range, Sheet, Validation, ValidationKind,
    };
    let mut sheet = Sheet::new("Data");
    sheet.validations.push(Validation {
        ranges: vec![Range::new(0, 0, 9, 0)],
        kind: ValidationKind::Whole,
        operator: CompareOp::Between,
        formula1: Some(Formula::parse("1").unwrap().expr),
        formula2: Some(Formula::parse("12345").unwrap().expr),
        ..Validation::default()
    });
    let input = litchi_xls::writer::book::write(&Book {
        sheets: vec![sheet],
        ..Book::default()
    })
    .unwrap()
    .package
    .to_bytes()
    .unwrap();
    let mut ole =
        litchi_cfb::OleFile::open(std::io::Cursor::new(input), Default::default()).unwrap();
    let mut stream = ole.open_stream(&["Workbook"]).unwrap();
    let mut pos = 0;
    loop {
        let kind = u16::from_le_bytes([stream[pos], stream[pos + 1]]);
        let n = usize::from(u16::from_le_bytes([stream[pos + 2], stream[pos + 3]]));
        pos += 4;
        if kind == 0x1be {
            // Keep the DvParsedFormula length but replace its second PtgInt with
            // a truncated PtgName. No name index can be recovered from it.
            let body = &mut stream[pos..pos + n];
            let offset = body
                .windows(3)
                .position(|w| w == [0x1e, 0x39, 0x30])
                .unwrap();
            body[offset] = 0x23;
            break;
        }
        pos += n;
    }
    let mut ole = litchi_cfb::writer::OleWriter::new();
    ole.create_stream(&["Workbook"], &stream).unwrap();
    let mut bytes = std::io::Cursor::new(Vec::new());
    ole.write_to(&mut bytes).unwrap();
    let expected = litchi_convert::Finding::dropped(
        Category::DataValidation,
        litchi_convert::Location::SheetObject { sheet: 0, index: 0 },
        Reason::FormulaNotTranslatable,
    );
    let converted = convert(bytes.get_ref(), FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(converted.report.findings().contains(&expected));
    let output = litchi_xlsx::Package::from_bytes(&converted.output).unwrap();
    assert!(
        output
            .workbook_ref()
            .sheet("Data")
            .unwrap()
            .unwrap()
            .data_validations()
            .unwrap()
            .is_empty()
    );
    assert!(
        matches!(convert(bytes.get_ref(), FileFormat::Xlsx, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused {finding}) if *finding==expected)
    );
}

#[test]
fn xlsb_reports_cell_depending_on_sheet_local_name_through_alias() {
    let input = include_bytes!("../../../test-data/biff8/local-name-alias.xls");
    let expected = litchi_convert::Finding::degraded(
        Category::Formulas,
        litchi_convert::Location::Cell {
            sheet: 0,
            row: 0,
            column: 0,
        },
        Reason::CachedValueOnly,
    );
    let converted = convert(input, FileFormat::Xlsb, &Options::new()).unwrap();
    assert!(converted.report.findings().contains(&expected));
    let output = book(&converted.output, FileFormat::Xlsb);
    assert_eq!(output.sheets[0].cells[&(0, 0)].value, "7");
    assert_eq!(output.sheets[0].cells[&(0, 0)].formula, None);
    assert!(matches!(
        convert(
            input,
            FileFormat::Xlsb,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));
}
