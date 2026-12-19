//! The family views of the iWork formats: a Pages document through
//! `File::document`, a Keynote presentation through `File::presentation` and
//! a Numbers workbook through `File::workbook`, each read against the node
//! view of the same file.

#![cfg(any(feature = "pages", feature = "keynote", feature = "numbers"))]
#![allow(clippy::expect_used, clippy::unwrap_used, reason = "test assertions")]

#[cfg(any(feature = "pages", feature = "keynote"))]
use std::borrow::Cow;

use litchi_ops::File;

fn read(relative: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(relative);
    litchi_ops::open_bytes(std::fs::read(path).expect("read fixture")).expect("open")
}

#[cfg(any(feature = "pages", feature = "keynote"))]
fn text(file: &File, path: &str) -> Option<String> {
    file.get(path)
        .expect("path")
        .view()
        .text()
        .expect("text")
        .map(Cow::into_owned)
}

#[cfg(any(feature = "pages", feature = "keynote"))]
fn round_trip_cell(source: &str, path: &str, value: &str) -> File {
    let file = read(source)
        .set(path, litchi_ops::props! { litchi_ops::keys::TEXT => value })
        .expect("write cell");
    let reopened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&reopened, path).as_deref(), Some(value));
    assert_eq!(prop(&reopened, path, "text").as_deref(), Some(value));
    reopened
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).expect("path");
    node.view()
        .format()
        .expect("format")
        .into_iter()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.value().to_string())
}

#[cfg(any(feature = "pages", feature = "keynote"))]
fn assert_single_object_text(file: &File, rows: &str) {
    use litchi_core::{TextOutputError, TextOutputOptions};
    let text = file.text().unwrap();
    assert!(text.contains(rows), "{text}");
    assert!(!text.contains('\u{fffc}'));
    let mut bytes = Vec::new();
    let options = TextOutputOptions::new(" ¶ ", " | ", text.len() as u64, 1);
    let report = file.text_to(&mut bytes, options).unwrap();
    assert_eq!(report.objects_written(), 1);
    assert_eq!(bytes, text.as_bytes());
    bytes.clear();
    let too_short = TextOutputOptions::new("", "", text.len() as u64 - 1, 1);
    assert!(matches!(
        file.text_to(&mut bytes, too_short),
        Err(TextOutputError::Limit { .. })
    ));
    assert!(bytes.is_empty());
}

#[cfg(any(feature = "pages", feature = "keynote"))]
fn assert_text_once(file: &File, expected: &[&str]) {
    use litchi_ops::view::Mode;
    let text = file.view(Mode::Text).unwrap();
    assert_eq!(text, format!("{}\n", expected.join("\n")));
    let json = serde_json::to_value(file.view_json(Mode::Text).unwrap()).unwrap();
    let elements = json["elements"].as_array().unwrap();
    assert_eq!(elements.len(), expected.len());
    for (item, expected) in elements.iter().zip(expected) {
        assert_eq!(&item["text"], expected);
    }
    let stats = serde_json::to_value(file.view_json(Mode::Stats).unwrap()).unwrap();
    assert_eq!(stats["words"], text.split_whitespace().count());
    assert_eq!(stats["totalCharacters"], expected.concat().chars().count());
    assert_eq!(file.view(Mode::Text).unwrap(), text);
}

#[cfg(feature = "pages")]
mod pages {
    use litchi_ops::Family;

    use super::*;

    #[test]
    fn the_section_does_not_repeat_body_paragraphs_in_text_views() {
        let file = read("pages/basic.pages");
        assert_text_once(
            &file,
            &[
                "Litchi native Pages fixture",
                "Buffa lazy-view migration verification",
                "2026-08-07",
            ],
        );
        let file = file
            .set(
                "/body/p[2]",
                litchi_ops::props! { litchi_ops::keys::TEXT => "2026-08-07" },
            )
            .unwrap();
        assert_text_once(
            &file,
            &["Litchi native Pages fixture", "2026-08-07", "2026-08-07"],
        );
    }

    #[test]
    fn saved_result_and_expression_are_both_available() {
        let file = read("pages/body-table-cells-native.pages");
        assert_single_object_text(
            &file,
            "Alpha\t12.5\tTRUE\t北京\nBeta\t-7\tFALSE\tCafé\nTotal\t5.5\nTail\t0\n2026-09-09\t1h 30m",
        );
        let path = "/body/tbl[1]/tr[4]/tc[2]";
        assert_eq!(text(&file, path).as_deref(), Some("5.5"));
        assert_eq!(prop(&file, path, "text").as_deref(), Some("5.5"));
        assert_eq!(prop(&file, path, "formula").as_deref(), Some("=SUM(B2:B3)"));
        assert_eq!(prop(&file, path, "type").as_deref(), Some("formula"));
        let tables = file.document().unwrap().tables().unwrap();
        assert_eq!(
            tables[0].rows().unwrap()[3].cells().unwrap()[1]
                .text()
                .unwrap(),
            "5.5"
        );
        let failed = "/body/tbl[2]/tr[2]/tc[1]";
        assert_eq!(prop(&file, failed, "formula").as_deref(), Some("=(1/0)"));
        assert_eq!(text(&file, failed).as_deref(), Some("ERROR: =(1/0)"));
        assert_eq!(
            tables[1].rows().unwrap()[1].cells().unwrap()[0]
                .text()
                .unwrap(),
            "ERROR: =(1/0)"
        );
    }

    #[test]
    fn table_cell_text_is_literal_in_both_views() {
        let value = "North, \"East\"\nWest";
        let file = round_trip_cell(
            "pages/body-table-catalog-native.pages",
            "/body/tbl[1]/tr[1]/tc[1]",
            value,
        );
        let tables = file.document().unwrap().tables().unwrap();
        let rows = tables[0].rows().unwrap();
        assert_eq!(rows[0].cells().unwrap()[0].text().unwrap(), value);
    }

    #[test]
    fn the_document_view_reads_the_paragraphs_and_tables_the_node_view_addresses() {
        let file = read("pages/body-table-catalog-native.pages");
        assert_eq!(file.family(), Some(Family::Document));
        let document = file
            .document()
            .expect("a Pages document has a document view");
        assert_eq!(document.format(), litchi_core::FileFormat::Pages);

        let expected: Vec<String> = file
            .query("p")
            .expect("query paragraphs")
            .map(|node| {
                node.expect("paragraph")
                    .view()
                    .text()
                    .expect("text")
                    .map(Cow::into_owned)
                    .unwrap_or_default()
            })
            .collect();
        let paragraphs = document.paragraphs().expect("paragraphs");
        let texts: Vec<String> = paragraphs
            .iter()
            .map(|paragraph| paragraph.text().expect("text"))
            .collect();
        assert_eq!(texts, expected);
        assert_eq!(document.paragraph_count().unwrap(), expected.len());
        assert_eq!(
            document.paragraph_text(0usize).unwrap(),
            expected.first().cloned()
        );
        assert!(document.paragraph(expected.len()).unwrap().is_none());

        let tables = document.tables().expect("tables");
        let table_count = file.query("tbl").expect("query tables").count();
        assert!(table_count > 0, "the fixture holds body tables");
        assert_eq!(tables.len(), table_count);
        for (index, table) in tables.iter().enumerate() {
            let path = format!("/body/tbl[{}]", index + 1);
            let rows = table.row_count().unwrap();
            assert_eq!(prop(&file, &path, "rows"), Some(rows.to_string()));
            for (row_index, row) in table.rows().unwrap().iter().enumerate() {
                for (column_index, cell) in row.cells().unwrap().iter().enumerate() {
                    let cell_path =
                        format!("{path}/tr[{}]/tc[{}]", row_index + 1, column_index + 1);
                    assert_eq!(
                        Some(cell.text().unwrap()),
                        text(&file, &cell_path).or(Some(String::new())),
                        "{cell_path}"
                    );
                }
            }
        }

        // Paragraphs come first, then the body tables.
        let elements = document.elements().expect("elements");
        assert_eq!(elements.len(), expected.len() + table_count);
        assert!(elements[..expected.len()].iter().all(|e| e.is_paragraph()));
        assert!(elements[expected.len()..].iter().all(|e| e.is_table()));
    }

    #[test]
    fn a_pages_paragraph_is_one_unstyled_run() {
        let file = read("pages/body-table-catalog-native.pages");
        let document = file.document().unwrap();
        let paragraph = document
            .paragraphs()
            .unwrap()
            .into_iter()
            .find(|paragraph| !paragraph.text().unwrap().is_empty())
            .expect("a paragraph with text");
        let runs = paragraph.runs().unwrap();
        assert_eq!(runs.len(), 1);
        assert_eq!(runs[0].text().unwrap(), paragraph.text().unwrap());
        assert_eq!(runs[0].bold().unwrap(), None);
        assert_eq!(runs[0].italic().unwrap(), None);
    }
}

#[cfg(feature = "keynote")]
mod keynote {
    use litchi_ops::Family;

    use super::*;

    #[test]
    fn saved_result_and_expression_are_both_available() {
        let file = read("keynote/slide-table-read-native.key");
        assert_single_object_text(&file, "Buffa discovery\n\nCafé 北京\t12.5\tTRUE\t13.5");
        assert_eq!(
            file.presentation().unwrap().slide_texts().unwrap(),
            [file.text().unwrap()]
        );
        let path = "/slide[1]/table[1]/tr[2]/tc[4]";
        assert_eq!(text(&file, path).as_deref(), Some("13.5"));
        assert_eq!(prop(&file, path, "text").as_deref(), Some("13.5"));
        assert_eq!(prop(&file, path, "formula").as_deref(), Some("=(B2+1)"));
        assert_eq!(prop(&file, path, "type").as_deref(), Some("formula"));
    }

    #[test]
    fn table_cell_text_keeps_quotes_and_line_breaks() {
        round_trip_cell(
            "keynote/table-discovery.key",
            "/slide[1]/table[1]/tr[1]/tc[1]",
            "North, \"East\"\nWest",
        );
    }

    #[test]
    fn streaming_separates_slides_without_repeating_text_or_removing_notes() {
        let file = read("keynote/multi-slide.key");
        let mut output = Vec::new();
        let options = litchi_core::TextOutputOptions::default().with_slide_separator(" | ");
        let report = file.text_to(&mut output, options).unwrap();
        assert_eq!(report.objects_written(), 5);
        let text = String::from_utf8(output).unwrap();
        assert!(text.contains("Welcome everyone. | Agenda\nFirst topic"));
        let slides = file.presentation().unwrap().slide_texts().unwrap();
        assert_eq!(slides.len(), 5);
        assert_eq!(slides.join(" | "), text);
        assert_eq!(
            text.matches("Buffa lazy-view migration verification")
                .count(),
            1
        );
    }

    #[test]
    fn the_text_view_skips_paragraph_and_run_copies_of_slide_text() {
        let file = read("keynote/basic.key");
        assert_text_once(
            &file,
            &[
                "Litchi native Keynote fixture",
                "Buffa lazy-view migration verification",
                "2026-08-07",
            ],
        );
        let annotated = file.view(litchi_ops::view::Mode::Annotated).unwrap();
        assert!(annotated.contains("/paragraph[1]/run[1]"));
    }

    #[test]
    fn the_presentation_view_reads_every_slide_with_its_title_and_notes() {
        let file = read("keynote/slide-table-read-native.key");
        assert_eq!(file.family(), Some(Family::Presentation));
        let presentation = file.presentation().expect("a Keynote file has a view");
        assert_eq!(presentation.format(), litchi_core::FileFormat::Keynote);
        let count = file.query("slide").expect("query slides").count();
        assert_eq!(presentation.slide_count().unwrap(), count);
        let slides = presentation.slides().unwrap();
        assert_eq!(slides.len(), count);
        for (index, slide) in slides.iter().enumerate() {
            let path = format!("/slide[{}]", index + 1);
            assert_eq!(slide.title().unwrap(), prop(&file, &path, "title"));
            assert_eq!(slide.name().unwrap(), prop(&file, &path, "name"));
            let notes = file
                .get(format!("{path}/notes").as_str())
                .ok()
                .and_then(|node| node.view().text().unwrap().map(Cow::into_owned));
            assert_eq!(slide.notes().map(str::to_owned), notes, "{path}");
            assert_eq!(
                slide.hidden().map(|hidden| hidden.to_string()),
                prop(&file, &path, "hidden"),
                "{path}"
            );
            if let Some(title) = slide.title().unwrap() {
                assert!(slide.text().unwrap().starts_with(&title));
            }
        }
        assert!(presentation.slide(count).unwrap().is_none());

        let File::Keynote(handle) = &file else {
            panic!("a Keynote file")
        };
        let package = handle.keynote().expect("the Keynote package");
        assert_eq!(package.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

#[cfg(feature = "numbers")]
mod numbers {
    use litchi_core::FileFormat;
    use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait, Worksheet as _};
    use litchi_ops::{ElementKind, Family, NewNode, create, keys, props};

    use super::*;

    /// The worksheet names the module documentation of the view promises,
    /// built from the node view's sheets and tables, with the node path of
    /// each worksheet's table.
    fn expected(file: &File) -> Vec<(String, Option<String>)> {
        let mut worksheets = Vec::new();
        let sheets = file.query("sheet").unwrap().count();
        for sheet in 1..=sheets {
            let sheet_path = format!("/sheet[{sheet}]");
            let name = prop(file, &sheet_path, "name").unwrap();
            let tables: usize = prop(file, &sheet_path, "tableCount")
                .unwrap()
                .parse()
                .unwrap();
            match tables {
                0 => worksheets.push((name, None)),
                1 => worksheets.push((name, Some(format!("{sheet_path}/table[1]")))),
                _ => {
                    for table in 1..=tables {
                        let table_path = format!("{sheet_path}/table[{table}]");
                        let table_name = prop(file, &table_path, "name").unwrap();
                        worksheets.push((format!("{name}: {table_name}"), Some(table_path)));
                    }
                },
            }
        }
        worksheets
    }

    fn check(file: &File) {
        assert_eq!(file.family(), Some(Family::Workbook));
        let workbook = file.workbook().expect("a Numbers file has a workbook view");
        assert_eq!(workbook.format(), FileFormat::Numbers);
        let expected = expected(file);
        let names: Vec<String> = expected.iter().map(|(name, _)| name.clone()).collect();
        assert_eq!(workbook.worksheet_names().unwrap(), names);
        assert_eq!(WorkbookTrait::worksheet_names(&workbook), names.as_slice());
        assert_eq!(WorkbookTrait::worksheet_count(&workbook), names.len());
        assert_eq!(workbook.worksheets().count(), names.len());

        for (index, (name, table)) in expected.iter().enumerate() {
            let sheet = WorkbookTrait::worksheet_by_index(&workbook, index).unwrap();
            assert_eq!(sheet.name(), name);
            let Some(table) = table else {
                assert_eq!(sheet.row_count(), 0);
                assert_eq!(sheet.dimensions(), None);
                continue;
            };
            let rows: usize = prop(file, table, "rowCount").unwrap().parse().unwrap();
            let columns: usize = prop(file, table, "columnCount").unwrap().parse().unwrap();
            assert_eq!((sheet.row_count(), sheet.column_count()), (rows, columns));
            assert_eq!(sheet.rows().count(), rows);
            for cell in sheet.cells() {
                let cell = cell.unwrap();
                let path = format!("{table}/{}", cell.coordinate());
                let value = prop(file, &path, "value");
                match cell.value() {
                    CellValue::String(text) => assert_eq!(value.as_deref(), Some(text.as_str())),
                    CellValue::Float(number) => {
                        assert_eq!(value.unwrap().parse::<f64>().unwrap(), *number, "{path}");
                    },
                    CellValue::Bool(flag) => assert_eq!(value, Some(flag.to_string()), "{path}"),
                    CellValue::Formula { formula, .. } => {
                        let stored = prop(file, &path, "formula").unwrap();
                        assert_eq!(stored.trim_start_matches('='), formula, "{path}");
                    },
                    _ => {},
                }
                let again = sheet.cell(cell.row(), cell.column()).unwrap();
                assert_eq!(again.value(), cell.value());
                assert_eq!(
                    sheet
                        .cell_by_coordinate(&cell.coordinate())
                        .unwrap()
                        .value(),
                    cell.value()
                );
            }
        }
        let by_name = WorkbookTrait::worksheet_by_name(&workbook, &names[0]).unwrap();
        assert_eq!(by_name.name(), names[0]);
        assert!(WorkbookTrait::worksheet_by_index(&workbook, names.len()).is_err());
    }

    #[test]
    fn every_table_is_a_worksheet_of_the_workbook_view() {
        let file = read("numbers/chart-font-size-two-sheet.numbers");
        check(&file);
        let File::Numbers(handle) = &file else {
            panic!("a Numbers file")
        };
        let package = handle.numbers().expect("the Numbers package");
        assert_eq!(package.to_bytes().unwrap(), file.to_bytes().unwrap());
    }

    #[test]
    fn formula_cached_values_are_preserved_in_the_leaf_and_workbook_view() {
        let file = read("numbers/formula-budget-native.numbers");
        let workbook = file.workbook().expect("a Numbers workbook view");
        let mut cached_in_view = false;
        for index in 0..WorkbookTrait::worksheet_count(&workbook) {
            let sheet = WorkbookTrait::worksheet_by_index(&workbook, index).unwrap();
            for cell in sheet.cells() {
                let cell = cell.unwrap();
                if let CellValue::Formula {
                    cached_value: Some(_),
                    ..
                } = cell.value()
                {
                    cached_in_view = true;
                }
            }
        }
        assert!(cached_in_view, "the fixture contains a cached formula");

        let File::Numbers(handle) = &file else {
            panic!("a Numbers file")
        };
        let package = handle.numbers().expect("the Numbers package");
        let cached_in_leaf = package
            .sheets()
            .iter()
            .flat_map(|sheet| sheet.tables())
            .flat_map(|table| table.iter_cells().map(move |cell| (table, cell)))
            .find_map(|(table, cell)| {
                matches!(cell.value(), litchi_numbers::cell::Value::Formula(_))
                    .then(|| table.formula_cache(cell.position()))
                    .flatten()
            });
        assert!(
            cached_in_leaf.is_some(),
            "the leaf exposes the formula cache"
        );
    }

    /// A sheet whose name equals another sheet's `"{sheet}: {table}"`
    /// worksheet name: both worksheets stay reachable by a unique name.
    #[test]
    fn colliding_worksheet_names_are_made_unique() {
        use litchi_ops::{Placement, keys, props};

        let file = read("numbers/table-relocation-native.numbers")
            .move_to(
                "/sheet[1]/table[1]",
                Placement::inside("/sheet[2]").unwrap(),
            )
            .unwrap();
        let first_table = prop(&file, "/sheet[2]/table[1]", "name").unwrap();
        let second_table = prop(&file, "/sheet[2]/table[2]", "name").unwrap();
        let sheet = prop(&file, "/sheet[2]", "name").unwrap();
        let collision = format!("{sheet}: {first_table}");
        let file = file
            .set(
                "/sheet[1]",
                props! { keys::sheet::NAME => collision.as_str() },
            )
            .unwrap();
        let file = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
        let workbook = file.workbook().unwrap();
        assert_eq!(
            workbook.worksheet_names().unwrap(),
            [
                collision.clone(),
                format!("{collision} (2)"),
                format!("{sheet}: {second_table}"),
            ]
        );
        // The empty sheet keeps the name; the table's grid takes the suffix.
        let empty = WorkbookTrait::worksheet_by_name(&workbook, &collision).unwrap();
        assert_eq!(empty.row_count(), 0);
        let table =
            WorkbookTrait::worksheet_by_name(&workbook, &format!("{collision} (2)")).unwrap();
        let rows: usize = prop(&file, "/sheet[2]/table[1]", "rowCount")
            .unwrap()
            .parse()
            .unwrap();
        assert_eq!(table.row_count(), rows);
    }

    #[test]
    fn a_sheet_with_several_tables_lends_one_worksheet_per_table() {
        let file = create(FileFormat::Numbers).unwrap();
        let file = file
            .set(
                "/sheet[1]/table[1]/A1",
                props! { keys::cell::VALUE => "first" },
            )
            .unwrap();
        let file = file
            .add(
                "/sheet[1]",
                NewNode::new(ElementKind::Table)
                    .prop(keys::table::NAME, "Data")
                    .prop(keys::table::ROW_COUNT, 3_i64)
                    .prop(keys::table::COLUMN_COUNT, 2_i64),
            )
            .unwrap()
            .into_file();
        let file = file
            .set(
                "/sheet[1]/table[2]/B3",
                props! { keys::cell::VALUE => 7_i64 },
            )
            .unwrap();
        let file = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
        let expected = expected(&file);
        assert_eq!(expected.len(), 2, "{expected:?}");
        assert!(expected[1].0.ends_with(": Data"), "{expected:?}");
        check(&file);

        let workbook = file.workbook().unwrap();
        let data = WorkbookTrait::worksheet_by_name(&workbook, &expected[1].0).unwrap();
        assert_eq!(
            data.cell_value(3, 2).unwrap().as_ref(),
            &CellValue::Float(7.0)
        );
        assert_eq!(data.dimensions(), Some((1, 1, 3, 2)));
        let first = WorkbookTrait::worksheet_by_index(&workbook, 0).unwrap();
        assert_eq!(
            first.cell_by_coordinate("A1").unwrap().value(),
            &CellValue::String("first".to_owned())
        );
    }
}

/// Every fixture of `format` under `test-data/iwork/{dir}` that opens.
fn every(dir: &str, extension: &str) -> Vec<(String, File)> {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(dir);
    let mut files: Vec<_> = std::fs::read_dir(&root)
        .expect("fixture directory")
        .map(|entry| entry.expect("entry").path())
        .filter(|path| path.is_file() && path.extension().is_some_and(|ext| ext == extension))
        .collect();
    files.sort();
    files
        .into_iter()
        .filter_map(|path| {
            let name = path.file_name().unwrap().to_string_lossy().into_owned();
            litchi_ops::open_bytes(std::fs::read(&path).unwrap())
                .ok()
                .map(|file| (name, file))
        })
        .collect()
}

#[cfg(feature = "pages")]
#[test]
fn every_pages_fixture_has_a_document_view_that_agrees_with_the_node_view() {
    let fixtures = every("pages", "pages");
    assert!(fixtures.len() > 20, "{}", fixtures.len());

    let tableless = read("pages/basic.pages");
    let tableless_document = tableless.document().unwrap();
    assert!(tableless_document.tables().unwrap().is_empty());
    assert_eq!(tableless.query("tbl").unwrap().count(), 0);

    for (name, file) in fixtures {
        let document = file
            .document()
            .unwrap_or_else(|error| panic!("{name}: {error:?}"));
        let tables = document.tables();
        let queried = file.query("tbl");
        match tables {
            Ok(tables) => {
                let expected = queried
                    .unwrap_or_else(|error| panic!("{name}: query tables: {error:?}"))
                    .count();
                assert_eq!(tables.len(), expected, "{name}");
                let paragraphs = file
                    .query("p")
                    .unwrap_or_else(|error| panic!("{name}: query paragraphs: {error:?}"))
                    .count();
                assert_eq!(document.paragraph_count().unwrap(), paragraphs, "{name}");
                let elements = document
                    .elements()
                    .unwrap_or_else(|error| panic!("{name}: elements: {error:?}"));
                assert_eq!(elements.len(), paragraphs + expected, "{name}");
            },
            Err(table_error) => {
                let elements_error = document
                    .elements()
                    .expect_err("a malformed table catalog must fail elements");
                let query_error = queried.expect_err("a malformed table catalog must fail query");
                assert_eq!(elements_error.code(), table_error.code(), "{name}");
                assert_eq!(query_error.code(), table_error.code(), "{name}");
            },
        }
    }
}

#[cfg(feature = "keynote")]
#[test]
fn every_keynote_fixture_has_a_presentation_view() {
    let fixtures = every("keynote", "key");
    assert!(fixtures.len() > 20, "{}", fixtures.len());
    for (name, file) in fixtures {
        let presentation = file
            .presentation()
            .unwrap_or_else(|error| panic!("{name}: {error:?}"));
        let slides = presentation
            .slides()
            .unwrap_or_else(|error| panic!("{name}: slides: {error:?}"));
        assert_eq!(slides.len(), file.query("slide").unwrap().count(), "{name}");
        let texts = presentation
            .slide_texts()
            .unwrap_or_else(|error| panic!("{name}: slide texts: {error:?}"));
        assert_eq!(texts.len(), slides.len(), "{name}");
        let mut streamed = Vec::new();
        let options = litchi_core::TextOutputOptions::default()
            .with_empty_objects(true)
            .with_slide_separator("\x0c");
        presentation.write_text_to(&mut streamed, options).unwrap();
        assert_eq!(texts.join("\x0c").as_bytes(), streamed, "{name}");
        for slide in &slides {
            slide.text().unwrap();
        }
    }
}

#[cfg(feature = "numbers")]
#[test]
fn every_numbers_fixture_has_a_workbook_view() {
    use litchi_core::sheet::{WorkbookTrait, Worksheet as _};

    let fixtures = every("numbers", "numbers");
    assert!(fixtures.len() > 20, "{}", fixtures.len());
    for (name, file) in fixtures {
        let workbook = file
            .workbook()
            .unwrap_or_else(|error| panic!("{name}: {error:?}"));
        let names = workbook.worksheet_names().unwrap();
        let mut unique = names.clone();
        unique.sort();
        unique.dedup();
        assert_eq!(unique.len(), names.len(), "{name}: {names:?}");
        for (index, sheet_name) in names.iter().enumerate() {
            let sheet = WorkbookTrait::worksheet_by_index(&workbook, index)
                .unwrap_or_else(|error| panic!("{name}: {error:?}"));
            assert_eq!(sheet.name(), sheet_name);
            for cell in sheet.cells() {
                cell.unwrap_or_else(|error| panic!("{name}: {error:?}"));
            }
            let by_name = WorkbookTrait::worksheet_by_name(&workbook, sheet_name).unwrap();
            assert_eq!(by_name.name(), sheet_name, "{name}");
        }
    }
}
