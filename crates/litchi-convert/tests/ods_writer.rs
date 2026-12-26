//! Compare the cached value and position of every stored Office cell with ODS.
#![cfg(feature = "ods")]

mod common;

use std::collections::{BTreeMap, BTreeSet};
use std::path::Path;

use litchi_convert::{Error, FileFormat, Options, convert};
use litchi_core::metadata::Timestamp;
use litchi_ods::{CellValue, Merge};

#[test]
fn an_omitted_xlsx_cell_style_uses_the_row_then_column_default() {
    use litchi_xlsx::authoring::{
        self,
        model::{Sheet, Workbook, Xf},
    };

    let mut book = Workbook {
        sheets: vec![Sheet::new("Formats")],
        ..Default::default()
    };
    book.styles
        .cell_xfs
        .extend([10, 14].map(|number_format| Xf {
            number_format,
            ..Default::default()
        }));
    let template = authoring::write(&book, &authoring::Options::new()).unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&template, Default::default()).unwrap();
    // The OOXML authoring writer omits XF zero. Use both spellings to
    // distinguish an inherited style from an explicit base-style override.
    let xml = concat!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
        r#"<cols><col min="2" max="2" style="2"/></cols><sheetData>"#,
        r#"<row r="1"><c r="A1"><v>0.5</v></c><c r="B1"><v>45292</v></c></row>"#,
        r#"<row r="2" s="1" customFormat="1"><c r="A2"><v>0.25</v></c><c r="B2"><v>0.5</v></c>"#,
        r#"<c r="C2" s="0"><v>0.5</v></c><c r="D2" s="2"><v>45292</v></c></row>"#,
        r#"<row r="3" customFormat="1"><c r="B3"><v>45292</v></c></row>"#,
        r#"<row r="4" s="1" customFormat="0"><c r="B4"><v>45292</v></c></row>"#,
        "</sheetData></worksheet>",
    );
    package
        .replace_part_payloads(vec![(
            litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap(),
            xml.as_bytes().to_vec(),
        )])
        .unwrap();
    let mut input = Vec::new();
    package.write_to(&mut input).unwrap();
    let converted = convert(&input, FileFormat::Ods, &Options::new()).unwrap();
    let ods = litchi_ods::Package::from_bytes(&converted.output)
        .unwrap()
        .workbook()
        .unwrap();
    let sheet = &ods.sheets()[0];
    for (row, column, expected) in [
        (0, 0, CellValue::Number(0.5)),
        (0, 1, CellValue::Date("2024-01-01".into())),
        (1, 0, CellValue::Percentage(0.25)),
        (1, 1, CellValue::Percentage(0.5)),
        (1, 2, CellValue::Number(0.5)),
        (1, 3, CellValue::Date("2024-01-01".into())),
        (2, 1, CellValue::Number(45292.)),
        (3, 1, CellValue::Date("2024-01-01".into())),
    ] {
        let cell = sheet.cell(row, column).unwrap();
        assert_eq!(cell.value, expected, "row {row}, column {column}");
        assert!(cell.style_name.is_some());
    }
}

fn serial_date(text: &str, date1904: bool) -> f64 {
    let text = if text.contains('T') {
        text.to_owned()
    } else {
        format!("{text}T00:00:00")
    };
    let stamp = Timestamp::parse(&text).unwrap().clock();
    let unix_seconds = stamp.unix_seconds().unwrap() as f64 + f64::from(stamp.nanosecond) / 1e9;
    let days = unix_seconds / 86_400. + if date1904 { 24_107. } else { 25_569. };
    if !date1904 && days < 61. {
        days - 1.
    } else {
        days
    }
}

fn serial_time(text: &str) -> f64 {
    let (h, rest) = text
        .trim_start_matches('-')
        .strip_prefix("PT")
        .unwrap()
        .split_once('H')
        .unwrap();
    let (m, s) = rest.split_once('M').unwrap();
    let seconds = h.parse::<f64>().unwrap() * 3600.
        + m.parse::<f64>().unwrap() * 60.
        + s.trim_end_matches('S').parse::<f64>().unwrap();
    seconds / 86_400. * if text.starts_with('-') { -1. } else { 1. }
}

#[test]
fn office_sheet_values_names_and_merges_survive() {
    let folder =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/microsoft-office/excel");
    for entry in std::fs::read_dir(folder).unwrap() {
        let path = entry.unwrap().path();
        let format = match path.extension().and_then(|s| s.to_str()) {
            Some("xls") => FileFormat::Xls,
            Some("xlsx") => FileFormat::Xlsx,
            Some("xlsb") => FileFormat::Xlsb,
            _ => continue,
        };
        let bytes = std::fs::read(&path).unwrap();
        let converted = convert(&bytes, FileFormat::Ods, &Options::new());
        if path.file_stem().unwrap() == "excel-encrypted" {
            assert!(
                matches!(
                    converted,
                    Err(Error::PasswordRequired
                        | Error::Read {
                            format: FileFormat::Xls,
                            ..
                        })
                ),
                "{}",
                path.display()
            );
            continue;
        }
        let source = common::sheet::book(&bytes, format);
        let converted = converted.unwrap_or_else(|e| panic!("{}: {e:?}", path.display()));
        let package = litchi_ods::Package::from_bytes(&converted.output).unwrap();
        let ods = package.workbook().unwrap();
        assert_eq!(
            source.sheets.len(),
            ods.sheets().len(),
            "{}",
            path.display()
        );
        for (original, target) in source.sheets.iter().zip(ods.sheets()) {
            let context = format!("{} / {}", path.display(), original.name);
            assert_eq!(original.name, target.name, "{context}");
            let mut merges = BTreeSet::new();
            let mut actual = BTreeMap::new();
            let mut row = 0;
            for r in &target.rows {
                let mut col = 0;
                for c in &r.cells {
                    if let Merge::Span { rows, columns } = c.merge {
                        merges.insert((
                            row,
                            col,
                            row + rows.get() as u32 - 1,
                            col + columns.get() as u32 - 1,
                        ));
                    }
                    if !matches!(c.value, CellValue::Empty) {
                        for y in row..row + r.repeat() as u32 {
                            for x in col..col + c.repeat() as u32 {
                                let expected = original
                                    .cells
                                    .get(&(y, x))
                                    .map(|c| c.value.as_str())
                                    .unwrap_or("");
                                let value = match &c.value {
                                    CellValue::Text(text)
                                        if c.formula.is_some() && expected.starts_with('#') =>
                                    {
                                        text.clone()
                                    },
                                    CellValue::Text(text) => format!("s:{text}"),
                                    CellValue::Number(n)
                                    | CellValue::Percentage(n)
                                    | CellValue::Currency { value: n, .. } => n.to_string(),
                                    CellValue::Boolean(b) => {
                                        if *b { "TRUE" } else { "FALSE" }.to_owned()
                                    },
                                    CellValue::Date(date) if expected.starts_with("d:") => {
                                        format!("d:{date}")
                                    },
                                    CellValue::Date(date) => {
                                        serial_date(date, source.date1904).to_string()
                                    },
                                    CellValue::Time(time) => serial_time(time).to_string(),
                                    other => panic!("{context}: {other:?}"),
                                };
                                assert_eq!(expected, value, "{context} ({y},{x})");
                                actual.insert((y, x), value);
                            }
                        }
                    }
                    col += c.repeat() as u32;
                }
                row += r.repeat() as u32;
            }
            let expected: BTreeMap<_, _> = original
                .cells
                .iter()
                .filter(|(_, c)| !c.value.is_empty())
                .map(|(at, c)| (*at, c.value.clone()))
                .collect();
            assert_eq!(expected, actual, "{context}");
            assert_eq!(original.merges, merges, "{context}");
        }
    }
}

#[test]
fn unrepresented_office_features_are_reported() {
    use litchi_convert::Category::*;
    let folder =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/microsoft-office/excel");
    for (file, categories) in [
        (
            "excel-pivot-controls.xlsx",
            &[Pivots, Charts, Sparklines][..],
        ),
        (
            "excel-pivot-controls.xlsb",
            &[Pivots, Charts, Sparklines][..],
        ),
        ("excel-pivot-controls.xls", &[Pivots][..]),
        ("excel-links-objects.xlsx", &[Images, ExternalLinks][..]),
        ("excel-interaction-print.xlsx", &[DataValidation][..]),
        (
            "excel-conditional-drawings.xlsx",
            &[Images, ConditionalFormatting][..],
        ),
    ] {
        let bytes = std::fs::read(folder.join(file)).unwrap();
        let report = convert(&bytes, FileFormat::Ods, &Options::new())
            .unwrap()
            .report;
        for cat in categories {
            assert!(
                report.findings().iter().any(|f| f.category == *cat),
                "{file}: {cat:?}"
            );
        }
    }
}

#[test]
fn binary_external_references_keep_their_caches_and_local_dependents() {
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-links-objects.xlsb");
    let converted = convert(bytes, FileFormat::Ods, &Options::new()).unwrap();
    let reopened = litchi_ods::Package::from_bytes(&converted.output)
        .unwrap()
        .workbook()
        .unwrap();
    let sheet = &reopened.sheets()[0];
    for (row, expected) in [(1, 49.75), (2, 14.)] {
        let cell = sheet.cell(row, 1).unwrap();
        assert_eq!(cell.value, CellValue::Number(expected));
        assert!(cell.formula.is_none());
        assert!(converted.report.findings().iter().any(|f| f.reason
            == litchi_convert::Reason::ReferenceNotTranslatable
            && f.location
                == litchi_convert::Location::Cell {
                    sheet: 0,
                    row: row as u32,
                    column: 1
                }));
    }
    let dependent = sheet.cell(3, 1).unwrap();
    assert_eq!(dependent.formula.as_deref(), Some("of:=[.B2]+[.B3]"));
    assert_eq!(dependent.value, CellValue::Number(63.75));
}

#[test]
fn excel_macro_sheet_loses_its_kind_at_its_own_tab_position() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/excel/excel-legacy-sheets.xls");
    let converted = convert(bytes, FileFormat::Ods, &Options::new()).unwrap();
    let kinds: Vec<_> = converted
        .report
        .findings()
        .iter()
        .filter(|f| f.category == litchi_convert::Category::SheetKinds)
        .collect();
    assert_eq!(kinds.len(), 1);
    assert_eq!(
        kinds[0].location,
        litchi_convert::Location::Sheet { sheet: 0 }
    );
    assert_eq!(kinds[0].severity, litchi_convert::Severity::Dropped);
    let workbook = litchi_ods::Package::from_bytes(&converted.output)
        .unwrap()
        .workbook()
        .unwrap();
    assert_eq!(workbook.sheets()[0].name, "Macro_016");
}

#[test]
fn package_fallbacks_do_not_duplicate_reader_or_writer_findings() {
    use litchi_convert::{Category, Location, Severity};
    let folder =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/microsoft-office/excel");
    for (file, category, location) in [
        (
            "excel-chart-families.xlsx",
            Category::Charts,
            Location::Sheet { sheet: 0 },
        ),
        (
            "excel-interaction-print.xlsb",
            Category::DataValidation,
            Location::Sheet { sheet: 0 },
        ),
        (
            "excel-links-objects.xlsx",
            Category::ExternalLinks,
            Location::Document,
        ),
    ] {
        let bytes = std::fs::read(folder.join(file)).unwrap();
        let report = convert(&bytes, FileFormat::Ods, &Options::new())
            .unwrap()
            .report;
        let found: Vec<_> = report
            .findings()
            .iter()
            .filter(|f| f.severity == Severity::Dropped && f.category == category)
            .map(|f| f.location)
            .collect();
        if category == Category::Charts {
            assert!(
                found
                    .iter()
                    .all(|loc| matches!(loc, Location::Sheet { .. }))
                    && !found.is_empty(),
                "{file}: {found:?}"
            );
        } else {
            assert_eq!(found, vec![location], "{file}");
        }
    }
}

#[test]
fn builtin_criteria_does_not_replace_the_user_defined_name() {
    let input = include_bytes!("../../../test-data/biff8/builtin-and-user-name.xls");
    let converted = convert(input, FileFormat::Ods, &Options::new()).unwrap();
    let workbook = litchi_ods::Package::from_bytes(&converted.output)
        .unwrap()
        .workbook()
        .unwrap();
    let mut criteria = workbook.expressions().filter(|n| n.name == "Criteria");
    let user = criteria.next().unwrap();
    assert_eq!(user.scope.sheet_name(), Some("Data"));
    assert_eq!(user.expression, "of:=30");
    assert!(criteria.next().is_none());
    assert!(
        converted
            .report
            .findings()
            .contains(&litchi_convert::Finding::dropped(
                litchi_convert::Category::DefinedNames,
                litchi_convert::Location::DefinedName { index: 0 },
                litchi_convert::Reason::NotRepresentable,
            ))
    );
}

// Replace the two BIFF Lbl records in this workbook, keeping both sheet
// offsets current when a test adds more declarations.
fn criteria_workbook(project: impl FnOnce(Vec<u8>, Vec<u8>) -> Vec<Vec<u8>>) -> Vec<u8> {
    use std::io::Cursor;

    let input = include_bytes!("../../../test-data/biff8/builtin-and-user-name.xls");
    let mut source =
        litchi_cfb::OleFile::open(Cursor::new(input.as_slice()), Default::default()).unwrap();
    let mut stream = source.open_stream(&["Workbook"]).unwrap();
    let mut offsets = Vec::new();
    let mut names = Vec::new();
    let mut start = 0;
    while names.len() < 2 {
        let id = u16::from_le_bytes(stream[start..start + 2].try_into().unwrap());
        let length = u16::from_le_bytes(stream[start + 2..start + 4].try_into().unwrap()) as usize;
        let end = start + 4 + length;
        match id {
            0x85 => offsets.push(start + 4),
            0x18 => names.push(start..end),
            _ => {},
        }
        start = end;
    }
    assert_eq!(names[0].end, names[1].start);
    let replacement = project(
        stream[names[0].clone()].to_vec(),
        stream[names[1].clone()].to_vec(),
    )
    .concat();
    let span = names[0].start..names[1].end;
    let extra = u32::try_from(replacement.len() - span.len()).unwrap();
    for offset in offsets {
        let bytes = &mut stream[offset..offset + 4];
        let value = u32::from_le_bytes(bytes.try_into().unwrap());
        bytes.copy_from_slice(&(value + extra).to_le_bytes());
    }
    stream.splice(span, replacement);
    let mut writer = litchi_cfb::writer::OleWriter::new();
    writer.create_stream_owned(&["Workbook"], stream).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

#[test]
fn case_distinct_criteria_names_survive_both_scopes_and_orders() {
    for global in [false, true] {
        for reverse in [false, true] {
            let input = criteria_workbook(|mut builtin, mut user| {
                user[19] = b'c';
                if global {
                    builtin[12] = 0;
                    user[12] = 0;
                }
                if reverse {
                    vec![user, builtin]
                } else {
                    vec![builtin, user]
                }
            });
            let converted = convert(&input, FileFormat::Ods, &Options::new()).unwrap();
            let workbook = litchi_ods::Package::from_bytes(&converted.output)
                .unwrap()
                .workbook()
                .unwrap();
            let scope = (!global).then_some("Data");
            assert!(
                workbook
                    .ranges()
                    .any(|n| n.name == "Criteria" && n.scope.sheet_name() == scope)
            );
            assert!(
                workbook
                    .expressions()
                    .any(|n| n.name == "criteria" && n.scope.sheet_name() == scope)
            );
        }
    }
}

#[test]
fn name_findings_identify_source_declarations_after_aliases_and_omissions() {
    use litchi_convert::{Category, Location, Reason};
    for omitted in [false, true] {
        let input = criteria_workbook(|builtin, user| {
            let mut records = Vec::new();
            if omitted {
                // A declaration without formula tokens is omitted by the XLS reader.
                let mut empty = user[..19].to_vec();
                empty.extend_from_slice(b"NoBodyXY");
                empty[2] = (empty.len() - 4) as u8;
                empty[8] = 0;
                records.push(empty);
            }
            records.extend([builtin.clone(), user.clone()]);
            let (mut global, mut range) = (user, builtin);
            global[12] = 0;
            range[12] = 0;
            records.extend([global, range]);
            records
        });
        let converted = convert(&input, FileFormat::Ods, &Options::new()).unwrap();
        let mut collisions = Vec::new();
        let first = usize::from(omitted);
        for finding in converted.report.findings() {
            if let Location::DefinedName { index } = finding.location {
                assert!(index < first + 4, "{finding:?}");
                if finding.category == Category::DefinedNames
                    && finding.reason == Reason::NotRepresentable
                {
                    collisions.push(index);
                }
            }
        }
        collisions.sort_unstable();
        assert_eq!(collisions, [first, first + 3]);
    }
}
