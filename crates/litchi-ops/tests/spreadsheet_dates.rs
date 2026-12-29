//! Typed dates use the addressed cell's number format and workbook epoch.
#![cfg(all(feature = "xlsx", feature = "xlsb", feature = "xls", feature = "ods"))]
use litchi_core::FileFormat::{Ods, Xls, Xlsb, Xlsx};
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props, create, import::Options, open_bytes};

const A: &str = "/Sheet1/A1";
const B: &str = "/Sheet1/B1";
const C: &str = "/Sheet1/C1";

fn read(book: &File, path: &str, key: &str) -> String {
    let cell = book.get(path).unwrap();
    let view = cell.view();
    if key == "text" {
        return view.text().unwrap().unwrap().into_owned();
    }
    view.format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
        .unwrap_or_default()
}

fn typed(value: &str) -> Props<'_> {
    Props::from_wire([("value", value), ("type", "date")])
}

#[test]
fn each_cell_uses_its_own_original_format() {
    for format in [Xlsx, Xlsb, Xls] {
        let file = create(format)
            .unwrap()
            .set(
                A,
                Props::from_wire([("value", "old"), ("numberformat", "0.00")]),
            )
            .unwrap()
            .set(
                C,
                Props::from_wire([("value", "old"), ("numberformat", "dd/mm/yyyy")]),
            )
            .unwrap();
        let before = file.to_bytes().unwrap();
        let edit = file
            .edit(|tx| tx.set("/Sheet1/A1:C1", typed("2024-03-05")))
            .unwrap();
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let book = open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        for (at, code) in [(A, "0.00"), (B, "yyyy-mm-dd"), (C, "dd/mm/yyyy")] {
            assert_eq!(read(&book, at, "numberformat"), code, "{format:?} {at}");
        }
        assert_eq!(read(&book, B, "display"), "2024-03-05");
        for order in [false, true] {
            let mut pairs = [
                ("value", "2024-03-05"),
                ("type", "date"),
                ("numberformat", "0.00"),
            ];
            if order {
                pairs.reverse();
            }
            let changed = book.set(B, Props::from_wire(pairs)).unwrap();
            assert_eq!(read(&changed, B, "numberformat"), "0.00");
            assert_eq!(
                changed
                    .set(B, typed("2024-03-05"))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                changed.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn iso_values_survive_add_batch_replay_and_repeat() {
    for format in [Xlsx, Xlsb, Xls, Ods] {
        let fresh = create(format).unwrap();
        let mut book = fresh
            .add(
                "/Sheet1",
                NewNode::wire("cell")
                    .prop(Key::wire("ref"), "A1")
                    .prop(Key::wire("type"), "date")
                    .prop(Key::wire("value"), "2024-03-05"),
            )
            .unwrap()
            .file;
        for (at, value) in [(B, "2024-03-05T12:30:00.125"), (C, "12:30:00")] {
            book = book
                .set(at, typed(value))
                .unwrap_or_else(|e| panic!("{format:?} {at} {e}"));
        }
        let book = open_bytes(book.to_bytes().unwrap()).unwrap();
        assert_eq!(read(&book, A, "numberformat"), "yyyy-mm-dd", "{format:?}");
        assert_eq!(
            read(&book, B, "numberformat"),
            "yyyy-mm-dd hh:mm:ss",
            "{format:?}"
        );
        assert_eq!(read(&book, C, "numberformat"), "hh:mm:ss", "{format:?}");
        if format == Xlsx {
            assert_eq!(read(&book, A, "text"), "2024-03-05");
            assert_eq!(read(&book, A, "type"), "Date");
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let dump = book.dump().unwrap();
            let copy = fresh.batch(dump.items(), mode).unwrap();
            for path in [A, B, C] {
                for key in ["text", "type", "numberformat"] {
                    assert_eq!(
                        read(copy.file(), path, key),
                        read(&book, path, key),
                        "{format:?} {path} {key}"
                    );
                }
            }
        }
        let error = book
            .set(
                A,
                Props::from_wire([("Type", "date"), ("value", "2024-02-30")]),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("Type"));
    }
}

#[test]
fn serials_use_the_workbook_calendar() {
    for (epoch, iso, serial) in [
        (false, "1900-02-28", 59.0),
        (false, "1900-03-01", 61.0),
        (true, "1904-01-01", 0.0),
        (true, "2024-03-05T12:00:00.125", 43894.5 + 0.125 / 86400.0),
    ] {
        let mut book = create(Xlsb).unwrap();
        if epoch {
            book = book
                .set("/", Props::from_wire([("workbook.date1904", true)]))
                .unwrap();
        }
        let book = book.set(A, typed(iso)).unwrap();
        assert_eq!(read(&book, A, "text").parse::<f64>().unwrap(), serial);
    }
}

#[test]
fn import_keeps_the_destination_format() {
    for format in [Xlsx, Xlsb, Ods] {
        let book = create(format)
            .unwrap()
            .set(A, Props::from_wire([("numberformat", "0.00")]))
            .unwrap();
        let commit = book
            .import(
                "/Sheet1",
                b"2024-03-05,2024-03-05T00:00:00",
                &Options::csv(),
            )
            .unwrap();
        assert_eq!(read(commit.file(), A, "numberformat"), "0.00");
        assert_eq!(
            read(commit.file(), B, "numberformat"),
            "yyyy-mm-dd hh:mm:ss"
        );
    }
}

#[test]
fn retype_uses_each_stored_value() {
    for format in [Xlsx, Xlsb, Xls] {
        let book = create(format)
            .unwrap()
            .edit(|tx| {
                for (at, text) in [
                    (A, "2024-03-05"),
                    (B, "00:00:00"),
                    (C, "2024-03-05T00:00:00"),
                ] {
                    tx.set(at, Props::from_wire([("value", text)]))?;
                }
                Ok(())
            })
            .unwrap()
            .into_file();
        let book = book
            .set("/Sheet1/A1:C1", Props::from_wire([("type", "date")]))
            .unwrap();
        for (at, code) in [
            (A, "yyyy-mm-dd"),
            (B, "hh:mm:ss"),
            (C, "yyyy-mm-dd hh:mm:ss"),
        ] {
            assert_eq!(read(&book, at, "numberformat"), code, "{format:?} {at}");
        }
    }
}

#[test]
fn staged_dates_and_pivot_members_follow_the_workbook_calendar() {
    let commands = br#"[
        {"command":"set","path":"/","props":{"workbook.date1904":true}},
        {"command":"set","path":"/Sheet1/A1","props":{"value":"When"}},
        {"command":"set","path":"/Sheet1/B1","props":{"value":"Count"}},
        {"command":"set","path":"/Sheet1/A2","props":{"type":"date","value":"2024-03-05"}},
        {"command":"set","path":"/Sheet1/B2","props":{"value":3}},
        {"command":"set","path":"/Sheet1/A3","props":{"value":"2024-03-06","type":"date"}},
        {"command":"set","path":"/Sheet1/B3","props":{"value":5}},
        {"command":"set","path":"/Sheet1/A2","props":{"type":"date","value":"2024-03-07"}},
        {"command":"set","path":"/Sheet1/A2","props":{"type":"date","value":"2024-03-05"}},
        {"command":"add","parent":"/Sheet1","type":"pivot","props":{"source":"A1:B3","rows":"When","values":"Count:sum","position":"E3"}}
    ]"#;
    let items = litchi_ops::batch::from_bytes(commands, &Default::default()).unwrap();
    for format in [Xlsx, Xlsb] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = create(format).unwrap().batch(&items, mode).unwrap();
            let file = open_bytes(edit.file().to_bytes().unwrap()).unwrap();
            if format == Xlsb {
                // The cached-value view of a sheet with pivots omits styles.
                let package =
                    litchi_xlsb::Package::from_bytes(&edit.file().to_bytes().unwrap()).unwrap();
                let grid = package.workbook().unwrap().grid(0usize).unwrap().unwrap();
                let source = grid.cell_at("A2").unwrap().unwrap().style_id();
                assert_ne!(source, 0);
                assert_eq!(grid.cell_at("E4").unwrap().unwrap().style_id(), source);
            } else {
                for at in ["/Sheet1/A2", "/Sheet1/E4"] {
                    assert_eq!(read(&file, at, "display"), "2024-03-05", "{format:?} {at}");
                }
            }
            assert_eq!(read(&file, "/Sheet1/E4", "text"), "43894");
        }
    }
}

#[test]
fn excel_reads_pre_epoch_dates_as_text() {
    for (epoch, iso) in [(false, "1899-12-30"), (true, "1903-12-31T23:59:59")] {
        let file = create(Xlsx)
            .unwrap()
            .set("/", Props::from_wire([("workbook.date1904", epoch)]))
            .unwrap();
        let book = file.set(A, typed(iso)).unwrap();
        assert_eq!(read(&book, A, "text"), iso);
        assert_eq!(read(&book, A, "type"), "SharedString");
        assert_eq!(
            book.set(A, typed(iso)).unwrap().to_bytes().unwrap(),
            book.to_bytes().unwrap()
        );
    }
}

#[test]
fn ods_dates_keep_a_numeric_override_and_other_cell_properties() {
    let book = create(Ods)
        .unwrap()
        .set(
            A,
            Props::from_wire([("value", "label"), ("font.bold", "true")]),
        )
        .unwrap()
        .set(
            B,
            Props::from_wire([("value", "label"), ("numberformat", "0.00")]),
        )
        .unwrap()
        .set("/Sheet1/A1:B1", typed("2024-03-05"))
        .unwrap();
    let book = open_bytes(book.to_bytes().unwrap()).unwrap();
    assert_eq!(read(&book, A, "numberformat"), "yyyy-mm-dd");
    assert_eq!(read(&book, A, "font.bold"), "true");
    assert_eq!(read(&book, B, "numberformat"), "0.00");
    for reversed in [false, true] {
        let mut pairs = [
            ("type", "date"),
            ("value", "14:25:00"),
            ("numberformat", "0.00"),
        ];
        if reversed {
            pairs.reverse();
        }
        let book = book.set(C, Props::from_wire(pairs)).unwrap();
        assert_eq!(read(&book, C, "numberformat"), "0.00");
        assert_eq!(
            book.set(C, typed("14:25:00")).unwrap().to_bytes().unwrap(),
            book.to_bytes().unwrap()
        );
    }
}

#[test]
fn pre_epoch_xls_dates_leave_the_other_properties_in_warning_mode() {
    use litchi_ops::batch::{BatchItem, Options as BatchOptions, Unsupported};
    let file = create(Xls).unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some(A.into());
    item.props = Some(Props::from_wire([
        ("value", "1899-12-31"),
        ("TyPe", "date"),
        ("numberformat", "0.00"),
    ]));
    assert_eq!(
        file.apply(&item).unwrap_err().code(),
        Code::UnsupportedProperty
    );
    let edit = file
        .apply_with(&item, &BatchOptions::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(edit.value().warnings[0].property_wire(), Some("TyPe"));
    assert_eq!(read(edit.file(), A, "text"), "1899-12-31");
    assert_eq!(read(edit.file(), A, "numberformat"), "0.00");
}

#[test]
fn padded_iso_dates_and_clocks_are_written_to_all_spreadsheets() {
    for fmt in [Xlsx, Xlsb, Xls, Ods] {
        let file = create(fmt).unwrap();
        for (at, raw, iso) in [
            (A, "2024-3-5", "2024-03-05"),
            (B, "2024-3-5T4:05:06.125", "2024-03-05T04:05:06.125"),
            (C, "4:30:15", "04:30:15"),
        ] {
            let expected = file.set(at, typed(iso)).unwrap();
            let actual = file
                .set(at, typed(raw))
                .unwrap_or_else(|e| panic!("{fmt:?} {raw} {e}"));
            assert_eq!(
                read(&actual, at, "text"),
                read(&expected, at, "text"),
                "{fmt:?} {raw}"
            );
            assert_eq!(
                read(&actual, at, "numberformat"),
                read(&expected, at, "numberformat")
            );
            assert_eq!(
                actual.set(at, typed(raw)).unwrap().to_bytes().unwrap(),
                actual.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn xlsx_never_writes_invalid_clock_components() {
    let file = create(Xlsx).unwrap();
    for bad in [
        "2024-03-05T14:30:60",
        "2024-03-05T14:30:60.125",
        "2024-02-30T01:23:00",
    ] {
        let e = file
            .set(A, Props::from_wire([("TyPe", "date"), ("value", bad)]))
            .unwrap_err();
        assert_eq!(e.code(), Code::InvalidValue);
        assert_eq!(e.property_wire(), Some("TyPe"));
    }
}

#[test]
fn xlsx_keeps_utc_but_does_not_author_numeric_zone_offsets() {
    let utc = "2024-03-05T14:30:15Z";
    let offset = "2024-03-05T14:30:15+02:00";
    let file = create(Xlsx).unwrap().set(A, typed(utc)).unwrap();
    assert_eq!(read(&file, A, "text"), utc);
    let error = file
        .set(B, Props::from_wire([("value", offset), ("TyPe", "date")]))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("TyPe"));
    assert!(error.message().contains("local time"), "{error}");
    let file = file
        .import(
            B,
            format!("{offset},2024-03-05T14:30:60,2024-3-5").as_bytes(),
            &Options::csv(),
        )
        .unwrap()
        .into_file();
    assert_eq!(read(&file, B, "text"), offset);
    assert_eq!(read(&file, C, "text"), "2024-03-05T14:30:60");
    assert_eq!(read(&file, "/Sheet1/D1", "text"), "45356");
}

#[test]
fn negative_serials_do_not_gain_an_unusable_date_display() {
    for fmt in [Xlsx, Xlsb] {
        let file = create(fmt)
            .unwrap()
            .set(
                A,
                Props::new()
                    .with(Key::wire("value"), -1)
                    .with(Key::wire("type"), "date"),
            )
            .unwrap();
        assert_eq!(read(&file, A, "display"), "-1", "{fmt:?}");
    }
}

#[test]
fn last_millisecond_does_not_round_into_the_next_year() {
    for format in [Xlsx, Xlsb, Xls] {
        let iso = "9999-12-31T23:59:59.999";
        let file = create(format).unwrap().set(A, typed(iso)).unwrap();
        assert_eq!(
            read(&file, A, "display"),
            "9999-12-31 23:59:59.999",
            "{format:?}"
        );
    }
}

#[test]
fn a_time_set_after_a_date_keeps_the_first_format() {
    for fmt in [Xlsx, Xlsb, Xls, Ods] {
        let file = create(fmt)
            .unwrap()
            .set(A, typed("2024-03-05"))
            .unwrap()
            .set(A, typed("14:30:15"))
            .unwrap();
        assert_eq!(read(&file, A, "numberformat"), "yyyy-mm-dd");
        let changed = file
            .set(
                A,
                Props::from_wire([
                    ("numberformat", "hh:mm:ss"),
                    ("value", "14:30:15"),
                    ("type", "date"),
                ]),
            )
            .unwrap();
        assert_eq!(read(&changed, A, "numberformat"), "hh:mm:ss");
    }
}

#[test]
fn xlsx_new_dates_prefer_a_formatted_row_to_the_column() {
    use litchi_opc::{OpcPackage, PackURI};
    let file = create(Xlsx)
        .unwrap()
        .set("/Sheet1/E1", Props::from_wire([("numberformat", "0.00")]))
        .unwrap()
        .set(
            "/Sheet1/F1",
            Props::from_wire([("numberformat", "dd/mm/yyyy")]),
        )
        .unwrap();
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = package
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob())
        .unwrap()
        .replace(
            "<sheetData>",
            r#"<cols><col min="1" max="1" style="1" width="20"/></cols><sheetData>"#,
        )
        .replace(
            "</sheetData>",
            r#"<row r="2" s="2" customFormat="1"/></sheetData>"#,
        );
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    let file = open_bytes(bytes).unwrap();
    let edited = file
        .edit(|tx| {
            tx.set(A, typed("2024-03-05"))?;
            tx.set("/Sheet1/A2", typed("2024-03-05"))?;
            tx.set(
                "/Sheet1/B2",
                Props::from_wire([
                    ("numberformat", "yyyy-mm-dd"),
                    ("type", "date"),
                    ("value", "2024-03-05"),
                ]),
            )
        })
        .unwrap()
        .into_file();
    assert_eq!(read(&edited, A, "numberformat"), "0.00");
    assert_eq!(read(&edited, "/Sheet1/A2", "numberformat"), "dd/mm/yyyy");
    assert_eq!(read(&edited, "/Sheet1/B2", "numberformat"), "yyyy-mm-dd");
    let imported = file
        .import(A, b"2024-03-05\n2024-03-06", &Options::csv())
        .unwrap();
    assert_eq!(read(imported.file(), A, "numberformat"), "0.00");
    assert_eq!(
        read(imported.file(), "/Sheet1/A2", "numberformat"),
        "dd/mm/yyyy"
    );
}

#[test]
fn new_dates_inherit_the_column_number_format() {
    for fmt in [Xlsb, Xls] {
        let file = create(fmt)
            .unwrap()
            .set(
                "/Sheet1/column[1]",
                Props::from_wire([("numberformat", "0.00")]),
            )
            .unwrap();
        let added = file
            .add(
                "/Sheet1",
                NewNode::wire("cell")
                    .prop(Key::wire("ref"), "A1")
                    .prop(Key::wire("type"), "date")
                    .prop(Key::wire("value"), "2024-03-05"),
            )
            .unwrap();
        assert_eq!(read(&added.file, A, "numberformat"), "0.00", "{fmt:?} add");
        if fmt == Xlsb {
            let imported = file.import(A, b"2024-03-05", &Options::csv()).unwrap();
            assert_eq!(read(imported.file(), A, "numberformat"), "0.00");
        }
        let file = file.set("/Sheet1/A1:B1", typed("2024-03-05")).unwrap();
        assert_eq!(read(&file, A, "numberformat"), "0.00", "{fmt:?}");
        assert_eq!(read(&file, B, "numberformat"), "yyyy-mm-dd");
    }
}

#[test]
fn xlsx_normalizes_space_padded_numbers_and_utc_designators() {
    let file = create(Xlsx).unwrap();
    for (raw, expected) in [
        ("2024- 3- 5", "2024-03-05"),
        ("2024-03-05T 1:02:03", "2024-03-05T01:02:03"),
        ("2024-03-05t14:30:15z", "2024-03-05T14:30:15Z"),
    ] {
        let written = file.set(A, typed(raw)).unwrap();
        assert_eq!(read(&written, A, "text"), expected);
    }
}

fn legacy_xlsx_date(raw: &str, sheets: usize) -> File {
    use litchi_opc::{OpcPackage, PackURI};
    let mut file = create(Xlsx).unwrap();
    for i in 2..=sheets {
        file = file
            .add(
                "/",
                NewNode::wire("sheet").prop(Key::wire("name"), format!("Tab{i}")),
            )
            .unwrap()
            .file;
    }
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    for index in (1..=sheets).step_by(2) {
        let part = package
            .get_part_mut(&PackURI::new(format!("/xl/worksheets/sheet{index}.xml")).unwrap())
            .unwrap();
        part.set_blob(format!(r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="d"><v>{raw}</v></c></row></sheetData></worksheet>"#).into_bytes());
    }
    open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap()
}

#[test]
fn xlsx_date_warnings_name_the_first_last_and_only_sheet() {
    for count in [1, 3] {
        let file = legacy_xlsx_date("2024-03-05T14:30:60", count);
        let dump = file.dump().unwrap();
        let warnings: Vec<_> = dump
            .warnings()
            .iter()
            .map(|w| w.message())
            .filter(|s| s.contains("XLSX date types"))
            .collect();
        assert_eq!(warnings.len(), count.div_ceil(2));
        assert!(warnings[0].ends_with("/sheet[1]"));
        if count == 3 {
            assert!(warnings[1].ends_with("/sheet[3]"));
        }
    }
}

#[test]
fn ods_date_warning_names_the_affected_sheet() {
    let flat = br#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version="1.3">
        <office:body><office:spreadsheet><table:table table:name="Data">
        <table:table-row><table:table-cell office:value-type="date" office:date-value="2024-03-05">
        <text:p>5 March</text:p></table:table-cell></table:table-row></table:table>
        <table:table table:name="Next"><table:table-row/></table:table>
        </office:spreadsheet></office:body></office:document>"#;
    let dump = open_bytes(flat.to_vec()).unwrap().dump().unwrap();
    let warnings: Vec<_> = dump
        .warnings()
        .iter()
        .map(|w| w.message())
        .filter(|s| s.contains("ODS date or time types"))
        .collect();
    assert_eq!(warnings.len(), 1);
    assert!(warnings[0].ends_with("/sheet[1]"), "{warnings:?}");
}

#[test]
fn space_padded_date_has_no_clock() {
    for (raw, expected) in [
        ("2024- 3- 5", "yyyy-mm-dd"),
        ("2024- 3- 5 4:05:06", "yyyy-mm-dd hh:mm:ss"),
    ] {
        let file = create(Xlsx).unwrap().set(A, typed(raw)).unwrap();
        assert_eq!(read(&file, A, "numberformat"), expected);
    }
}

#[test]
fn retyping_existing_iso_dates_checks_their_spelling() {
    let file = legacy_xlsx_date("2024-3-5", 1);
    let retype = || Props::from_wire([("TyPe", "date")]);
    let edited = file.set(A, retype()).unwrap();
    let bytes = edited.to_bytes().unwrap();
    assert_eq!(
        read(&open_bytes(bytes.clone()).unwrap(), A, "text"),
        "2024-03-05"
    );
    assert_eq!(edited.set(A, retype()).unwrap().to_bytes().unwrap(), bytes);
    for (raw, code) in [
        ("2024-03-05T14:30:60", Code::InvalidValue),
        ("2024-03-05T14:30:15+02:00", Code::UnsupportedProperty),
    ] {
        let err = legacy_xlsx_date(raw, 1).set(A, retype()).unwrap_err();
        assert_eq!(err.code(), code);
        assert_eq!(err.property_wire(), Some("TyPe"));
    }
}
