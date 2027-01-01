//! Workbook properties spanning more than one XLS substream.
#![cfg(feature = "xls")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, Props, create, open_bytes, props};

fn value(file: &File, key: &str) -> Option<String> {
    file.root()
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|entry| entry.key() == key)
        .map(|entry| entry.value().to_string())
}

fn book() -> File {
    let mut builder = litchi_xls::Builder::new();
    builder.add_worksheet("North").unwrap();
    builder.add_worksheet("South").unwrap();
    open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap()
}

#[test]
fn settings_and_document_summary_reopen_undo_and_replay() {
    let file = book()
        .set("/North", props! { Key::wire("printArea") => "A1:B2" })
        .unwrap();
    let settings = props! {
        Key::wire("calcmode") => "manual",
        Key::wire("iterate") => true,
        Key::wire("calc.iterateCount") => 321,
        Key::wire("calc.iterateDelta") => 0.125,
        Key::wire("calc.fullPrecision") => false,
        Key::wire("activeTab") => 1,
        Key::wire("showobjects") => "placeholders",
        Key::wire("lockstructure") => true,
        Key::wire("lockwindows") => true,
    };
    let summary = props! {
        Key::wire("extended.company") => "Northwind",
        Key::wire("extended.manager") => "王",
    };
    let change = file
        .edit(|tx| {
            tx.set("/", settings.clone())?;
            tx.set("/", summary.clone())
        })
        .unwrap();
    assert_eq!(
        change
            .patch()
            .inverse()
            .apply(change.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let bytes = change.file().to_bytes().unwrap();
    let reopened = open_bytes(bytes.clone()).unwrap();
    for props in [settings.to_vec(), summary.to_vec()] {
        assert_eq!(reopened.set("/", props).unwrap().to_bytes().unwrap(), bytes);
    }
    let dump = reopened.dump().unwrap();
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for f in [&reopened, replay.file()] {
        assert!(
            f.get("/North")
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "printArea" && p.value().to_string() == "A1:B2")
        );
        for (key, expected) in [
            ("calc.mode", "manual"),
            ("calc.iterate", "true"),
            ("calc.iterateCount", "321"),
            ("calc.iterateDelta", "0.125"),
            ("calc.fullPrecision", "false"),
            ("activeTab", "1"),
            ("workbook.showObjects", "placeholders"),
            ("workbook.lockStructure", "true"),
            ("workbook.lockWindows", "true"),
            ("extended.company", "Northwind"),
            ("extended.manager", "王"),
        ] {
            assert_eq!(value(f, key).as_deref(), Some(expected), "{key}");
        }
    }
}

#[test]
fn appended_tab_inherits_calculation_and_noop_keeps_add() {
    let change =
        props! {Key::wire("calc.mode") => "autoExceptTables", Key::wire("calc.iterateCount") => 7};
    let edited = book()
        .edit(|tx| {
            tx.set("/", change.clone())?;
            tx.add("/", NewNode::wire("sheet").prop(Key::wire("name"), "West"))?;
            tx.set("/", change)
        })
        .unwrap();
    let f = edited.file();
    assert!(f.get("/West").is_ok());
    assert_eq!(value(f, "calc.mode").as_deref(), Some("autoExceptTables"));
    assert_eq!(value(f, "calc.iterateCount").as_deref(), Some("7"));
}

#[test]
fn conflicts_and_invalid_settings_are_atomic() {
    let file = book()
        .set("/South", props! {Key::wire("hidden") => true})
        .unwrap();
    let bytes = file.to_bytes().unwrap();
    for (k, v) in [
        ("calcmode", "manual"),
        ("CALC.MODE", "manual"),
        ("activeTab", "1"),
        ("activeTab", "2"),
        ("calc.iterateCount", "32768"),
        ("calc.iterateDelta", "-0.1"),
        ("workbook.dateCompatibility", "false"),
    ] {
        for reverse in [false, true] {
            let mut p = Props::new();
            let mut items = [("calc.mode", "manual"), (k, v)];
            if reverse {
                items.reverse();
            }
            for (key, value) in items {
                p.push(Key::wire(key), value);
            }
            assert!(file.set("/", p).is_err(), "{k}");
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn libreoffice_omitted_flags_and_mode_replay_and_undo() {
    let original = include_bytes!(
        "../../../test-data/libreoffice-core/sc/qa/extras/testdocuments/tdf78897.xls"
    );
    let source = open_bytes(original.to_vec()).unwrap();
    let defaults = props! {
        Key::wire("calc.mode") => "auto", Key::wire("workbook.lockStructure") => false,
        Key::wire("workbook.lockWindows") => false
    };
    assert_eq!(value(&source, "calc.mode").as_deref(), Some("auto"));
    assert_eq!(
        value(&source, "workbook.lockStructure").as_deref(),
        Some("false")
    );
    assert_eq!(
        source.set("/", defaults).unwrap().to_bytes().unwrap(),
        original
    );
    let settings = props! {
        Key::wire("calc.mode") => "manual", Key::wire("calc.iterate") => true,
        Key::wire("calc.iterateCount") => 42, Key::wire("calc.iterateDelta") => 0.05,
        Key::wire("calc.fullPrecision") => false, Key::wire("activeTab") => 1,
        Key::wire("workbook.showObjects") => "none", Key::wire("workbook.lockStructure") => true,
        Key::wire("workbook.lockWindows") => true,
    };
    let commit = source.edit(|tx| tx.set("/", settings.clone())).unwrap();
    let edited = commit.file();
    let restored = commit.patch().inverse().apply(edited).unwrap();
    assert!(restored.to_bytes().unwrap() == original);
    let bytes = edited.to_bytes().unwrap();
    let reopened = open_bytes(bytes.clone()).unwrap();
    assert!(
        reopened
            .set("/", settings.clone())
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(reopened.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    for (key, expected) in settings {
        for file in [&reopened, replay.file()] {
            assert_eq!(
                value(file, key.as_str()),
                Some(expected.to_string()),
                "{key:?}"
            );
        }
    }
}

#[test]
fn chart_sheet_is_addressed_by_tab_position() {
    let bytes = include_bytes!("../../../test-data/poi/test-data/spreadsheet/44010-TwoCharts.xls");
    let book = open_bytes(bytes.to_vec()).unwrap();
    assert_eq!(value(&book, "activeTab").as_deref(), Some("2"));
    let moved = book.set("/", props! {Key::wire("activeTab") => 1}).unwrap();
    assert_eq!(value(&moved, "activeTab").as_deref(), Some("1"));
    let back = moved
        .set("/", props! {Key::wire("activeTab") => 2})
        .unwrap();
    assert_eq!(value(&back, "activeTab").as_deref(), Some("2"));
}

#[test]
fn omitted_password_and_mixed_calculation_share_one_warning() {
    let mut builder = litchi_xls::Builder::new();
    builder.add_worksheet("North").unwrap();
    builder.add_worksheet("South").unwrap();
    builder.protect_workbook(Some("example"), true, false);
    let mut bytes = builder.build().unwrap().to_bytes().unwrap();
    // Set just the last worksheet's CalcMode to manual.
    let block = [13, 0, 2, 0, 1, 0, 12, 0, 2, 0, 100, 0];
    let at = bytes
        .windows(block.len())
        .rposition(|s| s == block)
        .unwrap();
    bytes[at + 4] = 0;
    let source = open_bytes(bytes).unwrap();
    assert_eq!(value(&source, "calc.mode").as_deref(), Some("auto"));
    let dump = source.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    let warning = dump.warnings()[0].message();
    assert!(warning.contains("password") && warning.contains("calculation"));
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        value(replay.file(), "workbook.lockStructure").as_deref(),
        Some("true")
    );
}

#[test]
fn lock_keeps_print_and_zoom_together_and_defers_only_protection() {
    let mut file = book();
    for path in ["/North", "/South"] {
        file = file
            .set(
                path,
                props! {Key::wire("printArea") => "A1:C3", Key::wire("zoom") => 120},
            )
            .unwrap();
    }
    let file = file
        .set("/", props! {Key::wire("workbook.lockStructure") => true})
        .unwrap()
        .set("/South", props! {Key::wire("protect") => true})
        .unwrap();
    let dump = file.dump().unwrap();
    let item = |name| {
        dump.items()
            .iter()
            .position(|item| {
                item.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire(name)).is_some())
            })
            .unwrap()
    };
    let lock = item("workbook.lockStructure");
    let print: Vec<_> = dump
        .items()
        .iter()
        .enumerate()
        .filter_map(|(index, item)| {
            let props = item.props.as_ref()?;
            props.get(Key::wire("printArea"))?;
            assert!(index < lock && props.get(Key::wire("zoom")).is_some());
            Some(index)
        })
        .collect();
    assert_eq!(print.len(), 2);
    assert!(item("protect") > lock);
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        value(replay.file(), "workbook.lockStructure").as_deref(),
        Some("true")
    );
}

#[test]
fn first_worksheet_value_still_aligns_other_sheets_on_set() {
    let mut bytes = book().to_bytes().unwrap();
    let block = [13, 0, 2, 0, 1, 0, 12, 0, 2, 0, 100, 0];
    let at = bytes.windows(block.len()).position(|s| s == block).unwrap();
    bytes[at + 4] = 0;
    let tmp = tempfile::NamedTempFile::new().unwrap();
    std::fs::write(tmp.path(), &bytes).unwrap();
    let eager = litchi_ops::open_bytes_with(
        bytes.clone(),
        &litchi_ops::OpenOptions::new().source_mode(litchi_ops::SourceMode::Eager),
    )
    .unwrap();
    for file in [eager, litchi_ops::open(tmp.path()).unwrap()] {
        assert_eq!(value(&file, "calc.mode").as_deref(), Some("manual"));
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|warning| warning.message().contains("differ between worksheets"))
        );
        let props = props! {Key::wire("calc.mode") => "manual"};
        let changed = file.edit(|tx| tx.set("/", props.clone())).unwrap();
        let saved = changed.file().to_bytes().unwrap();
        assert_ne!(saved, bytes);
        assert!(changed.file().dump().unwrap().warnings().is_empty());
        assert_eq!(
            changed.file().set("/", props).unwrap().to_bytes().unwrap(),
            saved
        );
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn repeated_formats_do_not_crowd_out_the_workbook_company() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/poi/test-data/spreadsheet/41139.xls");
    let bytes = std::fs::read(&path).unwrap();
    for file in [open_bytes(bytes).unwrap(), litchi_ops::open(&path).unwrap()] {
        let dump = file.dump().unwrap();
        assert!(dump.items().iter().any(|item| {
            item.path.as_deref() == Some("/")
                && item
                    .props
                    .as_ref()
                    .and_then(|p| p.get(Key::wire("extended.company")))
                    .and_then(litchi_ops::PropValue::as_text)
                    == Some("IBM")
        }));
    }
}

#[test]
fn separate_height_and_value_edits_leave_room_for_replay() {
    use litchi_xls::writer::book::{Book, Cell, RichText, RowInfo, Sheet, Value, write};

    let mut book = Book::default();
    for i in 0..64 {
        let mut sheet = Sheet::new(format!("S{i}"));
        sheet.page_setup.header = Some("Header".into());
        sheet.rows.insert(
            0,
            RowInfo {
                height: Some(400),
                ..Default::default()
            },
        );
        for column in 0..3 {
            sheet.cells.push(Cell {
                row: 0,
                column,
                xf: 0,
                formula: None,
                value: Value::Text(RichText::plain(format!(
                    "{i}-{column}-{}",
                    "x".repeat(4000)
                ))),
            });
        }
        book.sheets.push(sheet);
    }
    let file = open_bytes(write(&book).unwrap().package.to_bytes().unwrap())
        .unwrap()
        .set("/", props! { Key::wire("calc.iterateCount") => 42 })
        .unwrap();
    let dump = file.dump().unwrap();
    assert!(dump.warnings().iter().any(|w| {
        w.message()
            .contains("workbook settings at the replay history limit")
    }));
    let replay = create(FileFormat::Xls)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().text().unwrap(), file.text().unwrap());
}

#[test]
fn a_very_hidden_flag_without_the_hidden_flag_opens_and_stays() {
    let flags_at = |bytes: &[u8]| {
        let at = bytes
            .windows(4)
            .position(|w| w == [0x3d, 0, 18, 0])
            .unwrap();
        at + 12
    };
    let mut source = book().to_bytes().unwrap();
    let at = flags_at(&source);
    assert_eq!(source[at] & 5, 0);
    source[at] |= 4;
    let file = open_bytes(source.clone()).unwrap();
    assert!(file.to_bytes().unwrap() == source);
    let edited = file
        .edit(|tx| {
            tx.set("/", props! { Key::wire("activeTab") => 1 })?;
            tx.set("/North/A1", props! { Key::wire("value") => 7 })
        })
        .unwrap();
    let bytes = edited.file().to_bytes().unwrap();
    assert_eq!(bytes[flags_at(&bytes)], source[at]);
    assert_eq!(value(edited.file(), "activeTab").as_deref(), Some("1"));
    let restored = edited.patch().inverse().apply(edited.file()).unwrap();
    assert!(restored.to_bytes().unwrap() == source);
}
