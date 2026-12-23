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
