//! The `type` and `runs` of a cell.

use super::{prop, props, reopen, workbook};
use litchi_ops::batch::{BatchItem, BatchMode, Options, Unsupported};
use litchi_ops::{Code, File, Key, Props};

const A1: &str = "/Sheet1/A1";
const RUNS: &str = r##"[{"text":"plain "},{"text":"bold","bold":true,"color":"#C00000","size":"14pt","font":"Georgia"},{"text":" 😀 up","superscript":true,"strike":true,"underline":"single"}]"##;

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap_or_default()
        .into_owned()
}

fn put(file: &File, pairs: &[(&'static str, &'static str)]) -> litchi_ops::Result<File> {
    file.set(A1, Props::from_wire(pairs.iter().copied()))
}

#[test]
fn a_type_converts_a_given_and_a_stored_value() {
    let file = workbook();
    for (value, cell_type, stored, shown) in [
        ("0042", "number", "Number", "42"),
        ("1.5e3", "num", "Number", "1500"),
        ("Yes", "boolean", "Boolean", "TRUE"),
        ("0", "bool", "Boolean", "FALSE"),
        ("#N/A", "error", "Error", "#N/A"),
        ("#DIV/0!", "err", "Error", "#DIV/0!"),
        ("12", "string", "SharedString", "12"),
        ("some text", "richtext", "SharedString", "some text"),
    ] {
        // The value first, the type first, and the type in a later command.
        let texts = put(&file, &[("value", value)]).unwrap();
        for typed in [
            put(&file, &[("value", value), ("type", cell_type)]).unwrap(),
            put(&file, &[("Type", cell_type), ("text", value)]).unwrap(),
            // Rich text needs a value or runs in the same command.
            if cell_type == "richtext" {
                put(&file, &[("type", cell_type), ("value", value)]).unwrap()
            } else {
                put(&texts, &[("type", cell_type)]).unwrap()
            },
        ] {
            for eager in [true, false] {
                let read = reopen(&typed, eager);
                assert_eq!(
                    prop(&read, A1, "type").as_deref(),
                    Some(stored),
                    "{value} {cell_type}"
                );
                assert_eq!(text(&read, A1), shown);
                let again = [("type", cell_type), ("value", value)];
                let same = put(&read, &again).unwrap();
                assert_eq!(same.to_bytes().unwrap(), read.to_bytes().unwrap());
            }
        }
    }
    // Numbers and booleans have a text form, and a number can be a date.
    let number = file
        .set(
            A1,
            props! {Key::wire("value") => 45000, Key::wire("type") => "date"},
        )
        .unwrap();
    assert_eq!(prop(&number, A1, "type").as_deref(), Some("Number"));
    let words = put(&number, &[("type", "string")]).unwrap();
    assert_eq!(prop(&words, A1, "type").as_deref(), Some("SharedString"));
    assert_eq!(text(&words, A1), "45000");
    // A cell without a value stays as it is, except for its format.
    let empty = put(&file, &[("type", "number")]).unwrap();
    assert_eq!(empty.to_bytes().unwrap(), file.to_bytes().unwrap());
    let bold = put(&file, &[("type", "number"), ("bold", "true")]).unwrap();
    assert_eq!(prop(&bold, A1, "font.bold").as_deref(), Some("true"));
}

#[test]
fn a_type_that_does_not_fit_is_refused() {
    let file = workbook();
    for (pairs, code, key) in [
        (
            vec![("value", "word"), ("type", "number")],
            Code::InvalidValue,
            "type",
        ),
        (
            vec![("value", "inf"), ("type", "number")],
            Code::InvalidValue,
            "type",
        ),
        (
            vec![("value", "2"), ("type", "boolean")],
            Code::InvalidValue,
            "type",
        ),
        (
            vec![("value", "#n/a"), ("type", "error")],
            Code::InvalidValue,
            "type",
        ),
        (
            vec![("value", "x"), ("type", "currency")],
            Code::InvalidValue,
            "type",
        ),
        (
            vec![("value", "2024-02-31"), ("type", "date")],
            Code::InvalidValue,
            "type",
        ),
        (
            vec![("formula", "1+1"), ("type", "number")],
            Code::InvalidArgument,
            "type",
        ),
        (
            vec![("clear", "true"), ("type", "number")],
            Code::InvalidArgument,
            "type",
        ),
        (vec![("type", "richtext")], Code::MissingProperty, "runs"),
        (
            vec![("runs", RUNS), ("type", "number")],
            Code::InvalidArgument,
            "type",
        ),
        (
            vec![("runs", RUNS), ("value", "x")],
            Code::InvalidArgument,
            "type",
        ),
        (vec![("runs", "[]")], Code::InvalidValue, "runs"),
        (vec![("runs", "[1]")], Code::InvalidValue, "runs"),
        (
            vec![("runs", r#"[{"bold":true}]"#)],
            Code::InvalidValue,
            "runs",
        ),
        (
            vec![("runs", r#"[{"text":"x","fill":"red"}]"#)],
            Code::InvalidValue,
            "runs",
        ),
    ] {
        let error = put(&file, &pairs).unwrap_err();
        assert_eq!(error.code(), code, "{pairs:?}: {error}");
        assert_eq!(error.property_wire(), Some(key), "{pairs:?}");
    }
    let formula = put(&file, &[("formula", "1+1")]).unwrap();
    assert_eq!(
        put(&formula, &[("type", "string")]).unwrap_err().code(),
        Code::InvalidArgument
    );
    // A valid date and a simultaneous font change both survive warning mode.
    let mut item = BatchItem::new("set");
    item.path = Some(A1.into());
    item.props = Some(Props::from_wire([
        ("value", "2024-01-02"),
        ("TYPE", "date"),
        ("bold", "true"),
    ]));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let done = file
            .batch_with(std::slice::from_ref(&item), &options)
            .unwrap();
        assert_eq!(text(done.file(), A1), "45293");
        assert_eq!(
            prop(done.file(), A1, "display").as_deref(),
            Some("2024-01-02")
        );
        assert_eq!(prop(done.file(), A1, "font.bold").as_deref(), Some("true"));
    }
    item.props = Some(Props::from_wire([
        ("TYPE", "date"),
        ("value", "1899-12-30"),
        ("bold", "true"),
    ]));
    assert_eq!(
        file.apply(&item).unwrap_err().code(),
        Code::UnsupportedProperty
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let done = file
            .batch_with(std::slice::from_ref(&item), &options)
            .unwrap();
        let litchi_ops::ItemResult::Applied(result) = &done.value()[0] else {
            panic!("warning mode should keep the text and font")
        };
        assert_eq!(result.warnings[0].property_wire(), Some("TYPE"));
        assert_eq!(text(done.file(), A1), "1899-12-30");
        assert_eq!(prop(done.file(), A1, "font.bold").as_deref(), Some("true"));
    }
}

#[test]
fn runs_are_stored_read_and_replayed() {
    let file = workbook();
    let source = file.to_bytes().unwrap();
    let edit = file
        .edit(|tx| {
            tx.set(
                A1,
                props! {Key::wire("runs") => RUNS, Key::wire("fill") => "#FFFF00"},
            )
        })
        .unwrap();
    let undone = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), source);
    let dump = edit.file().dump().unwrap();
    let runs = dump
        .items()
        .iter()
        .find_map(|item| item.props.as_ref()?.get(Key::wire("runs")))
        .unwrap()
        .as_text()
        .unwrap();
    assert!(
        runs.contains(r##"{"bold":true,"color":"#C00000","font":"Georgia""##),
        "{runs}"
    );
    let replayed = file.batch(dump.items(), BatchMode::Atomic).unwrap();
    for (written, eager) in [
        (edit.file(), true),
        (edit.file(), false),
        (replayed.file(), true),
        (replayed.file(), false),
    ] {
        let read = reopen(written, eager);
        let run = |n: usize, key: &str| prop(&read, &format!("{A1}/run[{n}]"), key);
        assert_eq!(text(&read, A1), "plain bold 😀 up");
        assert_eq!(prop(&read, A1, "fill").as_deref(), Some("#FFFF00"));
        assert_eq!(run(1, "text").as_deref(), Some("plain "));
        assert_ne!(run(1, "bold").as_deref(), Some("true"));
        assert_eq!(run(2, "bold").as_deref(), Some("true"));
        assert_eq!(run(2, "color").as_deref(), Some("#C00000"));
        assert_eq!(run(2, "size").as_deref(), Some("14pt"));
        assert_eq!(run(2, "font").as_deref(), Some("Georgia"));
        assert_eq!(run(3, "text").as_deref(), Some(" 😀 up"));
        assert_ne!(run(3, "bold").as_deref(), Some("true"));
        for key in ["superscript", "strike", "underline"] {
            assert_eq!(run(3, key).as_deref(), Some("true"), "{key}");
        }
        assert!(read.get(&*format!("{A1}/run[4]")).is_err());
        // The same runs change nothing, and a value replaces them.
        let same = put(&read, &[("type", "richtext"), ("runs", RUNS)]).unwrap();
        assert_eq!(same.to_bytes().unwrap(), read.to_bytes().unwrap());
        let plain = put(&read, &[("value", "plain")]).unwrap();
        assert!(plain.get(&*format!("{A1}/run[1]")).is_err());
    }
}

#[test]
fn runs_start_from_the_font_of_the_cell() {
    for pairs in [
        [
            (
                "runs",
                r#"[{"text":"a"},{"text":"b","italic":true},{"text":"c"}]"#,
            ),
            ("bold", "true"),
        ],
        [
            ("bold", "true"),
            (
                "runs",
                r#"[{"text":"a"},{"text":"b","italic":true},{"text":"c"}]"#,
            ),
        ],
    ] {
        let file = put(&workbook(), &pairs).unwrap();
        for n in [2, 3] {
            assert_eq!(
                prop(&file, &format!("{A1}/run[{n}]"), "bold").as_deref(),
                Some("true")
            );
        }
        assert_ne!(
            prop(&file, &format!("{A1}/run[3]"), "italic").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn content_goes_back_and_forth_in_one_batch() {
    let file = workbook();
    let done = file
        .edit(|tx| {
            tx.set(A1, props! {Key::wire("value") => "7"})?;
            tx.set(A1, props! {Key::wire("runs") => RUNS})?;
            tx.set(
                "/Sheet1/B1",
                props! {Key::wire("value") => "#N/A", Key::wire("type") => "error"},
            )?;
            tx.set(A1, props! {Key::wire("value") => "7"})?;
            tx.set(A1, props! {Key::wire("type") => "number"})?;
            Ok(())
        })
        .unwrap();
    assert_eq!(text(done.file(), A1), "7");
    assert_eq!(prop(done.file(), A1, "type").as_deref(), Some("Number"));
    assert_eq!(
        prop(done.file(), "/Sheet1/B1", "type").as_deref(),
        Some("Error")
    );
    let replayed = file
        .batch(done.file().dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        prop(replayed.file(), "/Sheet1/B1", "type").as_deref(),
        Some("Error")
    );
}

#[test]
fn a_run_value_that_xlsb_lacks_leaves_the_other_keys() {
    let file = workbook();
    let options = Options::new().unsupported(Unsupported::Warn);
    for (runs, part) in [
        (
            r#"[{"text":"a"},{"text":"b","underline":"double"}]"#,
            "run 2",
        ),
        (r#"[{"text":"b","color":"accent1"}]"#, "`color`"),
    ] {
        for pairs in [
            [("RuNs", runs), ("bold", "true")],
            [("bold", "true"), ("RuNs", runs)],
        ] {
            let mut item = BatchItem::new("set");
            item.path = Some(A1.into());
            item.props = Some(Props::from_wire(pairs));
            assert_eq!(
                file.apply(&item).unwrap_err().code(),
                Code::UnsupportedProperty
            );
            let done = file.apply_with(&item, &options).unwrap();
            let warning = &done.value().warnings[0];
            assert_eq!(warning.property_wire(), Some("RuNs"));
            assert!(warning.message().contains(part), "{}", warning.message());
            assert_eq!(prop(done.file(), A1, "font.bold").as_deref(), Some("true"));
        }
    }
}

/// Setting the reported runs again changes nothing in files from Excel.
#[test]
fn the_reported_runs_of_excel_files_are_equal() {
    let mut cells = 0;
    for bytes in [
        include_bytes!("../../../../test-data/ooxml/xlsb/sample.xlsb").as_slice(),
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-metadata.xlsb"),
    ] {
        let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        for item in file.dump().unwrap().items() {
            let (Some(path), Some(props)) = (&item.path, &item.props) else {
                continue;
            };
            let Some(runs) = props.get(Key::wire("runs")) else {
                continue;
            };
            cells += 1;
            let same = file
                .set(&**path, Props::new().with(Key::wire("runs"), runs.clone()))
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes, "{path}");
        }
    }
    assert!(cells >= 5, "{cells}");
}

#[test]
fn a_date_takes_its_serial_number_as_text() {
    let file = put(&workbook(), &[("type", "date"), ("value", "45000")]).unwrap();
    assert_eq!(prop(&file, A1, "type").as_deref(), Some("Number"));
    assert_eq!(text(&file, A1), "45000");
}

#[test]
fn a_refused_text_change_names_the_phonetic_text() {
    let bytes = include_bytes!("../../../../test-data/ooxml/xlsb/51519.xlsb");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let runs = || props! {Key::wire("runs") => r#"[{"text":"a"},{"text":"b","bold":true}]"#};
    let path = "/sheet[1]/B2";
    let error = file.set(path, runs()).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(error.property_wire(), Some("runs"));
    assert!(error.message().contains("phonetic text"), "{error}");
    // A plain value removes the phonetic text.
    let plain = file.set(path, props! {Key::wire("value") => "a"}).unwrap();
    assert_eq!(text(&plain.set(path, runs()).unwrap(), path), "ab");
}
