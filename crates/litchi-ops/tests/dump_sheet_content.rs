//! A dump names every kind of worksheet content that it leaves out.
#![cfg(all(feature = "xlsx", feature = "xlsb", feature = "xls"))]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, Props, create, open_bytes};

const FORMATS: [FileFormat; 3] = [FileFormat::Xlsx, FileFormat::Xlsb, FileFormat::Xls];

type Step = (&'static str, &'static [(&'static str, &'static str)]);

/// Set properties of the sheet for an empty kind, otherwise add an element.
fn apply(file: &File, sheet: &str, (kind, fields): Step) -> File {
    if kind.is_empty() {
        let mut props = Props::new();
        for (key, value) in fields {
            props.push(Key::wire(*key), *value);
        }
        return file.set(sheet, props).unwrap();
    }
    let mut node = NewNode::wire(kind);
    for (key, value) in fields {
        node = node.prop(Key::wire(*key), *value);
    }
    file.add(sheet, node).unwrap().file
}

fn messages(file: &File) -> Vec<String> {
    let file = open_bytes(file.to_bytes().unwrap()).unwrap();
    let dump = file.dump().unwrap();
    dump.warnings()
        .iter()
        .map(|warning| warning.message().to_owned())
        .collect()
}

/// Replay the dump of an XLSX file and count the replayed commands that hold
/// a property.
fn replayed(file: &File, key: &'static str, value: &str) -> usize {
    let file = open_bytes(file.to_bytes().unwrap()).unwrap();
    let blank = create(FileFormat::Xlsx).unwrap();
    let copy = blank
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    let copy = open_bytes(copy.file().to_bytes().unwrap()).unwrap();
    let dump = copy.dump().unwrap();
    let props = dump.items().iter().filter_map(|item| item.props.as_ref());
    props
        .filter_map(|props| props.get(Key::wire(key)))
        .filter(|found| found.to_string() == value)
        .count()
}

const NOTE: Step = ("comment", &[("ref", "A2"), ("author", "A"), ("text", "n")]);
const RULE: Step = (
    "conditionalFormatting",
    &[
        ("type", "cellIs"),
        ("operator", "greaterThan"),
        ("value", "3"),
        ("fill", "FFFF00"),
        ("ref", "A1:B2"),
    ],
);
const VALIDATION: Step = (
    "dataValidation",
    &[
        ("ref", "A1:A4"),
        ("type", "whole"),
        ("operator", "between"),
        ("formula1", "1"),
        ("formula2", "9"),
    ],
);
const LINK: Step = (
    "hyperlink",
    &[("ref", "A1"), ("url", "https://example.com/")],
);

#[test]
fn a_plain_workbook_gives_no_warning() {
    for format in FORMATS {
        assert_eq!(messages(&create(format).unwrap()), [""; 0], "{format:?}");
    }
}

#[test]
fn each_kind_is_named_once_per_sheet() {
    for format in FORMATS {
        let mut file = create(format).unwrap();
        file = file
            .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
            .unwrap()
            .file;
        let second = ("comment", &[("ref", "B3"), ("text", "m")][..]);
        for step in [NOTE, second, RULE, VALIDATION, LINK] {
            file = apply(&file, "/Sheet1", step);
        }
        file = apply(&file, "/Sheet1", ("", &[("freeze", "A2")]));
        file = apply(&file, "/Other", NOTE);
        let found = messages(&file);
        for (kind, formats) in [
            ("notes", &FORMATS[1..]),
            ("data validation", &FORMATS[1..]),
            ("hyperlinks", &FORMATS[1..]),
            ("frozen or split panes", &FORMATS[1..2]),
        ] {
            let message = format!("dump skipped {kind} on /sheet[1]");
            assert_eq!(
                found.iter().filter(|m| **m == message).count(),
                usize::from(formats.contains(&format)),
                "{format:?} {kind}: {found:?}"
            );
        }
        let rules = |m: &&String| m.ends_with("conditional formatting on /sheet[1]");
        assert_eq!(
            found.iter().filter(rules).count(),
            usize::from(format != FileFormat::Xlsx),
            "{format:?}"
        );
        let other: Vec<_> = found
            .iter()
            .filter(|m| m.contains(" on /sheet[2]"))
            .collect();
        if format == FileFormat::Xlsx {
            // XLSX notes are written, but not the size and place of their boxes.
            assert_eq!(
                other,
                [
                    "dump skipped XLSX note formatting and placement on /sheet[2] (1, first at /sheet[2]/A2)"
                ]
            );
            for (key, value) in [
                ("ref", "B3"),
                ("type", "whole"),
                ("freeze", "A2"),
                ("type", "cellIs"),
            ] {
                assert_eq!(replayed(&file, key, value), 1, "{key}");
            }
        } else {
            assert_eq!(other, ["dump skipped notes on /sheet[2]"], "{format:?}");
        }
    }
}

#[test]
fn sheet_and_workbook_settings_are_named() {
    let cases: [(Step, &[&str; 3]); 5] = [
        (("", &[("zoom", "150")]), &["", "XLSB worksheet setup", ""]),
        (
            ("", &[("protect", "true")]),
            &["", "XLSB worksheet setup", ""],
        ),
        (
            ("", &[("header", "&CTop")]),
            &["", "XLSB worksheet setup", ""],
        ),
        (
            ("rowbreak", &[("row", "2")]),
            &["", "XLSB worksheet setup", "page breaks"],
        ),
        (("", &[("printArea", "A1:B2")]), &["", "print areas", ""]),
    ];
    for (step, expected) in cases {
        for (format, what) in FORMATS.into_iter().zip(expected) {
            let found = messages(&apply(&create(format).unwrap(), "/Sheet1", step));
            let place = if *what == "print areas" {
                "/"
            } else {
                "/sheet[1]"
            };
            let wanted: Vec<_> = (!what.is_empty())
                .then(|| format!("dump skipped {what} on {place}"))
                .into_iter()
                .collect();
            assert_eq!(found, wanted, "{format:?} {step:?}");
        }
        let file = apply(&create(FileFormat::Xlsx).unwrap(), "/Sheet1", step);
        let (key, value) = step.1[0];
        assert_eq!(replayed(&file, key, value), 1, "{key}");
    }
    for format in FORMATS {
        let name = NewNode::wire("namedrange")
            .prop(Key::wire("name"), "Total")
            .prop(Key::wire("ref"), "Sheet1!$A$1");
        let file = create(format).unwrap().add("/", name).unwrap().file;
        if format == FileFormat::Xlsx {
            assert_eq!(messages(&file), [""; 0]);
            assert_eq!(replayed(&file, "name", "Total"), 1);
        } else {
            assert_eq!(messages(&file), ["dump skipped defined names on /"]);
        }
    }
}

#[test]
fn merged_cells_are_written_even_from_a_blank_first_cell() {
    let merge = |file: File, path: &str| {
        let props = Props::new().with(Key::wire("merge"), true);
        file.set(path, props).unwrap()
    };
    for format in FORMATS {
        let mut file = create(format).unwrap();
        let props = Props::new().with(Key::wire("value"), "x");
        file = file.set("/Sheet1/A1", props).unwrap();
        file = merge(file, "/Sheet1/A1:B2");
        // The first cell of this one is blank.
        file = merge(file, "/Sheet1/D4:E5");
        assert_eq!(messages(&file), [""; 0], "{format:?}");
        if format == FileFormat::Xlsx {
            assert_eq!(replayed(&file, "merge", "A1:B2,D4:E5"), 1);
        }
    }
}

#[test]
fn xlsb_warns_once_per_sheet_for_array_and_table_results() {
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let warnings = messages(&file);
    for (kind, count) in [("array formula grouping", 2), ("what-if data tables", 1)] {
        assert_eq!(warnings.iter().filter(|m| m.contains(kind)).count(), count);
    }
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xlsb)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            replay
                .file()
                .get("/sheet[1]/J5")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("9")
        );
    }
}
