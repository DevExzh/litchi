//! Stored formula results after worksheet lines are added, removed or moved.
#![cfg(all(feature = "xlsb", feature = "eval"))]

use litchi_core::FileFormat;
use litchi_ops::{Code, File, Key, NewNode, props};
use litchi_xlsb::raw::{Encoder, Limits, Records, kind};

const FIRST: &str = "/xl/worksheets/sheet1.bin";

fn value(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn cached(file: &File, path: &str) -> Option<String> {
    value(file, path, "cachedValue")
}

fn patch(file: &File, part: &str, change: impl FnOnce(&[u8]) -> Vec<u8>) -> File {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    let mut opc = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = opc.get_part_mut(&PackURI::new(part).unwrap()).unwrap();
    let new = change(part.blob());
    part.set_blob(new);
    // The optional cell index has offsets into the old bytes.
    let index = part
        .rels()
        .iter()
        .find(|r| r.reltype().ends_with("/xlBinaryIndex"))
        .map(|r| (r.r_id().to_owned(), r.target_partname().unwrap()));
    if let Some((id, name)) = index {
        part.rels_mut().remove(&id);
        opc.remove_part(&name);
    }
    litchi_ops::open_bytes(PackageWriter::to_bytes(&opc).unwrap()).unwrap()
}

/// Set up cells, with the results Excel would have stored for the formulas.
fn book(cells: &[(&str, &str, Option<f64>)]) -> File {
    let mut file = litchi_ops::create(FileFormat::Xlsb).unwrap();
    file = file
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .into_file();
    let mut results = Vec::new();
    for (at, text, result) in cells {
        let path = format!("/Sheet1/{at}");
        file = if let Some(result) = result {
            let cell = litchi_sheet::Cell::from_a1(at).unwrap();
            results.push((cell.row().get(), cell.column().get(), *result));
            file.set(path.as_str(), props! {Key::wire("formula") => *text})
                .unwrap_or_else(|error| panic!("{text}: {error}"))
        } else {
            let value = match text.parse::<f64>() {
                Ok(number) => props! {Key::wire("value") => number},
                Err(_) => props! {Key::wire("value") => *text},
            };
            file.set(path.as_str(), value).unwrap()
        };
    }
    patch(&file, FIRST, |data| {
        let mut out = Vec::new();
        let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
        let mut row = 0;
        for record in Records::new(data, Limits::DEFAULT) {
            let r = record.unwrap();
            let p = r.payload();
            let word = |at: usize| u32::from_le_bytes(p[at..at + 4].try_into().unwrap());
            if r.kind() == kind::ROW_HDR {
                row = word(0);
            }
            let result = (r.kind() == kind::FMLA_STRING)
                .then(|| results.iter().find(|v| (v.0, v.1) == (row, word(0))))
                .flatten();
            if let Some((_, _, result)) = result {
                let tail = 12 + 2 * word(8) as usize;
                // Excel does not mark formulas for a calculation on load.
                let p = [&p[..8], &result.to_le_bytes(), &[0, 0], &p[tail + 2..]].concat();
                writer.write_record(kind::FMLA_NUM, &p).unwrap();
            } else {
                writer.write_record(r.kind(), p).unwrap();
            }
        }
        out
    })
}

fn row(index: usize) -> NewNode<'static> {
    NewNode::wire("row").at(litchi_ops::Placement::Position(index.into()))
}

/// No reader and no conversion shows a value that stands for a missing one.
fn no_placeholder(file: &File) {
    let bytes = file.to_bytes().unwrap();
    let opc = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    for part in opc.iter_parts() {
        if part.content_type() != "application/vnd.ms-excel.worksheet" {
            continue;
        }
        let blob = opc.get_part(part.partname()).unwrap().blob();
        for record in Records::new(blob, Limits::DEFAULT) {
            let r = record.unwrap();
            assert!(r.kind() != kind::FMLA_ERROR || r.payload()[8] != 0x2b);
        }
    }
}

#[test]
fn a_result_the_edit_cannot_change_is_kept_even_if_it_cannot_be_calculated_here() {
    // The engine does not read powers, percents or whole columns.
    let seed = book(&[
        ("A1", "2", None),
        ("A2", "3", None),
        ("C1", "$A$1^3+4%", Some(8.04)),
        ("C2", "SUM(A1:A1048576)", Some(5.)),
        ("C3", "C1+1", Some(9.04)),
        ("C4", "VLOOKUP(3,A1:A1048576,1,FALSE)", Some(3.)),
        ("C5", "SUMIF(A1:A2,3,A1:A2)", Some(3.)),
    ]);
    let far = seed.add("/Other", row(0)).unwrap().into_file();
    let near = seed.add("/Sheet1", row(1)).unwrap().into_file();
    let left = seed.remove("/Sheet1/col[B]").unwrap();
    for (file, cells) in [
        (&far, ["C1", "C2", "C3", "C4", "C5"]),
        (&near, ["C1", "C3", "C4", "C5", "C6"]),
        (&left, ["B1", "B2", "B3", "B4", "B5"]),
    ] {
        for (cell, want) in cells.iter().zip(["8.04", "5", "9.04", "3", "3"]) {
            let path = format!("/Sheet1/{cell}");
            assert_eq!(cached(file, &path).as_deref(), Some(want), "{path}");
        }
        no_placeholder(file);
    }
}

#[test]
fn changed_results_are_calculated_and_stored() {
    let seed = book(&[
        ("A1", "10", None),
        ("A2", "20", None),
        ("A3", "30", None),
        ("C5", "SUM(A1:A3)", Some(60.)),
        ("D5", "C5*2", Some(120.)),
        ("B5", "D5+1", Some(121.)),
        ("E5", "A2", Some(20.)),
        ("F5", "IFERROR(E5,999)", Some(20.)),
        ("G5", "IF(C5<50,\"low\",C5)", Some(60.)),
        ("H5", "$A$1^2", Some(100.)),
        ("I5", "ROW()", Some(5.)),
        ("J5", "MATCH(30,A1:A3,0)", Some(3.)),
        ("K5", "SUM(A1:A1048576)", Some(60.)),
    ]);
    let after = seed.remove("/Sheet1/row[2]").unwrap();
    let reopened = litchi_ops::open_bytes(after.to_bytes().unwrap()).unwrap();
    for file in [&after, &reopened] {
        for (cell, want) in [
            ("C4", "40"),
            ("D4", "80"),
            ("B4", "81"),
            ("E4", "#REF!"),
            ("F4", "999"),
            ("G4", "low"),
            ("H4", "100"),
            ("I4", "4"),
            ("J4", "2"),
            ("K4", "40"),
        ] {
            let path = format!("/Sheet1/{cell}");
            assert_eq!(cached(file, &path).as_deref(), Some(want), "{path}");
            assert_eq!(value(file, &path, "evaluated").as_deref(), Some("true"));
        }
        no_placeholder(file);
    }
    // The engine does not read the power.
    let gone = seed
        .set("/Sheet1/H5", props! {Key::wire("value") => 1})
        .unwrap()
        .remove("/Sheet1/col[A]")
        .unwrap();
    for cell in ["B5", "I5", "J5"] {
        let path = format!("/Sheet1/{cell}");
        assert_eq!(cached(&gone, &path).as_deref(), Some("#REF!"), "{path}");
    }
    let inserted = seed.add("/Sheet1", row(1)).unwrap().into_file();
    assert_eq!(cached(&inserted, "/Sheet1/C6").as_deref(), Some("60"));
    assert_eq!(cached(&inserted, "/Sheet1/J6").as_deref(), Some("4"));
}

#[test]
fn an_edit_that_changes_an_unreadable_formula_names_its_cell() {
    let seed = book(&[
        ("A1", "2", None),
        ("A2", "3", None),
        ("C1", "SUM(A1:A2)", Some(5.)),
        ("C3", "C1^2", Some(25.)),
    ]);
    let before = seed.to_bytes().unwrap();
    let error = seed.remove("/Sheet1/row[2]").unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    assert!(error.message().contains("Sheet1!C3,"), "{error}");
    assert_eq!(seed.to_bytes().unwrap(), before);
    // The formula itself can leave with its row.
    let after = seed.remove("/Sheet1/row[3]").unwrap();
    assert_eq!(cached(&after, "/Sheet1/C1").as_deref(), Some("5"));
}

#[test]
fn an_edit_replaces_only_results_that_the_calculation_reproduces() {
    let cells = [("A1", "2", None), ("A2", "3", None)];
    // The stored result is not the sum, so the calculation cannot be trusted.
    let seed = book(&[&cells[..], &[("C5", "SUM(A1:A2)", Some(6.))]].concat());
    let error = seed.remove("/Sheet1/row[2]").unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    assert!(error.message().contains("Sheet1!C5,"), "{error}");
    assert!(error.message().contains("differs"), "{error}");
    // The edit cannot change this one, so nothing is compared.
    let after = seed.add("/Sheet1", row(1)).unwrap().into_file();
    assert_eq!(cached(&after, "/Sheet1/C6").as_deref(), Some("6"));
    // A formula without a result yet, and one that Excel calculates anyway.
    let new = book(&cells)
        .set("/Sheet1/C5", props! {Key::wire("formula") => "SUM(A1:A2)"})
        .unwrap()
        .set("/Sheet1/D5", props! {Key::wire("value") => 6.0})
        .unwrap()
        .set("/Sheet1/D5", props! {Key::wire("formula") => "SUM(A1:A2)"})
        .unwrap();
    let after = new.remove("/Sheet1/row[2]").unwrap();
    assert_eq!(cached(&after, "/Sheet1/C4").as_deref(), Some("2"));
    assert_eq!(cached(&after, "/Sheet1/D4").as_deref(), Some("2"));
}

#[test]
fn new_blank_and_deleted_cells_change_results_as_in_excel() {
    let cells = [
        ("A1", "2", None),
        ("A2", "3", None),
        ("A3", "1", None),
        ("B2", "1", None),
    ];
    for (formula, result, at_column, want) in [
        ("LCM(A1:A3)", 6., false, Some("0")),
        ("LOOKUP(1,B1:B3,A1:A3)", 3., true, Some("#REF!")),
        ("INDEX(A1:A3,MATCH(1,B1:B3,0))", 3., true, Some("#REF!")),
        ("IFERROR(VLOOKUP(1,B1:B3,1,FALSE),7)", 1., true, Some("7")),
        // Only a cell with this error meets the deleted condition.
        ("COUNTIF(A1:A3,B2)", 1., true, None),
        // The engine does not calculate it before the edit.
        ("LOOKUP(2,1/(B1:B3=1),A1:A3)", 3., true, None),
        ("SUMPRODUCT(LARGE(A1:A3,1))", 3., false, Some("3")),
        ("COUNTIF(A1:A3,B2)", 1., false, Some("1")),
        ("COUNTIFS(A1:A3,\">1\",A1:A3,3)", 1., false, Some("1")),
        ("COUNTIF(A1:A3,\"<>2\")", 2., false, Some("3")),
        ("COUNTIF(A1:A3,\"\")", 0., false, Some("1")),
        ("COUNTIF(A1:A3,\"<b\")", 0., false, Some("0")),
        ("COUNTIF(A1:A3,\"<3\")", 2., false, Some("2")),
        ("VLOOKUP(2.5,A1:A3,1,TRUE)", 2., false, Some("2")),
        ("VLOOKUP(3,A1:A3,1,FALSE)", 3., false, Some("3")),
        // A blank position is an error, which is not calculated here.
        ("SUMPRODUCT(LARGE(A1:A3,A1:A3))", 6., false, None),
        ("SUMPRODUCT(SMALL(A1:A3,A1:A3))", 6., false, None),
    ] {
        let seed = book(&[&cells[..], &[("F9", formula, Some(result))]].concat());
        let after = if at_column {
            seed.remove("/Sheet1/col[B]")
        } else {
            seed.add("/Sheet1", row(1)).map(|v| v.into_file())
        };
        let found = after.as_ref().ok().and_then(|file| {
            cached(
                file,
                if at_column {
                    "/Sheet1/E9"
                } else {
                    "/Sheet1/F10"
                },
            )
        });
        assert_eq!(found.as_deref(), want, "{formula}");
    }
}

#[test]
fn results_after_a_row_is_removed_are_those_of_excel() {
    let texts = ["a", "A", "~x", "b", "", "abc", "c", "a1", "1x", "B"];
    let numbers = ["-5", "-3", "1", "2", "3", "4", "5", "7", "8", "9"];
    let names: Vec<_> = (1..=10)
        .map(|n| [format!("A{n}"), format!("C{n}")])
        .collect();
    let mut cells = vec![("D3", "4", None)];
    for ((name, number), text) in names.iter().zip(numbers).zip(texts) {
        cells.push((&name[0], number, None));
        if !text.is_empty() {
            cells.push((&name[1], text, None));
        }
    }
    for (formula, result, row, want) in [
        // The row without a text does not count.
        ("COUNTIF(C1:C10,\"<b\")", 6., 5, "6"),
        ("PERCENTRANK(A1:A10,0)", 0.194, 8, "0.218"),
        // Only a blank cell is left.
        ("SUMPRODUCT(D3:D4)", 4., 3, "#VALUE!"),
        ("LCM(D3:D4)", 0., 3, "#VALUE!"),
    ] {
        let seed = book(&[&cells[..], &[("F12", formula, Some(result))]].concat());
        let after = seed.remove(format!("/Sheet1/row[{row}]").as_str()).unwrap();
        assert_eq!(
            cached(&after, "/Sheet1/F11").as_deref(),
            Some(want),
            "{formula}"
        );
    }
}

#[test]
fn a_changed_name_only_matters_to_formulas_that_use_it() {
    let seed = book(&[
        ("A1", "2", None),
        ("A2", "3", None),
        ("A3", "4", None),
        ("C5", "$A$1^2", Some(4.)),
    ])
    .add(
        "/",
        NewNode::wire("namedrange")
            .prop(Key::wire("name"), "Data")
            .prop(Key::wire("ref"), "Sheet1!$A$1:$A$3"),
    )
    .unwrap()
    .into_file();
    let after = seed.remove("/Sheet1/row[2]").unwrap();
    assert_eq!(cached(&after, "/Sheet1/C4").as_deref(), Some("4"));
    // PtgName, the first name of the workbook, in place of the power.
    let used = patch(&seed, FIRST, |data| {
        let mut out = Vec::new();
        let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
        for record in Records::new(data, Limits::DEFAULT) {
            let r = record.unwrap();
            let mut p = r.payload().to_vec();
            if r.kind() == kind::FMLA_NUM {
                p.truncate(18);
                // SUM(Data) as PtgName and PtgFuncVar.
                p.extend([9, 0, 0, 0, 0x23, 1, 0, 0, 0, 0x42, 1, 4, 0, 0, 0, 0, 0]);
            }
            writer.write_record(r.kind(), &p).unwrap();
        }
        out
    });
    assert_eq!(
        value(&used, "/Sheet1/C5", "formula").as_deref(),
        Some("SUM(Data)")
    );
    let error = used.remove("/Sheet1/row[2]").unwrap_err();
    assert!(error.message().contains("Sheet1!C5"), "{error}");
}

#[test]
fn results_stay_correct_in_manual_calculation() {
    let seed = book(&[
        ("A1", "2", None),
        ("A2", "3", None),
        ("C3", "SUM(A1:A2)", Some(5.)),
    ])
    .set("/", props! {Key::wire("calc.mode") => "manual"})
    .unwrap();
    let after = seed.remove("/Sheet1/row[1]").unwrap();
    assert_eq!(cached(&after, "/Sheet1/C2").as_deref(), Some("3"));
}

#[test]
fn a_worksheet_with_a_bad_cell_is_not_published() {
    let seed = book(&[("A1", "2", None), ("A2", "3", None)]);
    let seed = patch(&seed, FIRST, |data| {
        let mut out = Vec::new();
        let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
        let mut done = false;
        for record in Records::new(data, Limits::DEFAULT) {
            let r = record.unwrap();
            if !done && matches!(r.kind(), kind::CELL_REAL | kind::CELL_RK) {
                done = true;
                let p = [&r.payload()[..8], &65_280_u32.to_le_bytes()].concat();
                writer.write_record(kind::CELL_ISST, &p).unwrap();
            } else {
                writer.write_record(r.kind(), r.payload()).unwrap();
            }
        }
        assert!(done);
        out
    });
    let set = seed
        .set("/Sheet1/A2", props! {Key::wire("value") => 4})
        .unwrap_err();
    assert_eq!(set.code(), Code::CorruptFile);
    for error in [
        seed.add("/Sheet1", row(1)).unwrap_err(),
        seed.remove("/Sheet1/row[2]").unwrap_err(),
        seed.move_to("/Sheet1/row[2]", 0usize).unwrap_err(),
    ] {
        assert_eq!(error.code(), Code::CorruptFile, "{error}");
    }
}

#[test]
fn damage_in_another_worksheet_stops_the_edit() {
    let seed = book(&[("A1", "1", Some(1.0))]);
    // A selection of the second sheet without any range.
    let damaged = patch(&seed, "/xl/worksheets/sheet2.bin", |data| {
        let mut out = Vec::new();
        let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
        for record in Records::new(data, Limits::DEFAULT) {
            let record = record.unwrap();
            if record.kind() != kind::SEL {
                writer
                    .write_record(record.kind(), record.payload())
                    .unwrap();
            }
            if record.kind() == kind::BEGIN_WS_VIEW {
                writer.write_record(kind::SEL, &[0; 20]).unwrap();
            }
        }
        out
    });
    let error = damaged.add("/Sheet1", row(0)).unwrap_err();
    assert_eq!(error.code(), Code::CorruptFile, "{error}");
}

#[path = "xlsb_grid_results/offset.rs"]
mod offset;
