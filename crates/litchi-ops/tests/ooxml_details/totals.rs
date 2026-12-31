//! The declaration and the cell in an Excel totals row.
use super::{
    Code, File, FileFormat, Key, MODES, NewNode, Options, Unsupported, create, open_bytes, prop,
    props, round_trip, set, unchanged,
};

const TABLE: &str = "/Sheet1/table[1]";

fn sales() -> File {
    create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("ref"), "A1:D5")
                .prop(Key::wire("columns"), "Region,Amount [€],#Items,Bob's")
                .prop(Key::wire("totalRow"), true)
                .prop(Key::wire("totalLabel"), "Total")
                .prop(Key::wire("totalFunction"), "none,sum,sum,sum"),
        )
        .unwrap()
        .file
}

#[test]
fn structured_totals_keep_escaped_headings() {
    let mut file = sales();
    for (path, heading) in [
        ("/Sheet1/B6", "Amount '[€']"),
        ("/Sheet1/C6", "'#Items"),
        ("/Sheet1/D6", "Bob''s"),
    ] {
        let formula = format!("SUBTOTAL(109,Sales[{heading}])");
        file = file
            .set(path, props! {Key::wire("formula")=>formula})
            .unwrap();
    }
    unchanged(&file, &set(TABLE, &[("totalFunction", "none,sum,sum,sum")]));
    let edited = file
        .apply(set(TABLE, &[("totalFunction", "none,sum,sum,max")]))
        .unwrap()
        .into_file();
    for path in ["/Sheet1/B6", "/Sheet1/C6"] {
        assert_eq!(prop(&file, path, "formula"), prop(&edited, path, "formula"));
    }
    assert!(
        prop(&edited, "/Sheet1/D6", "formula")
            .unwrap()
            .contains("104,D2:D5")
    );
}

// Model a file from a writer that updated the cells alone. Such an input
// must still protect the user's replacements during unrelated table edits.
fn original_declarations(file: &File, original: &File) -> File {
    use litchi_opc::{OpcPackage, PackURI};
    let package =
        |f: &File| OpcPackage::from_bytes(&f.to_bytes().unwrap(), Default::default()).unwrap();
    let mut edited = package(file);
    let uri = PackURI::new("/xl/tables/table1.xml").unwrap();
    let data = package(original).get_part(&uri).unwrap().blob().to_vec();
    edited.replace_part_payloads(vec![(uri, data)]).unwrap();
    open_bytes(litchi_opc::PackageWriter::to_bytes(&edited).unwrap()).unwrap()
}

#[test]
fn cell_edits_keep_table_totals_and_undo_together() {
    let bytes = include_bytes!("../../../../test-data/ooxml/xlsx/table-sample.xlsx");
    let source = open_bytes(bytes.to_vec()).unwrap();
    let path = "/sheet[1]/table[1]";
    unchanged(
        &source,
        &set(
            "/sheet[1]/G9",
            &[("formula", "SUBTOTAL(109,Tabelle1[Field 5])")],
        ),
    );
    let sum = set("/sheet[1]/G9", &[("formula", "SUM(G5:G8)")]);
    let count = set(
        "/sheet[1]/C9",
        &[("formula", "COUNTA(Tabelle1[[#Data],[Field 2]])")],
    );
    let single = source.apply(&sum).unwrap().into_file();
    assert_eq!(
        prop(&single, path, "totalFunction").as_deref(),
        Some("none,average,sum,sum,custom")
    );
    unchanged(&single, &sum);
    let stale = original_declarations(&single, &source);
    let fixed = stale.apply(&sum).unwrap();
    assert_eq!(
        prop(fixed.file(), path, "totalFunction"),
        prop(&single, path, "totalFunction")
    );
    for mode in MODES {
        let edit = source.batch([sum.clone(), count.clone()], mode).unwrap();
        let file = edit.file();
        round_trip(file, path, "totalFunction", "custom,average,sum,sum,custom");
        assert_eq!(prop(file, path, "totalLabel"), None);
        let restored = edit.patch().inverse().apply(file).unwrap();
        assert!(restored.to_bytes().unwrap() == source.to_bytes().unwrap());
        let mut number = set("/sheet[1]/G9", &[]);
        number.props = Some(super::Props::new().with(Key::wire("value"), 5));
        let changed = file
            .batch(
                [
                    number,
                    set("/sheet[1]/C9", &[("value", "New & old")]),
                    set("/sheet[1]/D9", &[("clear", "true")]),
                ],
                mode,
            )
            .unwrap();
        round_trip(changed.file(), path, "totalLabel", "New & old,,,,");
        round_trip(
            changed.file(),
            path,
            "totalFunction",
            "none,none,sum,sum,custom",
        );
        assert_eq!(prop(changed.file(), "/sheet[1]/G9", "formula"), None);
    }
}

#[test]
fn replacements_in_the_totals_row_survive_unrelated_edits() {
    let initial = sales()
        .apply(set(TABLE, &[("totalFunction", "none,sum,sum")]))
        .unwrap()
        .into_file();
    let file = initial
        .set("/Sheet1/A6", props! {Key::wire("value")=>"Sum of all"})
        .unwrap()
        .set("/Sheet1/B6", props! {Key::wire("value")=>777})
        .unwrap()
        .set(
            "/Sheet1/C6",
            props! {Key::wire("formula")=>"SUM(C2:C5)*1.19"},
        )
        .unwrap();
    let file = original_declarations(&file, &initial);
    let keep = |other: &File| {
        for at in ["/Sheet1/A6", "/Sheet1/B6", "/Sheet1/C6"] {
            assert_eq!(
                file.get(at).unwrap().view().text().unwrap(),
                other.get(at).unwrap().view().text().unwrap()
            );
            assert_eq!(prop(&file, at, "formula"), prop(other, at, "formula"));
        }
    };
    unchanged(
        &file,
        &set(
            TABLE,
            &[
                ("totalLabel", "Total"),
                ("totalFunction", "none,sum,sum,none"),
            ],
        ),
    );
    let change = set(TABLE, &[("totalFunction", "none,sum,sum,max")]);
    let off = set(TABLE, &[("totalRow", "false")]);
    let edited = file.apply(&change).unwrap();
    keep(edited.file());
    assert!(
        prop(edited.file(), "/Sheet1/D6", "formula")
            .unwrap()
            .contains("104,D2:D5")
    );
    for mode in MODES {
        let batch = file.batch(&[change.clone(), off.clone()], mode).unwrap();
        keep(batch.file());
        assert_eq!(
            prop(batch.file(), TABLE, "totalRow").as_deref(),
            Some("false")
        );
    }
    for (bad, value, cell) in [
        ("TotalLabel", "New", "A6"),
        ("totalLabel", "", "A6"),
        ("totalFunction", "none", "B6"),
        ("totalsRowFunction", "none,sum,min,sum", "C6"),
    ] {
        for reverse in [true, false] {
            let mut pairs = [(bad, value), ("bandedCols", "true")];
            if reverse {
                pairs.reverse();
            }
            let item = set(TABLE, &pairs);
            let error = file.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(bad));
            assert!(error.to_string().contains(cell), "{error}");
            for mode in MODES {
                let opt = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let single = file.apply_with(&item, &opt).unwrap();
                assert_eq!(single.value().warnings[0].property_wire(), Some(bad));
                let batch = file.batch_with(std::slice::from_ref(&item), &opt).unwrap();
                for after in [single.file(), batch.file()] {
                    keep(after);
                    assert_eq!(prop(after, TABLE, "bandedCols").as_deref(), Some("true"));
                }
            }
        }
    }
}

#[test]
fn changing_a_total_requires_the_correct_old_range_or_a_free_cell() {
    let change = set(TABLE, &[("totalFunction", "none,min,sum,sum")]);
    for formula in [
        "SUBTOTAL(109,B1:B5)",
        "SUBTOTAL(109,Other[Amount '[€']])",
        "SUBTOTAL(109,Sales['#Items])",
        "SUBTOTAL(109,B2:B5)+1",
    ] {
        let file = sales()
            .set("/Sheet1/B6", props! {Key::wire("formula")=>formula})
            .unwrap();
        assert_eq!(
            file.apply(&change).unwrap_err().property_wire(),
            Some("totalFunction"),
            "{formula}"
        );
    }
    let file = sales()
        .set(
            "/Sheet1/B6",
            props! {Key::wire("formula")=>"subtotal(109,$B$2:$B$5)"},
        )
        .unwrap();
    assert!(file.apply(&change).is_ok());
    let no_total = file
        .apply(set(TABLE, &[("totalFunction", "none,none,sum,sum")]))
        .unwrap()
        .into_file();
    let user = no_total
        .set("/Sheet1/B6", props! {Key::wire("value")=>777})
        .unwrap();
    assert_eq!(
        user.apply(&change).unwrap_err().code(),
        Code::UnsupportedProperty
    );
    let ready = no_total
        .set(
            "/Sheet1/B6",
            props! {Key::wire("formula")=>"SUBTOTAL(105,B2:B5)"},
        )
        .unwrap();
    assert!(ready.apply(&change).is_ok());
}

#[test]
fn wrong_subtotals_do_not_become_declared_totals_on_replay() {
    let formula = "SUBTOTAL(109,C2:C5)+1";
    let file = sales()
        .set("/Sheet1/B6", props! {Key::wire("formula")=>formula})
        .unwrap();
    round_trip(&file, TABLE, "totalFunction", "none,custom,sum,sum");
    let file = original_declarations(&file, &sales());
    let dump = file.dump().unwrap();
    assert!(!dump.warnings().is_empty());
    for mode in MODES {
        let copy = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap()
            .into_file();
        assert_eq!(
            prop(&copy, TABLE, "totalFunction").as_deref(),
            Some("none,none,sum,sum")
        );
        assert_eq!(
            prop(&copy, "/Sheet1/B6", "formula").as_deref(),
            Some(formula)
        );
    }
}

#[test]
fn showing_a_free_totals_row_restores_the_saved_declarations() {
    let hidden = sales()
        .apply(set(TABLE, &[("totalRow", "false")]))
        .unwrap()
        .into_file();
    assert_eq!(prop(&hidden, TABLE, "totalFunction"), None);
    assert_eq!(prop(&hidden, TABLE, "totalLabel"), None);
    let empty = hidden
        .set("/Sheet1/A6:D6", props! {Key::wire("clear")=>true})
        .unwrap();
    let shown = empty
        .apply(set(TABLE, &[("totalRow", "true")]))
        .unwrap()
        .into_file();
    assert_eq!(
        prop(&shown, TABLE, "totalLabel").as_deref(),
        Some("Total,,,")
    );
    assert_eq!(
        shown
            .get("/Sheet1/A6")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("Total")
    );
    assert!(
        prop(&shown, "/Sheet1/C6", "formula")
            .unwrap()
            .contains("109,C2:C5")
    );
}

/// Excel writes `Table[[Field 4 ]]` for a heading with an outer space.
#[test]
fn totals_with_doubled_brackets_are_recognised_and_replayed() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/ooxml/xlsx/table-sample.xlsx").to_vec())
            .unwrap();
    let node = "/sheet[1]/table[1]";
    let functions = "none,average,sum,sum,sum";
    let total = |file: &File, path: &str| prop(file, path, "totalFunction");
    assert_eq!(total(&file, node).as_deref(), Some(functions));
    let dump = file.dump().unwrap();
    for mode in MODES {
        let batch = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(total(batch.file(), node).as_deref(), Some(functions));
    }
    let edited = file
        .apply(set(node, &[("totalFunction", "none,average,sum,max,sum")]))
        .unwrap()
        .into_file();
    assert_eq!(
        total(&edited, node).as_deref(),
        Some("none,average,sum,max,sum")
    );
    let other = file
        .set(
            "/sheet[1]/F9",
            props! {Key::wire("formula")=>"SUBTOTAL(109,Tabelle1[[Field 5]])"},
        )
        .unwrap();
    let error = other
        .apply(set(node, &[("totalFunction", "none,average,sum,max,sum")]))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("totalFunction"));
}

#[test]
fn explicit_data_totals_match_only_the_named_column() {
    for (section, name, matches) in [
        ("#Data", "'#Items", true),
        ("#data", "'#Items", true),
        ("#Data", "Bob''s", false),
        ("#Totals", "'#Items", false),
    ] {
        let formula = format!("SUBTOTAL(109,Sales[[{section}],[{name}]])");
        let file = sales()
            .set("/Sheet1/C6", props! {Key::wire("formula")=>formula})
            .unwrap();
        let edit = file.apply(set(TABLE, &[("totalFunction", "none,sum,max,sum")]));
        if matches {
            unchanged(&file, &set(TABLE, &[("totalFunction", "none,sum,sum,sum")]));
            let dump = file.dump().unwrap();
            for mode in MODES {
                let copy = create(FileFormat::Xlsx)
                    .unwrap()
                    .batch(dump.items(), mode)
                    .unwrap();
                assert_eq!(
                    prop(copy.file(), TABLE, "totalFunction").as_deref(),
                    Some("none,sum,sum,sum")
                );
                assert!(
                    prop(copy.file(), "/Sheet1/C6", "formula")
                        .unwrap()
                        .contains("Sales[['#Items]]")
                );
            }
            assert!(
                prop(edit.unwrap().file(), "/Sheet1/C6", "formula")
                    .unwrap()
                    .contains("104,C2:C5")
            );
        } else {
            assert_eq!(edit.unwrap_err().property_wire(), Some("totalFunction"));
        }
    }
}

#[test]
fn copying_into_a_total_updates_the_declaration_with_the_heading() {
    let source = sales()
        .set("/Sheet1/D8", props! {Key::wire("value") => "Final"})
        .unwrap();
    let book = litchi_xlsx::Package::from_bytes(&source.to_bytes().unwrap()).unwrap();
    let mut edit = book.edit().unwrap();
    edit.copy_cells("Sheet1", "D8", "Sheet1", "D6")
        .unwrap()
        .unwrap();
    edit.sheet("Sheet1")
        .unwrap()
        .unwrap()
        .set("D1", "Balance")
        .unwrap();
    let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
    let file = open_bytes(bytes).unwrap();
    assert_eq!(
        prop(&file, TABLE, "totalLabel").as_deref(),
        Some("Total,,,Final")
    );
    assert_eq!(
        prop(&file, TABLE, "totalFunction").as_deref(),
        Some("none,sum,sum,none")
    );
    assert!(prop(&file, TABLE, "columns").unwrap().ends_with("Balance"));
}
