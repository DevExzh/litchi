//! Array ownership and cache consistency across cell edit paths.
use super::*;
use litchi_ops::{BatchItem, Props, import::Options};

#[test]
fn delimited_import_checks_even_equal_followers_before_formatting() {
    let book = inputs()
        .set("/Sheet1/A2", props! { Key::wire("value") => 22646 })
        .unwrap()
        .set(
            "/Sheet1/B1:B2",
            props! { Key::wire("arrayformula") => "A1:A2*2" },
        )
        .unwrap();
    let before = book.to_bytes().unwrap();
    for (options, separator) in [(Options::csv(), ","), (Options::tsv(), "\t")] {
        for field in ["2024-01-01", "2024-01-01T00:00:00", "45292", "12"] {
            let data = format!("99{separator}{field}\n");
            let err = book
                .import("/Sheet1/A2", data.as_bytes(), &options)
                .expect_err("partial array");
            assert!(
                err.message().contains("range-scoped formula"),
                "{}",
                err.message()
            );
            assert_eq!(book.to_bytes().unwrap(), before);
        }
    }
}

fn set(
    at: &'static str,
    key: &'static str,
    value: impl Into<litchi_ops::PropValue<'static>>,
) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(at.into());
    item.props = Some(Props::new().with(Key::wire(key), value.into()));
    item
}

#[test]
fn automatic_cell_placement_skips_unstored_followers() {
    for expression in ["2+2", "TRANSPOSE(A2:A4)"] {
        let first = set("/Sheet1/A1:C1", "arrayformula", expression);
        let mut add = BatchItem::new("add");
        add.kind = Some("cell".into());
        add.parent = Some("/Sheet1".into());
        for key in ["bold", "value"] {
            add.props = Some(if key == "bold" {
                Props::new().with(Key::wire(key), true)
            } else {
                Props::new().with(Key::wire(key), "tail")
            });
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let copy = create(FileFormat::Xlsx)
                    .unwrap()
                    .batch([first.clone(), add.clone()], mode)
                    .unwrap();
                let target = copy.file().get("/Sheet1/D1").unwrap();
                if key == "bold" {
                    assert!(
                        target
                            .view()
                            .format()
                            .unwrap()
                            .any(|f| f.key() == "font.bold" && f.value().to_string() == "true")
                    );
                } else {
                    assert_eq!(target.view().text().unwrap().as_deref(), Some("tail"));
                }
            }
        }
    }
}

#[test]
fn changing_inputs_invalidates_unchanged_arrays_in_both_orders() {
    let book = inputs()
        .set("/Sheet1/A2", props! {Key::wire("value")=>6})
        .unwrap()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula")=>"A1:A2*2"},
        )
        .unwrap();
    let mut steps = [
        set("/Sheet1/B1:B2", "arrayformula", "A1:A2*2"),
        set("/Sheet1/A2", "value", 99),
    ];
    for _ in 0..2 {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changed = book.batch(&steps, mode).unwrap();
            assert_eq!(prop(changed.file(), "cachedValue"), None);
            assert_ne!(
                changed
                    .file()
                    .get("/Sheet1/B2")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("12")
            );
        }
        steps.reverse();
    }
}

#[test]
fn rust_transaction_never_leaves_a_speculative_array_result() {
    for expression in ["3+4", "B1+1"] {
        let book = create(FileFormat::Xlsx).unwrap();
        let result = book
            .edit(|tx| {
                tx.set("/Sheet1/B1:B2", props! {Key::wire("arrayformula")=>"C1*2"})?;
                tx.set("/Sheet1/C1", props! {Key::wire("arrayformula")=>expression})?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        assert_eq!(prop(result.file(), "cachedValue"), None);
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            book.to_bytes().unwrap()
        );
    }
}

#[test]
fn unchanged_inputs_preserve_bytes_and_changed_inputs_reach_nested_results() {
    let book = inputs()
        .set("/Sheet1/C1", props! {Key::wire("arrayformula")=>"A1*2"})
        .unwrap()
        .set("/Sheet1/B1:B2", props! {Key::wire("arrayformula")=>"C1+1"})
        .unwrap();
    assert_eq!(prop(&book, "cachedValue").as_deref(), Some("7"));
    let mut same = [
        set("/Sheet1/B1:B2", "arrayformula", "C1+1"),
        set("/Sheet1/A1", "value", 3),
    ];
    for _ in 0..2 {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = book.batch(&same, mode).unwrap();
            assert_eq!(edit.file().to_bytes().unwrap(), book.to_bytes().unwrap());
        }
        same.reverse();
    }
    let unrelated = book
        .set("/Sheet1/E2", props! {Key::wire("value")=>9})
        .unwrap();
    assert_eq!(prop(&unrelated, "cachedValue"), prop(&book, "cachedValue"));
    let changed = book
        .set("/Sheet1/A1", props! {Key::wire("value")=>7})
        .unwrap();
    assert_eq!(changed.query("cell[cachedValue]").unwrap().count(), 0);
    assert_eq!(prop(&changed, "formula").as_deref(), Some("C1+1"));
}

#[test]
fn input_edits_reach_ordinary_formulas_and_names_without_rewriting_formula_markup() {
    let mut opc = litchi_xlsx::Package::new().unwrap().into_plain_opc();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let part = opc.get_part_mut(&uri).unwrap();
    let anchor = r#"<f t="array" ref="B1:B2" aca="1">C1*2</f>"#;
    let xml = std::str::from_utf8(part.blob()).unwrap().replace("<sheetData/>", &format!(
        r#"<sheetData><row r="1"><c r="A1"><v>3</v></c><c r="B1">{anchor}<v>12</v></c><c r="C1"><f>Amount*2</f><v>6</v></c></row><row r="2"><c r="B2"><v>12</v></c></row></sheetData>"#
    ));
    part.set_blob(xml.into_bytes());
    let main = litchi_opc::PackURI::new("/xl/workbook.xml").unwrap();
    let workbook = opc.get_part_mut(&main).unwrap();
    let xml = std::str::from_utf8(workbook.blob()).unwrap().replace("</sheets>", r#"</sheets><definedNames><definedName name="Amount">Sheet1!$A$1</definedName></definedNames>"#);
    workbook.set_blob(xml.into_bytes());
    let book = open_bytes(
        litchi_xlsx::Package::from_opc(opc)
            .unwrap()
            .to_plain_bytes()
            .unwrap(),
    )
    .unwrap();
    assert_eq!(prop(&book, "cachedValue").as_deref(), Some("12"));
    let changed = book
        .set("/Sheet1/A1", props! {Key::wire("value")=>5})
        .unwrap();
    assert_eq!(prop(&changed, "cachedValue"), None);
    let published = litchi_xlsx::Package::from_bytes(&changed.to_bytes().unwrap())
        .unwrap()
        .into_plain_opc();
    let sheet = std::str::from_utf8(published.get_part(&uri).unwrap().blob()).unwrap();
    assert!(sheet.contains(anchor));
    assert!(!sheet.contains("<v>12</v>"));
    let wb = std::str::from_utf8(published.get_part(&main).unwrap().blob()).unwrap();
    assert!(wb.contains("fullCalcOnLoad="));
}

#[test]
fn sorting_inputs_clears_only_affected_arrays() {
    let book = inputs()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula")=>"A1:A2*2"},
        )
        .unwrap()
        .set("/Sheet1/C1", props! {Key::wire("arrayformula")=>"2+2"})
        .unwrap();
    let sorted = book
        .set("/Sheet1/A1:A2", props! {Key::wire("sort")=>"A desc"})
        .unwrap();
    assert_eq!(prop(&sorted, "cachedValue"), None);
    assert_eq!(
        sorted
            .get("/Sheet1/C1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("4")
    );
    assert_eq!(
        sorted
            .get("/Sheet1/A1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("5")
    );
    assert!(
        book.set("/Sheet1/B1:B2", props! {Key::wire("sort")=>"B desc"})
            .is_err()
    );
}

#[test]
fn pivot_results_invalidate_arrays_that_reference_the_report() {
    let book = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A1", props! {Key::wire("value")=>"Product"})
        .unwrap()
        .set("/Sheet1/B1", props! {Key::wire("value")=>"Revenue"})
        .unwrap()
        .set("/Sheet1/A2", props! {Key::wire("value")=>"x"})
        .unwrap()
        .set("/Sheet1/B2", props! {Key::wire("value")=>3})
        .unwrap()
        .set("/Sheet1/A3", props! {Key::wire("value")=>"y"})
        .unwrap()
        .set("/Sheet1/B3", props! {Key::wire("value")=>6})
        .unwrap()
        .set("/Sheet1/F1:F2", props! {Key::wire("arrayformula")=>"E2*2"})
        .unwrap();
    assert_eq!(book.query("cell[cachedValue]").unwrap().count(), 1);
    let pivot = book
        .add(
            "/Sheet1",
            NewNode::wire("pivottable")
                .prop(Key::wire("source"), "Sheet1!A1:B3")
                .prop(Key::wire("rows"), "Product")
                .prop(Key::wire("values"), "Revenue:sum")
                .prop(Key::wire("position"), "D1"),
        )
        .unwrap();
    assert_eq!(pivot.file.query("cell[cachedValue]").unwrap().count(), 0);
    let added = pivot
        .file
        .set("/Sheet1/F1:F2", props! {Key::wire("arrayformula")=>"E2*3"})
        .unwrap();
    assert_eq!(added.query("cell[cachedValue]").unwrap().count(), 1);
    let removed = added.remove("/Sheet1/pivottable[1]").unwrap();
    assert_eq!(removed.query("cell[cachedValue]").unwrap().count(), 0);
}

#[test]
fn unrelated_tail_does_not_suppress_array_results() {
    let book = inputs()
        .set("/Sheet1/A2", props! {Key::wire("value")=>6})
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = book
            .batch(
                [
                    set("/Sheet1/B1:B2", "arrayformula", "A1:A2*2"),
                    set("/Sheet1/D1", "value", 8),
                ],
                mode,
            )
            .unwrap();
        assert_eq!(prop(copy.file(), "cachedValue").as_deref(), Some("6"));
        assert_eq!(
            copy.file()
                .get("/Sheet1/B2")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("12")
        );
    }
}

#[test]
fn a_failed_disjoint_set_does_not_change_the_previous_cache_or_item_order() {
    let result = inputs()
        .batch(
            [
                set("/Sheet1/B1:B2", "arrayformula", "=A1:A2*2"),
                set("/Sheet1/D1", "formula", "==NA"),
                set("/Sheet1/E1", "value", "7"),
            ],
            BatchMode::BestEffort,
        )
        .unwrap();
    assert!(matches!(
        result.value()[1],
        litchi_ops::ItemResult::Failed(_)
    ));
    assert_eq!(prop(result.file(), "cachedValue").as_deref(), Some("6"));
    assert_eq!(
        result
            .file()
            .get("/Sheet1/E1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("7")
    );
}

#[test]
fn native_bulk_assignment_checks_followers_before_pruning() {
    let file = inputs()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula")=>"A1:A2*2"},
        )
        .unwrap();
    let original = litchi_xlsx::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let limited =
        litchi_xlsx::workbook::EditOptions::default().with_max_retained_bytes(64 * 1024 * 1024);
    for mut edit in [
        original.edit().unwrap(),
        original.edit_with_options(limited).unwrap(),
    ] {
        let mut sheet = edit.sheet("Sheet1").unwrap().unwrap();
        sheet.set("A2", 99).unwrap();
        sheet.set("B2", 10).unwrap();
        assert!(matches!(
            edit.commit(),
            Err(litchi_xlsx::Error::EditBlocked {
                reason: litchi_xlsx::EditBlock::GroupFormula,
                ..
            })
        ));
    }
}

#[test]
fn refreshing_a_scalar_cache_keeps_unrelated_array_results() {
    let mut opc = litchi_xlsx::Package::new().unwrap().into_plain_opc();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let part = opc.get_part_mut(&uri).unwrap();
    let row = r#"<sheetData><row r="1"><c r="A1"><f>2+3</f></c><c r="B1"><f t="array" ref="B1">_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(12)</f><v>13</v></c></row></sheetData>"#;
    let xml = std::str::from_utf8(part.blob())
        .unwrap()
        .replace("<sheetData/>", row);
    part.set_blob(xml.into_bytes());
    let original = open_bytes(
        litchi_xlsx::Package::from_opc(opc)
            .unwrap()
            .to_plain_bytes()
            .unwrap(),
    )
    .unwrap();
    let result = original
        .refresh(&litchi_ops::refresh::Options::new().write_cache(true))
        .unwrap();
    assert_eq!(
        result
            .file()
            .get("/Sheet1/A1")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("5")
    );
    assert_eq!(prop(result.file(), "cachedValue").as_deref(), Some("13"));
}

#[test]
fn shifting_a_whole_array_never_clears_the_cell_that_takes_its_place() {
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A3:A4", props! {Key::wire("value")=>3})
        .unwrap()
        .set(
            "/Sheet1/B3:B4",
            props! {Key::wire("arrayformula")=>"A3:A4*2"},
        )
        .unwrap()
        .set("/Sheet1/B5", props! {Key::wire("value")=>"keep"})
        .unwrap();
    let mut shift = BatchItem::new("remove");
    shift.path = Some("/Sheet1/A1:B1".into());
    shift.props = Some(Props::new().with(Key::wire("shift"), "up"));
    let after = file.apply(shift).unwrap();
    assert_eq!(
        after
            .file()
            .get("/Sheet1/B4")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("keep")
    );
    let node = after.file().get("/Sheet1/B2").unwrap();
    assert!(
        node.view()
            .format()
            .unwrap()
            .any(|f| f.key() == "arrayref" && f.value().to_string() == "B2:B3")
    );
    assert_eq!(
        after
            .patch()
            .inverse()
            .apply(after.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}
