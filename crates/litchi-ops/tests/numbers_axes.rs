//! Reordering Numbers tables through the public operations.
#![cfg(feature = "numbers")]

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, Key, NewNode, Placement, create, open_bytes, props};

const TABLE: &str = "/sheet[1]/table[1]";

fn native(name: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers")
        .join(name);
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn prop(file: &File, target: &str, key: &str) -> Option<String> {
    file.get(&format!("{TABLE}/{target}"))
        .unwrap()
        .view()
        .format()
        .unwrap()
        .into_iter()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

#[test]
fn moves_and_swaps_keep_cell_metadata_and_restore_exactly() {
    for file in [
        create(FileFormat::Numbers).unwrap(),
        native("basic.numbers"),
    ] {
        let file = file
            .edit(|tx| {
                tx.set("/sheet[1]/table[1]/D4", props! {Key::wire("value")=> 25})?;
                tx.set(
                    "/sheet[1]/table[1]/D4",
                    props! {Key::wire("comment")=>"keep"},
                )?;
                tx.set(
                    "/sheet[1]/table[1]/row[4]",
                    props! {Key::wire("height")=>"44pt"},
                )?;
                tx.set(
                    "/sheet[1]/table[1]/col[4]",
                    props! {Key::wire("width")=>"55pt"},
                )?;
                Ok(())
            })
            .unwrap()
            .into_file();
        let source = file.to_bytes().unwrap();
        let edit = file
            .edit(|tx| {
                tx.move_to(
                    "/sheet[1]/table[1]/row[4]",
                    Placement::before("/sheet[1]/table[1]/row[2]")?,
                )?;
                tx.swap("/sheet[1]/table[1]/col[4]", "/sheet[1]/table[1]/col[2]")
            })
            .unwrap();
        let reopened = open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        assert_eq!(prop(&reopened, "B2", "value").as_deref(), Some("25"));
        assert_eq!(prop(&reopened, "B2", "comment").as_deref(), Some("keep"));
        assert_eq!(
            prop(&reopened, "row[2]", "height"),
            prop(&file, "row[4]", "height")
        );
        assert_eq!(
            prop(&reopened, "col[2]", "width"),
            prop(&file, "col[4]", "width")
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
        let mut movement = BatchItem::new("move");
        movement.path = Some("/sheet[1]/table[1]/col[4]".into());
        movement.index = Some(1);
        let mut exchange = BatchItem::new("swap");
        exchange.path = Some("/sheet[1]/table[1]/row[4]".into());
        exchange.path2 = Some("/sheet[1]/table[1]/row[2]".into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file
                .batch([movement.clone(), exchange.clone()], mode)
                .unwrap();
            assert_eq!(prop(batch.file(), "B2", "comment").as_deref(), Some("keep"));
        }
    }
}

#[test]
fn references_follow_their_targets_and_hosts() {
    let file = create(FileFormat::Numbers)
        .unwrap()
        .edit(|tx| {
            tx.set("/sheet[1]/table[1]/B2", props! {Key::wire("value")=> 1})?;
            tx.set("/sheet[1]/table[1]/B3", props! {Key::wire("value")=> 2})?;
            tx.set(
                "/sheet[1]/table[1]/D2",
                props! {Key::wire("formula")=>"=SUM($B$2:B3)+B3",Key::wire("cachedValue")=>5.0},
            )?;
            Ok(())
        })
        .unwrap()
        .into_file();
    let swapped = file
        .swap("/sheet[1]/table[1]/row[2]", "/sheet[1]/table[1]/row[3]")
        .unwrap();
    let shifted = swapped
        .move_to(
            "/sheet[1]/table[1]/col[2]",
            Placement::after("/sheet[1]/table[1]/col[4]").unwrap(),
        )
        .unwrap();
    let reopened = open_bytes(shifted.to_bytes().unwrap()).unwrap();
    assert_eq!(
        prop(&reopened, "C3", "formula").as_deref(),
        Some("=(SUM($D$2:D3)+D2)")
    );
    assert_eq!(prop(&reopened, "C3", "cachedValue"), None);
    assert_eq!(prop(&reopened, "D2", "value").as_deref(), Some("2"));
    let err = file
        .swap("/sheet[1]/table[1]/row[2]", "/sheet[1]/table[1]/row[5]")
        .unwrap_err();
    assert!(err.message().contains("split"), "{err}");
}

#[test]
fn merge_moves_as_one_rectangle() {
    let file = native("basic.numbers")
        .add(
            TABLE,
            NewNode::wire("mergeCell").prop(Key::wire("ref"), "D5:E6"),
        )
        .unwrap()
        .into_file();
    let moved = file
        .move_to("/sheet[1]/table[1]/row[2]", Placement::End)
        .unwrap();
    let reopened = open_bytes(moved.to_bytes().unwrap()).unwrap();
    assert_eq!(
        prop(&reopened, "mergeCell[1]", "ref").as_deref(),
        Some("D4:E5")
    );
    assert!(
        file.swap("/sheet[1]/table[1]/row[5]", "/sheet[1]/table[1]/row[9]")
            .is_err()
    );
}

#[test]
fn cross_table_formula_follows_the_source() -> Result<(), Box<dyn std::error::Error>> {
    use litchi_numbers::{
        Package,
        formula::{CellReference, Expression},
        table::cells::Input,
    };
    let book = Package::new()
        .edit_table_lifecycle(0)?
        .add("Source", 10, 5)?
        .commit()?
        .into_package();
    let book = book
        .edit_table_cells(0, 1)?
        .set_a1("B3", Input::number(9.)?)?
        .commit()?
        .into_package();
    let edit = book.edit_table_cells(0, 0)?;
    let source = edit.formula_table(0, 1)?;
    let book = edit
        .set_formula_a1(
            "D4",
            Expression::table_cell(&source, CellReference::relative(2, 1)),
        )?
        .commit()?
        .into_package();
    let book = book
        .edit_table_topology(0, 1)?
        .swap_rows(2, 4)?
        .move_column(1, 3)?
        .commit()?
        .into_package();
    let mut bytes = Vec::new();
    book.write_to(&mut bytes)?;
    let file = open_bytes(bytes)?;
    let formula = prop(&file, "D4", "formula").unwrap();
    assert!(formula.contains("D5"), "{formula}");
    Ok(())
}

#[test]
fn rows_and_sizes_cross_storage_boundaries() -> Result<(), Box<dyn std::error::Error>> {
    let book = litchi_numbers::Package::new()
        .edit_table_lifecycle(0)?
        .add("Tall", 65_537, 3)?
        .commit()?
        .into_package();
    let mut bytes = Vec::new();
    book.write_to(&mut bytes)?;
    let file = open_bytes(bytes)?
        .edit(|tx| {
            tx.set(
                "/sheet[1]/table[2]/B256",
                props! {Key::wire("value") => "first"},
            )?;
            tx.set(
                "/sheet[1]/table[2]/B257",
                props! {Key::wire("value") => "next"},
            )?;
            tx.set(
                "/sheet[1]/table[2]/row[256]",
                props! {Key::wire("height") => "52pt"},
            )
        })?
        .into_file();
    let moved = file.move_to("/sheet[1]/table[2]/row[256]", Placement::End)?;
    let reopened = open_bytes(moved.to_bytes()?)?;
    for (target, key, value) in [
        ("B256", "value", "next"),
        ("B65537", "value", "first"),
        ("row[65537]", "height", "52pt"),
    ] {
        let path = format!("/sheet[1]/table[2]/{target}");
        assert!(
            reopened
                .get(&path)?
                .view()
                .format()?
                .into_iter()
                .any(|p| p.key() == key && p.value().to_string() == value),
            "{path}"
        );
    }
    let smaller = reopened.remove("/sheet[1]/table[2]/row[2]")?;
    let smaller = open_bytes(smaller.to_bytes()?)?;
    let last = smaller.get("/sheet[1]/table[2]/row[65536]")?;
    assert!(
        last.view()
            .format()?
            .any(|p| p.key() == "height" && p.value().to_string() == "52pt")
    );
    assert_eq!(
        smaller
            .get("/sheet[1]/table[2]/B65536")?
            .view()
            .text()?
            .as_deref(),
        Some("first")
    );
    Ok(())
}

#[test]
fn only_results_that_read_the_reordered_cells_are_cleared() -> Result<(), Box<dyn std::error::Error>>
{
    use litchi_numbers::{
        Package,
        formula::{CellReference, Expression},
        table::cells::Input,
    };
    let mut book = Package::new()
        .edit_table_lifecycle(0)?
        .add("Source", 10, 5)?
        .commit()?
        .into_package();
    for (cell, value) in [("B3", 9.), ("B4", 9.), ("D2", 18.)] {
        book = book
            .edit_table_cells(0, 1)?
            .set_a1(cell, Input::number(value)?)?
            .commit()?
            .into_package();
    }
    let edit = book.edit_table_cells(0, 0)?;
    let handle = edit.formula_table(0, 1)?;
    let formula = Expression::table_cell(&handle, CellReference::relative(3, 1));
    let book = edit.set_formula_a1("C5", formula)?.commit()?.into_package();
    let mut bytes = Vec::new();
    book.write_to(&mut bytes)?;
    let mut file = open_bytes(bytes)?;
    // A reader is written before its source becomes a formula.
    for (cell, formula) in [("D5", "=D2+1"), ("D2", "=SUM(B3:B4)"), ("D6", "=B4*2")] {
        file = file.set(
            &format!("/sheet[1]/table[2]/{cell}"),
            props! {Key::wire("formula") => formula},
        )?;
    }
    let cached = |file: &File, path: &str| -> Option<String> {
        file.get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .into_iter()
            .find(|p| p.key() == "cachedValue")
            .map(|p| p.value().to_string())
    };
    let cells = [
        ("/sheet[1]/table[2]/D2", "18", true),
        ("/sheet[1]/table[2]/D5", "19", true),
        ("/sheet[1]/table[2]/D6", "18", false),
        ("/sheet[1]/table[1]/C5", "9", false),
    ];
    for (path, value, _) in cells {
        assert_eq!(cached(&file, path).as_deref(), Some(value), "{path}");
    }
    let unrelated = file.swap("/sheet[1]/table[2]/row[8]", "/sheet[1]/table[2]/row[9]")?;
    for (path, value, _) in cells {
        assert_eq!(cached(&unrelated, path).as_deref(), Some(value), "{path}");
    }
    let edit = file.swap("/sheet[1]/table[2]/col[2]", "/sheet[1]/table[2]/col[3]")?;
    for (path, value, _) in cells {
        assert_eq!(cached(&edit, path).as_deref(), Some(value), "{path}");
    }
    let edit = file.edit(|tx| tx.swap("/sheet[1]/table[2]/row[3]", "/sheet[1]/table[2]/row[4]"))?;
    let reopened = open_bytes(edit.file().to_bytes()?)?;
    for (path, value, cleared) in cells {
        let expected = (!cleared).then(|| value.to_owned());
        assert_eq!(cached(&reopened, path), expected, "{path}");
    }
    assert_eq!(
        edit.patch().inverse().apply(edit.file())?.to_bytes()?,
        file.to_bytes()?
    );
    assert_eq!(
        edit.patch().apply(&file)?.to_bytes()?,
        edit.file().to_bytes()?
    );
    Ok(())
}
