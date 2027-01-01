//! Empty Numbers tables must be editable across storage boundaries.
#![cfg(feature = "numbers")]

use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, File, ItemResult, Key, Props, create, open_bytes, props};

const BASIC: &[u8] = include_bytes!("../../../test-data/iwork/numbers/basic.numbers");
const TILED: &[u8] = include_bytes!("../../../test-data/iwork/numbers/tiled-controls.numbers");

fn table(rows: u32) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/sheet[1]".into());
    item.kind = Some("table".into());
    item.props = Some(Props::from_props(props! {Key::wire("rowCount")=>rows}).unwrap());
    item
}

fn set(path: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_props(props! {Key::wire(key)=>value}).unwrap());
    item
}

fn check(file: &File, path: &str, key: &str, expected: &str) {
    let node = file.get(path).unwrap();
    let prop = node
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap();
    assert_eq!(prop.to_string(), expected, "{path} {key}");
}

#[test]
fn added_table_has_all_strips_and_header_buckets() {
    let blank = create(FileFormat::Numbers).unwrap();
    for file in [
        blank.remove("/sheet[1]/table[1]").unwrap(),
        open_bytes(BASIC.to_vec()).unwrap(),
        open_bytes(TILED.to_vec()).unwrap(),
    ] {
        let first = file.query("table").unwrap().count() == 0;
        let path = if first {
            "/sheet[1]/table[1]"
        } else {
            "/sheet[1]/table[2]"
        };
        let before = file.to_bytes().unwrap();
        let added = file.apply(table(65_537)).unwrap();
        let mut edited = open_bytes(added.file().to_bytes().unwrap()).unwrap();
        let edits = [
            ("B257", "value", "second strip"),
            ("row[65536]", "height", "37pt"),
            ("row[65537]", "height", "41pt"),
            ("C65537", "value", "last strip"),
        ];
        for (suffix, key, value) in edits {
            edited = edited
                .set(
                    format!("{path}/{suffix}").as_str(),
                    props! {Key::wire(key)=>value},
                )
                .unwrap();
        }
        let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
        for (suffix, key, value) in edits {
            check(&reopened, &format!("{path}/{suffix}"), key, value);
        }
        assert_eq!(
            added
                .patch()
                .inverse()
                .apply(added.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn crossing_a_tile_boundary_in_either_batch_mode() {
    let file = create(FileFormat::Numbers).unwrap();
    let path = "/sheet[1]/table[2]/B257";
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file
            .batch(
                [
                    table(257),
                    set(path, "value", "tail"),
                    set(path, "value", "tail"),
                ],
                mode,
            )
            .unwrap();
        assert!(
            batch
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_)))
        );
        check(batch.file(), path, "value", "tail");
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn first_table_uses_the_theme_after_the_last_table_is_removed() {
    for file in [
        create(FileFormat::Numbers).unwrap(),
        open_bytes(BASIC.to_vec()).unwrap(),
    ] {
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/sheet[1]/table[1]".into());
        let path = "/sheet[1]/table[1]/B257";
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file
                .batch(
                    [
                        remove.clone(),
                        table(257),
                        set(path, "value", "replacement"),
                    ],
                    mode,
                )
                .unwrap();
            assert!(
                batch
                    .value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(_)))
            );
            let reopened = open_bytes(batch.file().to_bytes().unwrap()).unwrap();
            check(&reopened, path, "value", "replacement");
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn private_strips_fit_the_registry_of_a_million_row_table() {
    let file = open_bytes(BASIC.to_vec()).unwrap();
    let added = file.apply(table(1_048_576)).unwrap();
    check(added.file(), "/sheet[1]/table[2]", "rowCount", "1048576");
    let restored = added.file().remove("/sheet[1]/table[2]").unwrap();
    check(&restored, "/sheet[1]", "tableCount", "1");
}

#[test]
fn imported_formula_can_read_the_entire_preceding_strip() {
    let file = create(FileFormat::Numbers)
        .unwrap()
        .apply(table(257))
        .unwrap();
    let csv = "1\n".repeat(256) + "=SUM(A1:A256)";
    let imported = file
        .file()
        .import(
            "/sheet[1]/table[2]",
            csv.as_bytes(),
            &litchi_ops::import::Options::csv().formulas(true),
        )
        .unwrap();
    let reopened = open_bytes(imported.file().to_bytes().unwrap()).unwrap();
    check(&reopened, "/sheet[1]/table[2]/A257", "cachedValue", "256");
}

#[test]
fn removing_the_only_row_of_the_last_strip_drops_the_strip() {
    let file = create(FileFormat::Numbers)
        .unwrap()
        .apply(table(257))
        .unwrap();
    let path = "/sheet[1]/table[2]";
    for row in ["row[10]", "row[257]"] {
        let removed = file
            .file()
            .edit(|edit| edit.remove(format!("{path}/{row}").as_str()))
            .unwrap();
        let reopened = open_bytes(removed.file().to_bytes().unwrap()).unwrap();
        check(&reopened, path, "rowCount", "256");
        let edited = reopened
            .set(
                format!("{path}/B256").as_str(),
                props! {Key::wire("value")=>"last"},
            )
            .unwrap();
        check(&edited, &format!("{path}/B256"), "value", "last");
        assert_eq!(
            removed
                .patch()
                .inverse()
                .apply(removed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.file().to_bytes().unwrap()
        );
    }
}

#[test]
fn appending_across_a_strip_boundary_allows_text_and_formulas() {
    for file in [
        create(FileFormat::Numbers).unwrap(),
        open_bytes(BASIC.to_vec()).unwrap(),
    ] {
        let base = file.apply(table(256)).unwrap();
        let source = base.file().to_bytes().unwrap();
        let path = "/sheet[1]/table[2]";
        let added = base
            .file()
            .edit(|tx| {
                tx.add(path, litchi_ops::NewNode::wire("row"))?;
                tx.set(
                    "/sheet[1]/table[2]/B257",
                    props! { Key::wire("value") => "new" },
                )?;
                tx.set(
                    "/sheet[1]/table[2]/C257",
                    props! { Key::wire("formula") => "=A257+1" },
                )
            })
            .unwrap();
        let reopened = open_bytes(added.file().to_bytes().unwrap()).unwrap();
        check(&reopened, "/sheet[1]/table[2]/B257", "value", "new");
        check(&reopened, "/sheet[1]/table[2]/C257", "formula", "=(A257+1)");
        assert_eq!(
            added
                .patch()
                .inverse()
                .apply(added.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
    }
}

#[test]
fn insertion_and_removal_carry_the_last_stored_row_across_strips() {
    let base = open_bytes(BASIC.to_vec())
        .unwrap()
        .apply(table(256))
        .unwrap();
    let mut insert = BatchItem::new("add");
    insert.parent = Some("/sheet[1]/table[2]".into());
    insert.kind = Some("row".into());
    insert.index = Some(2);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = base
            .file()
            .batch(
                [
                    set("/sheet[1]/table[2]/B256", "value", "tail"),
                    insert.clone(),
                    set("/sheet[1]/table[2]/C257", "value", "new"),
                ],
                mode,
            )
            .unwrap();
        assert!(
            batch
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_)))
        );
        let reopened = open_bytes(batch.file().to_bytes().unwrap()).unwrap();
        check(&reopened, "/sheet[1]/table[2]/B257", "value", "tail");
        let removed = reopened.remove("/sheet[1]/table[2]/row[3]").unwrap();
        check(&removed, "/sheet[1]/table[2]/B256", "value", "tail");
        check(&removed, "/sheet[1]/table[2]/C256", "value", "new");
    }
}
