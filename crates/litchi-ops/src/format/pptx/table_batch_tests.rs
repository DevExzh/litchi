//! Batches over the cells of one table do not index the table per cell.

use super::node::table_scans;
use crate::{BatchItem, BatchMode, File, ItemResult, Key, Props};

fn open() -> File {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/ooxml/pptx/shapes.pptx"
    );
    crate::open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn items(step: &str, key: &'static str, value: &'static str) -> Vec<BatchItem<'static>> {
    (0..6)
        .map(|cell| {
            let (row, column) = (cell / 3 + 1, cell % 3 + 1);
            let mut item = BatchItem::new("set");
            item.path = Some(format!("/slide[1]/table[1]/tr[{row}]/tc[{column}]{step}").into());
            item.props = Some(Props::new().with(Key::wire(key), value));
            item
        })
        .collect()
}

#[test]
fn a_batch_indexes_the_table_equally_often_for_two_cells_and_for_six() {
    for (step, key, value) in [
        ("", "fill", "A0A0A0"),
        ("/paragraph[1]", "align", "right"),
        ("/paragraph[1]/run[1]", "bold", "true"),
    ] {
        let scans = [2, 6].map(|cells| {
            let mut items = items(step, key, value);
            items.truncate(cells);
            let mut file = open();
            // The second pass sets the values the first one wrote.
            [true, false].map(|changed| {
                table_scans::take();
                let commit = file.batch(items.clone(), BatchMode::Atomic).unwrap();
                let scans = table_scans::take();
                assert!(commit.value().iter().all(|result| matches!(
                    result,
                    ItemResult::Applied(applied) if applied.changed == changed
                )));
                file = commit.file().clone();
                scans
            })
        });
        assert_eq!(scans[0], scans[1], "{step}");
        assert!(scans[1].iter().all(|scans| *scans <= 2), "{step} {scans:?}");
    }
}

#[test]
fn a_plain_table_dump_does_not_parse_rich_cell_bodies() {
    use super::node::body_reads;
    use crate::NewNode;
    let blank = crate::create(litchi_core::FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file;
    let data = vec!["a,b,c"; 100].join(";");
    let file = blank
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), data.clone()),
        )
        .unwrap()
        .file;
    body_reads::take();
    let dump = file.dump().unwrap();
    let table = dump
        .items()
        .iter()
        .find(|i| i.kind.as_deref() == Some("table"))
        .unwrap();
    assert_eq!(
        table
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("data"))
            .unwrap()
            .as_text(),
        Some(data.as_str())
    );
    assert_eq!(body_reads::take(), 0);
}
