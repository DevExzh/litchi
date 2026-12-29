//! Picture runs must behave like the corresponding individual commands.
use super::{Must, PNG, part, workbook};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Key, Props};

fn add(src: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/Sheet1".into());
    item.kind = Some("picture".into());
    item.props = Some(Props::new().with(Key::wire("src"), src));
    item
}

const CID: &str = "cid:Pictures/image1.png";

#[test]
fn pictures_share_one_commit_and_preserve_individual_paths() {
    let file = workbook();
    let mut items = vec![add(PNG), add(CID), add(PNG), add(CID)];
    for (item, anchor) in items
        .iter_mut()
        .zip(["B2:D4", "absolute", "B2:D4", "absolute"])
    {
        let props = item.props.as_mut().unwrap();
        props.push(Key::wire("anchor"), anchor);
        props.push(Key::wire("contrast"), 15);
    }
    let mut serial = file.clone();
    let mut paths = Vec::new();
    for item in &items {
        let single = serial.batch([item], BatchMode::Atomic).must();
        let ItemResult::Applied(a) = &single.value()[0] else {
            panic!("picture failed")
        };
        paths.push(a.path.clone());
        serial = single.into_file();
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file.batch(&items, mode).must();
        assert_eq!(batch.diagnostics().commits(), 1);
        assert_eq!(batch.diagnostics().operations(), items.len());
        for (result, path) in batch.value().iter().zip(&paths) {
            let ItemResult::Applied(a) = result else {
                panic!("picture failed")
            };
            assert_eq!(&a.path, path);
            assert!(a.changed && a.warnings.is_empty());
        }
        assert_eq!(
            part(batch.file(), "content.xml"),
            part(&serial, "content.xml")
        );
        assert_eq!(batch.file().to_bytes().must(), serial.to_bytes().must());
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
}

#[test]
fn bad_picture_does_not_change_the_numbering_or_split_every_item() {
    let file = workbook();
    let mut items = vec![add(CID); 32];
    items[0] = add(PNG);
    items[17] = add("cid:Pictures/missing.png");
    let err = file.batch(&items, BatchMode::Atomic).err().unwrap();
    assert_eq!(err.item(), Some(17));
    let single = file.batch([&items[17]], BatchMode::Atomic).err().unwrap();
    assert_eq!(err.code(), single.code());
    let batch = file.batch(&items, BatchMode::BestEffort).must();
    assert!(
        matches!(&batch.value()[17], ItemResult::Failed(e) if e.item() == Some(17) && e.code() == single.code())
    );
    assert!(batch.diagnostics().commits() < 10);
    assert_eq!(batch.file().query("picture").must().count(), 31);
    assert_eq!(
        batch
            .patch()
            .inverse()
            .apply(batch.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
}

#[test]
fn a_large_dump_emits_one_payload_and_replays_all_anchors() {
    let file = litchi_ops::create(litchi_core::FileFormat::Ods).must();
    let mut items = vec![add(CID); 700];
    items[0] = add(PNG);
    for (i, item) in items.iter_mut().enumerate() {
        item.props
            .as_mut()
            .unwrap()
            .push(Key::wire("anchor"), format!("B{}", i + 1));
    }
    let batch = file.batch(&items, BatchMode::Atomic).must();
    assert_eq!(batch.diagnostics().commits(), 1);
    let dump = batch.file().dump().must();
    let json = serde_json::to_string(dump.items()).unwrap();
    assert_eq!(json.matches("base64,").count(), 1);
    assert_eq!(json.matches("cid:").count(), 699);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = file.batch(dump.items(), mode).must();
        assert_eq!(replay.file().query("picture").must().count(), 700);
    }
}

#[test]
fn a_skipped_key_keeps_the_picture_and_its_references() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = workbook();
    let mut first = add(PNG);
    first
        .props
        .as_mut()
        .unwrap()
        .push(Key::wire("sHaDoW"), "unrecognized");
    first
        .props
        .as_mut()
        .unwrap()
        .push(Key::wire("name"), "Photo");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let batch = file
            .batch_with([first.clone(), add(CID), add(CID)], &options)
            .must();
        let ItemResult::Applied(result) = &batch.value()[0] else {
            panic!("picture failed")
        };
        assert_eq!(result.warnings[0].property_wire(), Some("sHaDoW"));
        assert!(result.changed);
        assert_eq!(
            super::prop(batch.file(), "/Sheet1/picture[1]", "name").as_deref(),
            Some("Photo")
        );
        assert_eq!(batch.file().query("picture").must().count(), 3);
    }
}

#[test]
fn cell_parents_keep_their_addresses_and_shared_image() {
    let file = litchi_ops::create(litchi_core::FileFormat::Ods).must();
    let mut items = [add(PNG), add(CID), add(CID)];
    for (item, parent) in items
        .iter_mut()
        .zip(["/Sheet1/C4", "/Sheet1/A3", "/Sheet1/B2"])
    {
        item.parent = Some(parent.into());
    }
    let batch = file.batch(&items, BatchMode::Atomic).must();
    assert_eq!(batch.diagnostics().commits(), 1);
    let mut serial = file;
    for item in &items {
        serial = serial.apply(item).must().into_file();
    }
    assert_eq!(
        part(batch.file(), "content.xml"),
        part(&serial, "content.xml")
    );
}

#[test]
fn page_and_cell_pictures_share_an_empty_sheet_and_keep_manifest_order() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Ods).must();
    let mut items = [
        add(PNG),
        add("data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=="),
        add(CID),
    ];
    items[0].parent = Some("/Sheet1/D5".into());
    items[2].parent = Some("/Sheet1/B5".into());
    let mut serial = blank.clone();
    for item in &items {
        serial = serial.apply(item).must().into_file();
    }
    let batch = blank.batch(&items, BatchMode::Atomic).must();
    assert_eq!(batch.diagnostics().commits(), 1);
    assert_eq!(batch.file().to_bytes().must(), serial.to_bytes().must());
}

#[test]
fn repeated_rows_and_cells_publish_once_in_any_anchor_order() {
    let rows = r#"<table:table-row table:number-rows-repeated="1048576"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>"#;
    let file = super::structure::input("", "", rows, "", "");
    let vertical: Vec<_> = (10..110).map(|i| format!("B{i}")).collect();
    let horizontal: Vec<_> = ('D'..='W').map(|col| format!("{col}11")).collect();
    let mixed = horizontal
        .iter()
        .chain(vertical.iter().rev())
        .cloned()
        .collect();
    for anchors in [vertical, horizontal, mixed] {
        let items: Vec<_> = anchors
            .iter()
            .enumerate()
            .map(|(i, anchor)| {
                let mut item = add(if i == 0 { PNG } else { CID });
                item.parent = Some("/S".into());
                item.props
                    .as_mut()
                    .unwrap()
                    .push(Key::wire("anchor"), anchor.clone());
                item
            })
            .collect();
        let mut serial = file.clone();
        for item in &items {
            serial = serial.apply(item).must().into_file();
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch(&items, mode).must();
            assert_eq!(batch.diagnostics().commits(), 1);
            assert_eq!(batch.file().to_bytes().must(), serial.to_bytes().must());
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .must()
                    .to_bytes()
                    .must(),
                file.to_bytes().must()
            );
        }
    }
}

#[test]
fn objects_only_belong_to_the_first_copy_of_nested_runs() {
    let file = super::picture_frames::repeated(
        6,
        6,
        r#"<office:annotation/><draw:rect draw:name="Stamp"/>"#,
    );
    let mut serial = file.clone();
    let mut items = Vec::new();
    for anchor in ["F7", "C4", "D4", "C3", "F3", "J4"] {
        let mut item = add(PNG);
        item.props
            .as_mut()
            .unwrap()
            .push(Key::wire("anchor"), anchor);
        serial = serial.apply(&item).must().into_file();
        items.push(item);
    }
    let batch = file.batch(items, BatchMode::Atomic).must();
    assert_eq!(batch.diagnostics().commits(), 1);
    let xml = part(batch.file(), "content.xml");
    assert_eq!(xml.matches("<office:annotation").count(), 1);
    assert_eq!(xml.matches("Stamp").count(), 1);
    assert_eq!(xml, part(&serial, "content.xml"));
}
#[test]
fn dump_replays_pictures_across_blank_row_gaps_in_one_commit() {
    for (n, step, rows) in [(10, 1, 0), (3000, 1, 0), (1000, 3, 340)] {
        let blank = litchi_ops::create(litchi_core::FileFormat::Ods).must();
        let mut grid = vec![];
        for i in 0..rows.max(1) {
            let mut item = BatchItem::new("set");
            item.path = Some(if rows == 0 {
                "/Sheet1/Z2000".into()
            } else {
                format!("/Sheet1/A{}", 10 * i + 1).into()
            });
            item.props = Some(Props::new().with(Key::wire("value"), "1"));
            grid.push(item);
        }
        let base = blank.batch(&grid, BatchMode::Atomic).must().into_file();
        let mut items = vec![add(CID); n];
        items[0] = add(PNG);
        for (i, item) in items.iter_mut().enumerate() {
            item.props
                .as_mut()
                .unwrap()
                .push(Key::wire("anchor"), format!("B{}", i * step + 1));
        }
        let book = base.batch(items, BatchMode::Atomic).must();
        assert_eq!(book.diagnostics().commits(), 1);
        let dump = book.file().dump().must();
        let split = dump.items().len() - n;
        assert_eq!(
            dump.items()
                .iter()
                .filter(|item| item.kind.as_deref() == Some("picture"))
                .count(),
            n
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let grid = blank.batch(&dump.items()[..split], mode).must().into_file();
            let replay = grid.batch(&dump.items()[split..], mode).must();
            assert_eq!(replay.diagnostics().commits(), 1);
            assert_eq!(replay.file().query("picture").must().count(), n);
        }
    }
}
