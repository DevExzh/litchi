//! Worksheet sizes share a native edit without changing command outcomes.
#![cfg(feature = "xlsb")]

use litchi_ops::{
    BatchItem, BatchMode, EditOptions, ItemResult, Props, batch, transaction::SemanticLimits,
};
use litchi_xlsb::builder::{Builder, Worksheet};

fn size(path: String, key: &'static str, value: i64) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([(key, value)]));
    item
}

#[test]
fn sizes_and_intervening_values_share_history_and_undo_exactly() {
    let mut sheet = Worksheet::new("Data");
    for row in 0..2000 {
        sheet.set_cell(row, 0, row as f64);
    }
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    let original = book.build().unwrap().to_bytes().unwrap();
    let file = litchi_ops::open_bytes(original.clone()).unwrap();
    let items = (1..=1000)
        .flat_map(|n| {
            [
                size(format!("/Data/row[{n}]"), "height", 24),
                size(format!("/Data/col[{n}]"), "width", 14),
                size(format!("/Data/A{n}"), "value", n),
            ]
        })
        .collect::<Vec<_>>();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let limits = SemanticLimits::builder()
            .max_snapshot_bytes(4 * 1024 * 1024)
            .unwrap()
            .build()
            .unwrap();
        let commit = file
            .batch_with_options(&items, mode, EditOptions::new().semantic_limits(limits))
            .unwrap();
        assert_eq!(commit.diagnostics().operations(), items.len());
        assert_eq!(commit.diagnostics().commits(), 2);
        assert!(
            commit
                .value()
                .iter()
                .all(|r| matches!(r,ItemResult::Applied(a) if a.changed))
        );
        let again = commit.file().batch(&items, mode).unwrap();
        assert_eq!(
            again.file().to_bytes().unwrap(),
            commit.file().to_bytes().unwrap()
        );
        assert!(
            again
                .value()
                .iter()
                .all(|r| matches!(r,ItemResult::Applied(a) if !a.changed))
        );
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), original);
    }
}

#[test]
fn mixed_sizes_match_single_commands_including_splits_and_retries() {
    let mut sheet = Worksheet::new("Data");
    sheet.set_column_span(1, 6, Some(12.5), true);
    sheet.set_cell(4, 2, "shared");
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    let original = book.build().unwrap().to_bytes().unwrap();
    let file = litchi_ops::open_bytes(original.clone()).unwrap();
    let items = batch::from_bytes(
        br#"[
        {"command":"set","path":"/Data/col[F]","props":{"width":16}},
        {"command":"set","path":"/Data/row[7]","props":{"height":20}},
        {"command":"set","path":"/Data/col[C]","props":{"width":12.5}},
        {"command":"set","path":"/Data/C5","props":{"value":"replacement"}},
        {"command":"set","path":"/Data/col[A]","props":{"width":8}},
        {"command":"set","path":"/Data/col[C]","props":{"width":16}},
        {"command":"set","path":"/Data/row[2]","props":{"height":"19pt"}},
        {"command":"set","path":"/Data/col[F]","props":{"width":12.5}},
        {"command":"set","path":"/Data/row[7]","props":{"height":20}},
        {"command":"set","path":"/Data/col[B]","props":{"width":256}},
        {"command":"set","path":"/Data/col[B]","props":{"width":11}},
        {"command":"set","path":"/Data/col[E]","props":{"width":13}},
        {"command":"set","path":"/Data/col[E]","props":{"width":13,"unknown":true}},
        {"command":"set","path":"/Data/row[7]","props":{"height":22}},
        {"command":"set","path":"/Data/row[7]","props":{"height":20}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    assert_eq!(
        file.batch(&items, BatchMode::Atomic).unwrap_err().item(),
        Some(9)
    );
    let options = batch::Options::new()
        .mode(BatchMode::BestEffort)
        .unsupported(batch::Unsupported::Warn);
    let commit = file.batch_with(&items, &options).unwrap();
    let mut current = file.clone();
    for (index, (item, result)) in items.iter().zip(commit.value()).enumerate() {
        match (current.apply_with(item, &options), result) {
            (Ok(single), ItemResult::Applied(actual)) => {
                assert_eq!(single.value().changed, actual.changed, "item {index}");
                assert_eq!(single.value().warnings.len(), actual.warnings.len());
                current = single.into_file();
            },
            (Err(error), ItemResult::Failed(actual)) => {
                assert_eq!(actual.item(), Some(index));
                assert_eq!(actual.code(), error.code());
            },
            _ => panic!("unexpected outcome at {index}"),
        }
    }
    assert_eq!(
        current.to_bytes().unwrap(),
        commit.file().to_bytes().unwrap()
    );
    assert_eq!(file.to_bytes().unwrap(), original);
}

#[test]
fn inserting_a_cell_before_a_height_preserves_the_next_rows_prefix() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/ooxml/xlsb/cond_format.xlsb").to_vec(),
    )
    .unwrap();
    let items = [
        size("/sheet[1]/col[A]".into(), "width", 16),
        size("/sheet[1]/A2".into(), "value", 123),
        size("/sheet[1]/row[2]".into(), "height", 21),
    ];
    let expected = items
        .iter()
        .fold(file.clone(), |file, item| {
            file.apply(item).unwrap().into_file()
        })
        .to_bytes()
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&items, mode).unwrap();
        assert_eq!(commit.file().to_bytes().unwrap(), expected);
    }
}

#[test]
fn restoring_a_size_does_not_hide_a_broken_index_on_the_first_change() {
    use litchi_opc::{OpcPackage, PackURI, SourceLimits};

    let mut sheet = Worksheet::new("Data");
    sheet.set_cell(0, 0, "seed");
    sheet.set_row_height(0, 24.0);
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    let bytes = book.build().unwrap().to_bytes().unwrap();
    let mut package = OpcPackage::from_bytes(&bytes, SourceLimits::default()).unwrap();
    assert!(package.remove_part(&PackURI::new("/xl/worksheets/binaryIndex1.bin").unwrap()));
    let mut broken = Vec::new();
    package.write_to(&mut broken).unwrap();
    let file = litchi_ops::open_bytes(broken.clone()).unwrap();
    let items = [24, 20, 24].map(|height| size("/Data/row[1]".into(), "height", height));
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), litchi_ops::Code::CorruptFile);
    let commit = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(matches!(commit.value(), [
        ItemResult::Applied(first), ItemResult::Failed(error), ItemResult::Applied(last)
    ] if !first.changed && !last.changed && error.item() == Some(1)));
    assert_eq!(commit.file().to_bytes().unwrap(), broken);
}
