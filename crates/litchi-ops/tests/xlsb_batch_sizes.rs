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
        {"command":"set","path":"/Data/C5","props":{"font.bold":true}},
        {"command":"set","path":"/Data/B5","props":{"font.size":-1}},
        {"command":"set","path":"/Data/B2","props":{"border.all":"thin"}},
        {"command":"set","path":"/Data/C4","props":{"numberformat":"0.000"}},
        {"command":"set","path":"/Data/C5","props":{"font.bold":false}},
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
        size("/sheet[1]/B2".into(), "value", 321),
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
        assert_eq!(commit.value().len(), items.len());
        assert!(matches!(&commit.value()[3], ItemResult::Applied(item) if item.changed));
        assert!(matches!(&commit.value()[4], ItemResult::Applied(item) if !item.changed));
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

#[test]
fn late_and_distributed_refusals_leave_one_valid_prefix_on_a_large_sheet() {
    use litchi_core::FileFormat;
    use litchi_opc::{OpcPackage, PackURI, SourceLimits};
    use litchi_ops::{Code, create};

    // Inline strings put the bytes in the worksheet rather than in the SST.
    let file = create(FileFormat::Xlsb)
        .unwrap()
        .set(
            "/Sheet1/A1:A86",
            Props::from_wire([("value", "a".repeat(31_000))]),
        )
        .unwrap();
    let bytes = file.to_bytes().unwrap();
    let opc = OpcPackage::from_bytes(&bytes, SourceLimits::default()).unwrap();
    let part = opc
        .get_part(&PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap();
    assert!(part.blob().len() >= 5 * 1024 * 1024);
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let mut items = (1..=3333)
        .flat_map(|i| {
            [
                size(format!("/Sheet1/row[{i}]"), "height", 23),
                size(format!("/Sheet1/col[{i}]"), "width", 16),
                size(format!("/Sheet1/B{i}"), "value", i),
            ]
        })
        .collect::<Vec<_>>();
    let invalid = || size("/Sheet1/row[5]".into(), "height", 9999);
    items.push(invalid());
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(9999));
    assert_eq!(error.code(), Code::InvalidValue);
    for stride in [10_000, 100] {
        for i in (stride - 1..items.len()).step_by(stride) {
            items[i] = invalid();
        }
        let commit = file.batch(&items, BatchMode::BestEffort).unwrap();
        assert_eq!(commit.diagnostics().operations(), 10_000 - 10_000 / stride);
        assert_eq!(commit.diagnostics().commits(), 2);
        assert_eq!(commit.value().len(), 10_000);
        for (i, result) in commit.value().iter().enumerate() {
            if (i + 1) % stride == 0 {
                assert!(
                    matches!(result,ItemResult::Failed(e) if e.code()==Code::InvalidValue && e.item()==Some(i))
                );
            } else {
                assert!(matches!(result,ItemResult::Applied(a) if a.changed));
            }
        }
        let undo = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn invalid_values_and_repeated_addresses_keep_their_wire_positions() {
    let file = litchi_ops::create(litchi_core::FileFormat::Xlsb).unwrap();
    let mut bad = size("/Sheet1/B1".into(), "value", 1);
    bad.props = Some(Props::from_wire([("value", "a".repeat(40_000))]));
    let items = [
        size("/Sheet1/row[1]".into(), "height", 21),
        size("/Sheet1/A1".into(), "value", 1),
        bad,
        size("/Sheet1/a1".into(), "value", 2),
        size("/Sheet1/A1".into(), "value", 1),
        size("/Sheet1/A1".into(), "value", 1),
        size("/Sheet1/row[2]".into(), "height", 25),
    ];
    let commit = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(commit.diagnostics().operations(), 6);
    let mut single = file;
    for (i, (item, result)) in items.iter().zip(commit.value()).enumerate() {
        match (single.apply(item), result) {
            (Ok(step), ItemResult::Applied(applied)) => {
                assert_eq!(step.value().changed, applied.changed);
                single = step.into_file();
            },
            (Err(e), ItemResult::Failed(failed)) => {
                assert_eq!(i, 2);
                assert_eq!(failed.item(), Some(i));
                assert_eq!(failed.code(), e.code());
            },
            _ => panic!("unexpected outcome at {i}"),
        }
    }
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        single.to_bytes().unwrap()
    );
}

#[test]
fn formulas_and_formats_share_history_in_separate_runs() {
    let mut sheet = Worksheet::new("Data");
    for i in 0..10_000 {
        sheet.set_cell(i, 0, f64::from(i));
    }
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    let bytes = book.build().unwrap().to_bytes().unwrap();
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let items = [
        Props::from_wire([("formula", "1+1")]),
        Props::from_wire([("font.bold", true)]),
    ]
    .into_iter()
    .flat_map(|props| {
        (1..=5000).map(move |n| {
            let mut item = BatchItem::new("set");
            item.path = Some(format!("/Data/A{n}").into());
            item.props = Some(props.clone());
            item
        })
    })
    .collect::<Vec<_>>();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&items, mode).unwrap();
        assert_eq!(commit.diagnostics().operations(), items.len());
        assert_eq!(commit.diagnostics().commits(), 2);
        assert!(
            commit
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(a) if a.changed))
        );
        let undo = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), bytes);
        assert_eq!(
            commit.patch().apply(&undo).unwrap().to_bytes().unwrap(),
            commit.file().to_bytes().unwrap()
        );
    }
}
