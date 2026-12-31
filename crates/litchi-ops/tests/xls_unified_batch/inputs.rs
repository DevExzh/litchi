use super::*;

fn input(path: &str, number: f64) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(Props::from_wire([("value", number)]));
    item
}

#[test]
fn best_effort_groups_distinct_inputs_but_preserves_each_outcome() {
    let bytes = many_cells(1000);
    for eager in [false, true] {
        let file = open_owner(&bytes, eager);
        let items = (1..=1000).map(|i| input(&format!("/Data/A{i}"), f64::from(i + i % 2)));
        let batch = file.batch(items, BatchMode::BestEffort).unwrap();
        assert_eq!(batch.diagnostics().commits(), 1000_usize.div_ceil(64));
        assert_eq!(batch.diagnostics().operations(), 1000);
        assert_eq!(batch.value().len(), 1000);
        for (i, item) in batch.value().iter().enumerate() {
            assert!(matches!(item, ItemResult::Applied(step) if step.changed == (i % 2 == 0)));
        }
        let saved = batch.file().to_bytes().unwrap();
        let reopened = litchi_ops::open_bytes(saved.clone()).unwrap();
        let original = batch.patch().inverse().apply(&reopened).unwrap();
        assert_eq!(original.to_bytes().unwrap(), bytes);
        assert_eq!(
            batch.patch().apply(&original).unwrap().to_bytes().unwrap(),
            saved
        );
    }
}

#[test]
fn best_effort_observes_the_last_value_across_repeats_errors_and_reads() {
    let file = open_owner(&fixture(), false);
    let mut get = BatchItem::new("get");
    get.path = Some(B1.into());
    let items = [
        input(B1, 12.),
        input(B2, 4.),
        input("/Data/B1", 2.5),
        input(B2, 10.),
        get,
        input("/absent/A1", 20.),
        input(B1, 2.5),
        input(B2, 4.),
        input(B1, 12.),
    ];
    let batch = file.batch(&items, BatchMode::BestEffort).unwrap();
    let mut single = (*file).clone();
    for (i, item) in items.iter().enumerate() {
        let result = single.batch([item], BatchMode::BestEffort).unwrap();
        match (&batch.value()[i], &result.value()[0]) {
            (ItemResult::Read(a), ItemResult::Read(b)) => assert_eq!(a.json(), b.json()),
            (ItemResult::Applied(a), ItemResult::Applied(b)) => assert_eq!(a.changed, b.changed),
            (ItemResult::Failed(a), ItemResult::Failed(b)) => {
                assert_eq!(a.item(), Some(5));
                assert_eq!(a.code(), b.code());
                assert_eq!(a.message(), b.message());
            },
            mismatch => panic!("different outcomes at {i} {mismatch:?}"),
        }
        single = result.into_file();
    }
    assert_eq!(batch.file().to_bytes().unwrap(), single.to_bytes().unwrap());
    assert_eq!(cell_text(batch.file(), B1).as_deref(), Some("12"));
    assert_eq!(cell_text(batch.file(), B2).as_deref(), Some("4"));
}

#[test]
fn excel_inputs_clear_the_same_results_across_a_refused_array_member() {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xls");
    let file = open_owner(bytes, true);
    let items = ["A4", "A6", "C5", "B6", "B4", "B4", "A5"]
        .map(|cell| input(&format!("/Sheet1/{cell}"), 42.));
    let grouped = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(grouped.diagnostics().commits(), 3);
    assert!(matches!(&grouped.value()[2], ItemResult::Failed(error) if error.item() == Some(2)));
    assert!(matches!(&grouped.value()[5], ItemResult::Applied(step) if !step.changed));
    let mut single = (*file).clone();
    for item in &items {
        single = single
            .batch([item], BatchMode::BestEffort)
            .unwrap()
            .into_file();
    }
    assert_eq!(
        grouped.file().to_bytes().unwrap(),
        single.to_bytes().unwrap()
    );
    assert_eq!(
        grouped
            .patch()
            .inverse()
            .apply(grouped.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes.as_slice()
    );
}

#[test]
fn earlier_input_history_leaves_room_for_a_following_set() {
    let file = open_owner(&many_cells(120), true);
    let items = (0..18)
        .map(|i| input(&format!("/Data/A{}", i % 16 + 1), f64::from(500 + i)))
        .collect::<Vec<_>>();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(64 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let batch = file
        .batch_with_options(
            &items,
            BatchMode::BestEffort,
            litchi_ops::EditOptions::new().semantic_limits(limits),
        )
        .unwrap();
    assert_eq!(batch.diagnostics().commits(), 2);
    assert_eq!(cell_text(batch.file(), A2).as_deref(), Some("517"));
    let undo = batch.patch().inverse().apply(batch.file()).unwrap();
    assert_eq!(undo.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn oversized_input_patch_retries_once_as_individual_commands() {
    let file = open_owner(&many_cells(120), true);
    let items = (0..64)
        .map(|i| input(&format!("/Data/A{}", i + 1), f64::from(500 + i)))
        .collect::<Vec<_>>();
    let ordinary = file.batch(&items, BatchMode::BestEffort).unwrap();
    let budget = 80 * 1024;
    assert!(ordinary.diagnostics().snapshot_bytes() > budget);
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(budget)
        .unwrap()
        .build()
        .unwrap();
    let retry = file
        .batch_with_options(
            &items,
            BatchMode::BestEffort,
            litchi_ops::EditOptions::new().semantic_limits(limits),
        )
        .unwrap();
    assert_eq!(retry.diagnostics().commits(), items.len());
    assert_eq!(retry.diagnostics().operations(), items.len());
    assert_eq!(
        retry.file().to_bytes().unwrap(),
        ordinary.file().to_bytes().unwrap()
    );
}

#[test]
fn input_groups_retain_only_the_original_and_latest_workbook() {
    let bytes = many_cells(256);
    for eager in [false, true] {
        let file = open_owner(&bytes, eager);
        for count in [128, 192, 200, 256] {
            let items = (1..=count).map(|i| input(&format!("/Data/A{i}"), f64::from(i) + 0.5));
            let batch = file.batch(items, BatchMode::BestEffort).unwrap();
            let saved = batch.file().to_bytes().unwrap();
            assert_eq!(
                batch.diagnostics().snapshot_bytes(),
                bytes.len() + saved.len()
            );
            let reopened = litchi_ops::open_bytes(saved.clone()).unwrap();
            let undo = batch.patch().inverse().apply(&reopened).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), bytes);
            assert_eq!(
                batch.patch().apply(&undo).unwrap().to_bytes().unwrap(),
                saved
            );
        }
    }
}

#[test]
fn later_inputs_and_single_commands_can_cancel_a_whole_group() {
    let bytes = many_cells(2);
    let file = open_owner(&bytes, false);
    let first = [input(A1, 6.), input(A2, 7.)];
    let restore = [input(A1, 1.), input(A2, 2.)];
    for separate in [false, true] {
        let mut items = first.to_vec();
        items.push(restore[0].clone());
        if separate {
            let mut read = BatchItem::new("get");
            read.path = Some(A1.into());
            items.push(read);
        }
        items.push(restore[1].clone());
        let batch = file.batch(&items, BatchMode::BestEffort).unwrap();
        assert!(!batch.diagnostics().changed());
        assert!(batch.patch().is_noop());
        assert_eq!(batch.file().to_bytes().unwrap(), bytes);
    }
}
