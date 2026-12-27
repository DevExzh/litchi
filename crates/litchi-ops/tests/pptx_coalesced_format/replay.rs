use super::{BatchItem, BatchMode, File, ItemResult, Props, changes, fixture, item, open};
use litchi_ops::Key;

fn boxes(count: usize) -> Vec<BatchItem<'static>> {
    let mut items = Vec::new();
    for i in 1..=count {
        let mut add = BatchItem::new("add");
        add.parent = Some("/slide[1]".into());
        add.kind = Some("shape".into());
        add.props = Some(
            Props::new()
                .with(Key::wire("name"), format!("Box {i}"))
                .with(Key::wire("width"), "24pt")
                .with(Key::wire("height"), "42pt")
                .with(Key::wire("bold"), true)
                .with(Key::wire("color"), "003322"),
        );
        items.push(add);
        items.push(item(
            format!("/slide[1]/shape[{}]", i + 1),
            Props::new().with(Key::wire("text"), format!("& <{i}>\nsecond\u{b}line")),
        ));
    }
    items
}

fn check(file: &File, items: &[BatchItem<'_>]) -> usize {
    let before = file.to_bytes().unwrap();
    let batch = file.batch(items, BatchMode::Atomic).unwrap();
    let sequential = file.batch(items, BatchMode::BestEffort).unwrap();
    let after = batch.file().to_bytes().unwrap();
    assert_eq!(after, sequential.file().to_bytes().unwrap());
    assert_eq!(batch.diagnostics().operations(), items.len());
    assert_eq!(changes(batch.value()), changes(sequential.value()));
    for (one, other) in batch.value().iter().zip(sequential.value()) {
        let (ItemResult::Applied(one), ItemResult::Applied(other)) = (one, other) else {
            panic!("expected two successful edits")
        };
        assert_eq!(one.path, other.path);
    }
    let restored = batch.patch().inverse().apply(&open(&after, false)).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), before);
    assert_eq!(
        batch.patch().apply(&restored).unwrap().to_bytes().unwrap(),
        after
    );
    batch.diagnostics().commits()
}

#[test]
fn replay_preserves_paragraphs_and_charges_one_patch() {
    let bytes = fixture(1);
    for eager in [false, true] {
        let file = open(&bytes, eager);
        assert_eq!(check(&file, &boxes(4)), 1);
        let batch = file.batch(boxes(500), BatchMode::Atomic).unwrap();
        assert_eq!(batch.diagnostics().commits(), 1);
        assert!(batch.diagnostics().snapshot_bytes() < 4 * 1024 * 1024);
        assert!(changes(batch.value()).into_iter().all(|v| v));
    }
}

#[test]
fn replay_retries_in_wire_order_and_keeps_an_unpaired_add() {
    let bytes = fixture(1);
    let file = open(&bytes, false);
    let mut items = boxes(4);
    items[3].path = items[1].path.clone();
    items[3].props = items[1].props.clone();
    items.pop();
    items.push(items[0].clone());
    check(&file, &items);
    items[3].path = Some("/slide[1]/shape[4]".into());
    items[4].props = None;
    let err = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(err.item(), Some(3));
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn appended_runs_preserve_order_style_and_undo() {
    let bytes = fixture(1);
    let mut items: Vec<_> = (0..8)
        .map(|i| {
            let mut add = BatchItem::new("add");
            add.parent = Some("/slide[1]/shape[1]/paragraph[1]".into());
            add.kind = Some("run".into());
            add.props = Some(
                Props::new()
                    .with(Key::wire("text"), format!(" <{i}> "))
                    .with(Key::wire("bold"), i % 2 == 0),
            );
            add
        })
        .collect();
    for eager in [false, true] {
        assert_eq!(check(&open(&bytes, eager), &items), 1);
    }
    items[5].props = Some(Props::new().with(Key::wire("text"), "not\na run"));
    let file = open(&bytes, false);
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(5));
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn table_ordinals_and_shape_positions_are_independent() {
    let bytes = fixture(1);
    let mut table = BatchItem::new("add");
    table.parent = Some("/slide[1]".into());
    table.kind = Some("table".into());
    table.props = Some(Props::new().with(Key::wire("data"), "1,2;3"));
    let mut items = vec![table; 4];
    items[1].props = Some(Props::new().with(Key::wire("name"), "Sales & <\"costs\">"));
    for eager in [false, true] {
        let file = open(&bytes, eager);
        assert_eq!(check(&file, &items), 1);
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(check(batch.file(), &boxes(3)), 1);
    }
}

#[test]
fn paired_text_targets_are_local_to_each_slide() {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let deck = builder.presentation().unwrap();
    let mut items = boxes(3);
    for _ in 0..2 {
        deck.add_slide()
            .unwrap()
            .add_text_box("Existing", 0, 0, 914400, 914400);
    }
    for mut item in boxes(2) {
        if let Some(path) = &mut item.path {
            *path = path.replace("slide[1]", "slide[2]").into();
            item.props = Some(Props::new().with(Key::wire("text"), "second slide"));
        } else {
            item.parent = Some("/slide[2]".into());
        }
        items.push(item);
    }
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    assert_eq!(check(&open(&bytes, false), &items), 1);
}
