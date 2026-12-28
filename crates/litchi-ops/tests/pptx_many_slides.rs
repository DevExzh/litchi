//! A source-backed presentation can outgrow one native slide edit.
#![cfg(feature = "pptx")]

use litchi_ops::{BatchItem, BatchMode, File, ItemResult, Props, open_bytes};

fn deck(count: usize) -> File {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let presentation = builder.presentation().unwrap();
    for _ in 0..count {
        presentation
            .add_slide()
            .unwrap()
            .add_text_box("before", 0, 0, 914_400, 914_400);
    }
    open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap()
}

fn set(slide: usize, text: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(format!("/slide[{slide}]/shape[1]").into());
    item.props = Some(Props::from_wire([("text", text)]));
    item
}

fn text(file: &File, slide: usize) -> String {
    file.get(&format!("/slide[{slide}]/shape[1]"))
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn later_items_see_the_staged_slides_and_undo_restores_the_whole_deck() {
    let source = deck(41);
    let before = source.to_bytes().unwrap();
    let mut items = (1..=40).map(|i| set(i, "after")).collect::<Vec<_>>();
    items.extend([set(1, "before"), set(2, "after")]);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = source.batch(&items, mode).unwrap();
        assert!(commit.value()[..41].iter().all(|r| matches!(
            r, ItemResult::Applied(item) if item.changed
        )));
        assert!(matches!(&commit.value()[41], ItemResult::Applied(item) if !item.changed));
        let file = commit.file();
        assert_eq!(text(file, 1), "before");
        assert_eq!(text(file, 41), "before");
        for i in 2..=40 {
            assert_eq!(text(file, i), "after");
        }
        let undo = commit.patch().inverse().apply(file).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), before);
        assert_eq!(
            commit.patch().apply(&undo).unwrap().to_bytes().unwrap(),
            file.to_bytes().unwrap()
        );
    }
    items.push(set(42, "missing"));
    assert_eq!(
        source.batch(&items, BatchMode::Atomic).unwrap_err().item(),
        Some(42)
    );
    assert_eq!(source.to_bytes().unwrap(), before);
    items.push(set(41, "last"));
    let commit = source.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(matches!(&commit.value()[42], ItemResult::Failed(e) if e.item() == Some(42)));
    assert_eq!(text(commit.file(), 40), "after");
    assert_eq!(text(commit.file(), 41), "last");
}

#[test]
fn a_single_selector_or_find_can_change_many_slides() {
    let source = deck(200);
    let selected = source
        .set("/slide > shape", Props::from_wire([("text", "selected")]))
        .unwrap();
    let replaced = source
        .set(
            "/",
            Props::from_wire([("find", "before"), ("replace", "found")]),
        )
        .unwrap();
    for i in [1, 32, 33, 100, 200] {
        assert_eq!(text(&selected, i), "selected");
        assert_eq!(text(&replaced, i), "found");
    }
}

#[test]
fn slide_insertions_and_dump_replay_keep_the_last_slide() {
    let source = deck(1);
    let mut slide = BatchItem::new("add");
    slide.parent = Some("/".into());
    slide.kind = Some("slide".into());
    slide.props = Some(Props::from_wire([("layout", "Blank")]));
    let mut items = vec![slide; 35];
    let mut shape = BatchItem::new("add");
    shape.parent = Some("/slide[36]".into());
    shape.kind = Some("shape".into());
    shape.props = Some(Props::from_wire([
        ("text", "last"),
        ("width", "3cm"),
        ("height", "1cm"),
    ]));
    items.push(shape);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = source.batch(&items, mode).unwrap();
        assert_eq!(text(commit.file(), 36), "last");
        let dump = commit.file().dump().unwrap();
        let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(text(replay.file(), 36), "last");
    }
}

#[test]
fn only_distinct_changed_slides_use_the_native_capacity() {
    let source = deck(40);
    let mut items = (1..=32).map(|i| set(i, "changed")).collect::<Vec<_>>();
    items.extend([set(40, "before"), set(32, "revised")]);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = source.batch(&items, mode).unwrap();
        assert!(matches!(commit.file(), File::Pptx(p) if p.is_source_backed()));
        assert_eq!(text(commit.file(), 32), "revised");
        assert_eq!(text(commit.file(), 40), "before");
        let next = commit.file().batch([set(33, "new")], mode).unwrap();
        assert_eq!(text(next.file(), 32), "revised");
        assert_eq!(text(next.file(), 33), "new");
    }
}

#[test]
fn linked_box_leaves_both_neighbouring_groups_joined() {
    let source = deck(1);
    let mut items = Vec::new();
    for i in 2..=12 {
        let mut add = BatchItem::new("add");
        add.parent = Some("/slide[1]".into());
        add.kind = Some("shape".into());
        let mut props = Props::from_wire([("width", "3cm"), ("height", "1cm")]);
        if i == 7 {
            props.push(litchi_ops::Key::wire("Link"), "https://example.org/");
        }
        add.props = Some(props);
        let mut text = set(1, "joined");
        text.path = Some(format!("/slide[1]/shape[{i}]").into());
        items.extend([add, text]);
    }
    let grouped = source.batch(&items, BatchMode::Atomic).unwrap();
    let ordinary = source.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(grouped.diagnostics().commits(), 4);
    assert_eq!(
        grouped.file().to_bytes().unwrap(),
        ordinary.file().to_bytes().unwrap()
    );
    assert!(
        grouped
            .file()
            .get("/slide[1]/shape[7]/hyperlink[1]")
            .is_ok()
    );
}

#[test]
fn a_late_native_history_failure_names_the_first_item_over_budget() {
    let source = deck(40);
    let items = (1..=40).map(|i| set(i, "changed")).collect::<Vec<_>>();
    let before = source.to_bytes().unwrap();
    let bytes = source
        .batch(&items, BatchMode::Atomic)
        .unwrap()
        .diagnostics()
        .snapshot_bytes();
    let run = |max| {
        let limits = litchi_ops::transaction::SemanticLimits::builder()
            .max_snapshot_bytes(max)
            .unwrap()
            .build()
            .unwrap();
        source.batch_with_options(
            &items,
            BatchMode::Atomic,
            litchi_ops::EditOptions::new().semantic_limits(limits),
        )
    };
    run(bytes).unwrap();
    let error = run(bytes - 1).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::LimitExceeded);
    assert_eq!(error.item(), Some(39));
    assert_eq!(source.to_bytes().unwrap(), before);
}

#[test]
fn reverting_every_slide_across_the_boundary_restores_the_original_zip() {
    let source = deck(40);
    let before = source.to_bytes().unwrap();
    let items = ["changed", "before"]
        .into_iter()
        .flat_map(|value| (1..=40).map(move |i| set(i, value)))
        .collect::<Vec<_>>();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = source.batch(&items, mode).unwrap();
        assert!(!commit.diagnostics().changed());
        assert_eq!(commit.file().to_bytes().unwrap(), before);
    }
}

#[test]
fn an_append_after_the_slide_boundary_resumes_the_entire_suffix() {
    let file = deck(80);
    let items = (1..=80).map(|i| {
        let mut item = BatchItem::new("add");
        item.kind = Some("shape".into());
        item.parent = Some(format!("/slide[{i}]").into());
        item.props = Some(Props::from_wire([
            ("width", "2cm"),
            ("height", "1cm"),
            ("text", "added"),
        ]));
        item
    });
    let done = file.batch(items, BatchMode::BestEffort).unwrap();
    assert_eq!(done.diagnostics().commits(), 3);
    assert_eq!(done.diagnostics().operations(), 80);
    assert!(done.file().get("/slide[80]/shape[2]").is_ok());
}
