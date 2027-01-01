//! PPTX formatting batches coalesce into one native commit:
//! run, paragraph and shape-body formatting of direct paths share the
//! shape-text run, report per-item changes, and keep sequential semantics.
#![cfg(feature = "pptx")]

#[path = "pptx_coalesced_format/failures.rs"]
mod failures;
#[path = "pptx_coalesced_format/replay.rs"]
mod replay;

use litchi_ops::{BatchItem, BatchMode, File, ItemResult, OpenOptions, Props, SourceMode};

fn fixture(shapes: usize) -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let slide = builder.presentation().unwrap().add_slide().unwrap();
    for index in 0..shapes {
        slide.add_text_box(
            &format!("text-{index}"),
            i64::try_from(index).unwrap() * 100,
            0,
            914_400,
            914_400,
        );
    }
    builder.build().unwrap().to_bytes().unwrap()
}

fn open(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}

fn item(path: String, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    item
}

fn run(index: usize) -> String {
    format!("/slide[1]/shape[{index}]/paragraph[1]/run[1]")
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn changes(results: &[ItemResult]) -> Vec<bool> {
    results
        .iter()
        .map(|result| match result {
            ItemResult::Applied(applied) => applied.changed,
            other => panic!("unexpected result {other:?}"),
        })
        .collect()
}

/// The same items applied one `set` at a time.
fn sequential(file: &File, items: &[(String, Props<'static>)]) -> Vec<u8> {
    let mut current = file.clone();
    for (path, props) in items {
        current = current.set(path.as_str(), props.clone()).unwrap();
    }
    current.to_bytes().unwrap()
}

#[test]
fn a_thousand_run_formats_are_one_commit() {
    let bytes = fixture(1_000);
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let items: Vec<_> = (1..=1_000)
            .map(|index| {
                item(
                    run(index),
                    Props::new()
                        .with(litchi_ops::Key::wire("bold"), true)
                        .with(litchi_ops::Key::wire("size"), "20pt")
                        .with(litchi_ops::Key::wire("color"), "1F4E79"),
                )
            })
            .collect();
        let commit = file.batch(items.clone(), BatchMode::Atomic).unwrap();
        assert_eq!(commit.diagnostics().commits(), 1, "{eager}");
        assert_eq!(commit.diagnostics().operations(), 1_000);
        assert!(changes(commit.value()).iter().all(|changed| *changed));
        assert_eq!(
            prop(commit.file(), &run(1), "bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            prop(commit.file(), &run(1_000), "size").as_deref(),
            Some("20pt")
        );
        // Replaying the batch on its result changes nothing, item by item.
        let again = commit.file().batch(items, BatchMode::Atomic).unwrap();
        assert!(changes(again.value()).iter().all(|changed| !*changed));
        assert!(!again.diagnostics().changed());
    }
}

#[test]
fn mixed_text_and_formatting_keep_sequential_semantics() {
    let bytes = fixture(3);
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let plan: Vec<(String, Props<'static>)> = vec![
            (
                "/slide[1]/shape[1]".into(),
                Props::new().with(litchi_ops::Key::wire("text"), "one"),
            ),
            (
                run(2),
                Props::new()
                    .with(litchi_ops::Key::wire("italic"), true)
                    .with(litchi_ops::Key::wire("text"), "two"),
            ),
            (
                "/slide[1]/shape[3]/paragraph[1]".into(),
                Props::new()
                    .with(litchi_ops::Key::wire("align"), "center")
                    .with(litchi_ops::Key::wire("bold"), true),
            ),
            // The same run again: closes the run and sees the italic.
            (
                run(2),
                Props::new().with(litchi_ops::Key::wire("italic"), true),
            ),
            // The shape's text after its run's formatting.
            (
                "/slide[1]/shape[2]".into(),
                Props::new().with(litchi_ops::Key::wire("text"), "2"),
            ),
            (
                "/slide[1]/shape[1]".into(),
                Props::new().with(litchi_ops::Key::wire("underline"), "single"),
            ),
        ];
        let commit = file
            .batch(
                plan.iter()
                    .map(|(path, props)| item(path.clone(), props.clone()))
                    .collect::<Vec<_>>(),
                BatchMode::Atomic,
            )
            .unwrap();
        assert_eq!(
            changes(commit.value()),
            [true, true, true, false, true, true],
            "{eager}"
        );
        assert!(commit.diagnostics().commits() < plan.len());
        assert_eq!(commit.file().to_bytes().unwrap(), sequential(&file, &plan));
        assert_eq!(
            prop(commit.file(), &run(1), "underline").as_deref(),
            Some("single")
        );
    }
}

#[test]
fn a_failing_format_keeps_its_wire_index_and_rolls_back() {
    let bytes = fixture(3);
    let file = open(&bytes, false);
    let before = file.to_bytes().unwrap();
    let items = vec![
        item(
            run(1),
            Props::new().with(litchi_ops::Key::wire("bold"), true),
        ),
        item(
            run(2),
            Props::new().with(litchi_ops::Key::wire("bold"), true),
        ),
        // Past the shape's runs: the ordinary writer reports it.
        item(
            "/slide[1]/shape[3]/paragraph[1]/run[9]".into(),
            Props::new().with(litchi_ops::Key::wire("bold"), true),
        ),
    ];
    let error = file.batch(items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(2), "{error}");
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn fills_share_a_slide_and_report_native_changes_across_chunks() {
    let bytes = fixture(300);
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let items: Vec<_> = (1..=300)
            .map(|i| {
                item(
                    format!("/slide[1]/shape[{i}]"),
                    Props::new().with(litchi_ops::Key::wire("fill"), "#112233"),
                )
            })
            .collect();
        let file = file
            .batch(&items[1..2], BatchMode::Atomic)
            .unwrap()
            .file()
            .clone();
        let before = file.to_bytes().unwrap();
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(batch.diagnostics().commits(), 1);
        assert_eq!(
            changes(batch.value()),
            (1..=300).map(|i| i != 2).collect::<Vec<_>>()
        );
        let undone = batch.patch().inverse().apply(batch.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), before);
        let same = batch.file().batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(
            same.file().to_bytes().unwrap(),
            batch.file().to_bytes().unwrap()
        );
        assert!(!same.diagnostics().changed());
    }
}

#[test]
fn structural_runs_keep_paths_sequential_bytes_and_exact_undo() {
    let bytes = fixture(3);
    let adds: Vec<_> = (0..5)
        .map(|i| {
            let mut add = BatchItem::new("add");
            add.parent = Some("/slide[1]".into());
            add.kind = Some("shape".into());
            let mut props = Props::new()
                .with(litchi_ops::Key::wire("width"), "24pt")
                .with(litchi_ops::Key::wire("height"), "42pt")
                .with(litchi_ops::Key::wire("text"), "Hello & world");
            if i % 2 == 0 {
                props = props.with(litchi_ops::Key::wire("fill"), "#ABCDEF");
            }
            add.props = Some(props);
            add
        })
        .collect();
    let remove = |i| {
        let mut item = BatchItem::new("remove");
        item.path = Some(format!("/slide[1]/shape[{i}]").into());
        item
    };
    let removes = vec![remove(2), remove(1), remove(1)];
    let mut named = adds.clone();
    for add in &mut named {
        add.props
            .as_mut()
            .unwrap()
            .push(litchi_ops::Key::wire("name"), "A & B");
    }
    for eager in [false, true] {
        let file = open(&bytes, eager);
        for items in [&adds, &named, &removes] {
            let batch = file.batch(items, BatchMode::Atomic).unwrap();
            let sequential = file.batch(items, BatchMode::BestEffort).unwrap();
            assert_eq!(batch.diagnostics().commits(), 1, "eager {eager}");
            assert_eq!(batch.diagnostics().operations(), items.len());
            assert_eq!(
                batch.file().to_bytes().unwrap(),
                sequential.file().to_bytes().unwrap()
            );
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
            for (a, b) in batch.value().iter().zip(sequential.value()) {
                let (ItemResult::Applied(a), ItemResult::Applied(b)) = (a, b) else {
                    panic!("expected success")
                };
                assert_eq!(a.path, b.path);
                assert!(a.changed && b.changed);
            }
        }
        let err = file
            .batch([remove(2), remove(3)], BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(err.item(), Some(1));
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn shape_runs_cross_the_native_source_slide_limit() {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let deck = builder.presentation().unwrap();
    let count = litchi_pptx::MAX_SOURCE_BACKED_SLIDE_BATCH + 1;
    for _ in 0..count {
        deck.add_slide()
            .unwrap()
            .add_text_box("A", 0, 0, 914400, 914400);
    }
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let file = open(&bytes, false);
    let fills = (1..=count).map(|n| {
        item(
            format!("/slide[{n}]/shape[1]"),
            Props::new().with(litchi_ops::Key::wire("fill"), "#ABCDEF"),
        )
    });
    let all = file.batch(fills.clone(), BatchMode::Atomic).unwrap();
    assert_eq!(changes(all.value()), vec![true; count]);
    assert!(all.diagnostics().commits() <= 2);
    let undone = all.patch().inverse().apply(all.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), bytes);
    let filled = file
        .batch(fills.take(count - 1), BatchMode::Atomic)
        .unwrap();
    assert!(changes(filled.value()).into_iter().all(|v| v));
    assert!(filled.diagnostics().commits() <= 2);
    let removals = (1..count).map(|n| {
        let mut cmd = BatchItem::new("remove");
        cmd.path = Some(format!("/slide[{n}]/shape[1]").into());
        cmd
    });
    let removed = filled.file().batch(removals, BatchMode::Atomic).unwrap();
    assert!(removed.diagnostics().commits() <= 2);
    assert!(removed.file().get("/slide[1]/shape[1]").is_err());
}

#[test]
fn paragraph_run_and_shape_list_edits_share_one_commit_and_exact_undo() {
    let bytes = fixture(4);
    let key = litchi_ops::Key::wire;
    let plan = vec![
        (
            "/slide[1]/shape[1]/paragraph[1]".to_owned(),
            Props::new()
                .with(key("level"), "2")
                .with(key("marginLeft"), "24pt")
                .with(key("indent"), "-12pt")
                .with(key("tabs"), "720,1in:ctr")
                .with(key("lineSpacing"), "125%")
                .with(key("lang"), "fr-CA"),
        ),
        (run(2), Props::new().with(key("lang"), "fr-FR")),
        (
            "/slide[1]/shape[3]".to_owned(),
            Props::new().with(key("list"), "numbered"),
        ),
        (
            "/slide[1]/shape[4]/paragraph[1]".to_owned(),
            Props::new().with(key("level"), "2"),
        ),
    ];
    let items: Vec<_> = plan
        .iter()
        .map(|(path, props)| item(path.clone(), props.clone()))
        .collect();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(batch.diagnostics().commits(), 1);
        assert_eq!(changes(batch.value()), vec![true; 4]);
        assert_eq!(batch.file().to_bytes().unwrap(), sequential(&file, &plan));
        let same = batch.file().batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(changes(same.value()), vec![false; 4]);
        assert_eq!(
            same.file().to_bytes().unwrap(),
            batch.file().to_bytes().unwrap()
        );
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn format_reports_match_the_native_splice_on_empty_text() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/connectorConnection.pptx");
    for eager in [false, true] {
        let source = open(bytes, eager);
        for property in ["size", "bold", "italic"] {
            let value = if property == "size" { "12pt" } else { "true" };
            let commands = ["/slide[1]/shape[1]", "/slide[1]/shape[2]/paragraph[1]"]
                .map(|path| item(path.to_owned(), Props::from_wire([(property, value)])));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = source.batch(&commands, mode).unwrap();
                // A shape-wide edit sets the empty paragraph mark. The
                // run-only paragraph edit still has no runs to format.
                assert!(batch.diagnostics().changed());
                assert_eq!(changes(batch.value()), [true, false]);
                assert_eq!(
                    prop(batch.file(), "/slide[1]/shape[1]", property).as_deref(),
                    Some(value),
                );
                let replay = batch.file().batch(&commands, mode).unwrap();
                assert_eq!(changes(replay.value()), [false, false]);
                assert!(replay.file().to_bytes().unwrap() == batch.file().to_bytes().unwrap());
                let restored = batch.patch().inverse().apply(batch.file()).unwrap();
                assert!(restored.to_bytes().unwrap() == bytes);
            }
        }
    }
}
