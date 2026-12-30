//! XLSX batch replay and single-command equivalence.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{BatchItem, BatchMode, EditOptions, File, ItemResult, Key, Props, create, props};

fn set(path: String, props: impl litchi_ops::IntoProps<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_props(props).unwrap());
    item
}

fn compare(source: &File, commands: &[BatchItem<'_>], options: &Options) {
    let mut current = source.clone();
    let batch = source.batch_with(commands, options).unwrap();
    assert_eq!(batch.value().len(), commands.len());
    for (index, (item, actual)) in commands.iter().zip(batch.value()).enumerate() {
        match (current.apply_with(item, options), actual) {
            (Ok(one), ItemResult::Applied(result)) => {
                assert_eq!(result.changed, one.value().changed, "item {index}");
                assert_eq!(result.path, one.value().path, "item {index}");
                assert_eq!(result.warnings.len(), one.value().warnings.len());
                current = one.into_file();
            },
            (Err(error), ItemResult::Failed(failure)) => {
                assert_eq!(failure.item(), Some(index));
                assert_eq!(failure.code(), error.code());
                assert_eq!(failure.message(), error.message());
            },
            _ => panic!("different result for item {index}"),
        }
    }
    let bytes = current.to_bytes().unwrap();
    assert_eq!(batch.file().to_bytes().unwrap(), bytes);
    let undo = batch.patch().inverse().apply(batch.file()).unwrap();
    assert_eq!(undo.to_bytes().unwrap(), source.to_bytes().unwrap());
    assert_eq!(
        batch.patch().apply(&undo).unwrap().to_bytes().unwrap(),
        bytes
    );
}

#[test]
fn protected_column_warns_for_width_and_autofit() {
    let book = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A1", props! {Key::wire("value") => "heading"})
        .unwrap()
        .set("/Sheet1", props! {Key::wire("protect") => true})
        .unwrap();
    let request = set(
        "/Sheet1/col[A]".into(),
        props! {Key::wire("autoFit") => true},
    );
    let options = Options::new().unsupported(Unsupported::Warn);
    let commit = book.apply_with(&request, &options).unwrap();
    let warnings = &commit.value().warnings;
    assert_eq!(warnings.len(), 1);
    assert_eq!(warnings[0].property_wire(), Some("autoFit"));
    let width = set("/Sheet1/col[A]".into(), props! {Key::wire("width")=>20.0});
    let result = book.apply_with(&width, &options).unwrap();
    assert!(!result.value().changed);
    assert_eq!(result.value().warnings[0].property_wire(), Some("width"));
    assert!(!commit.value().changed);
}

#[test]
fn mixed_rows_and_values_share_one_worksheet_history() {
    let file = create(FileFormat::Xlsx).unwrap();
    let commands: Vec<_> = (1..=128)
        .flat_map(|row| {
            [
                set(
                    format!("/Sheet1/row[{row}]"),
                    props! {Key::wire("height") => 20 + row % 5},
                ),
                set(
                    format!("/Sheet1/A{row}"),
                    props! {Key::wire("value") => row},
                ),
            ]
        })
        .collect();
    compare(&file, &commands[..12], &Options::new());
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(512 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new().edit_options(EditOptions::new().semantic_limits(limits));
    let book = file.batch_with(&commands, &options).unwrap().into_file();
    let dump = book.dump().unwrap();
    let replay = file.batch_with(dump.items(), &options).unwrap();
    assert_eq!(replay.file().to_bytes().unwrap(), book.to_bytes().unwrap());
    compare(&book, &commands[..12], &options);
}

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==";

fn add(kind: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.kind = Some(kind.into());
    item.parent = Some("/Sheet1".into());
    if kind == "picture" {
        item.props = Some(Props::new().with(Key::wire("src"), PNG));
    }
    item
}

#[test]
fn drawing_indices_and_results_follow_the_single_command_order() {
    let file = create(FileFormat::Xlsx).unwrap();
    let mut seed = 1729u32;
    let mut next = || {
        seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
        seed >> 8
    };
    let mut counts = [0; 2];
    let mut items = Vec::new();
    for _ in 0..48 {
        let which = (next() % 2) as usize;
        let kind = ["picture", "shape"][which];
        let count = &mut counts[which];
        let op = next() % 5;
        if op == 0 || *count == 0 {
            *count += 1;
            items.push(add(kind));
        } else {
            let path = format!("/Sheet1/{kind}[{}]", 1 + next() % *count);
            if op == 1 {
                *count -= 1;
                let mut remove = BatchItem::new("remove");
                remove.path = Some(path.into());
                items.push(remove);
            } else {
                items.push(set(path, props! {Key::wire("alt") => "logo & caption"}));
            }
        }
    }
    compare(&file, &items, &Options::new());
    items.insert(
        6,
        set(
            "/Sheet1/picture[90]".into(),
            props! {Key::wire("alt") => "missing"},
        ),
    );
    items.insert(
        2,
        set(
            "/Sheet1/picture[1]".into(),
            props! {Key::wire("unknown") => "skip", Key::wire("alt") => "x"},
        ),
    );
    for policy in [Unsupported::Refuse, Unsupported::Warn] {
        compare(
            &file,
            &items,
            &Options::new()
                .mode(BatchMode::BestEffort)
                .unsupported(policy),
        );
    }
}

#[test]
fn picture_run_charges_only_the_drawing_endpoints() {
    let file = create(FileFormat::Xlsx).unwrap();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(1024 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new().edit_options(EditOptions::new().semantic_limits(limits));
    let pics = file
        .batch_with((0..64).map(|_| add("picture")), &options)
        .unwrap()
        .into_file();
    let sets = (1..=64).map(|i| {
        set(
            format!("/Sheet1/picture[{i}]"),
            props! {Key::wire("alt") => format!("new {i}")},
        )
    });
    let after = pics.batch_with(sets, &options).unwrap();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/Sheet1/picture[1]".into());
    let end = after
        .file()
        .batch_with(std::iter::repeat_n(remove, 64), &options)
        .unwrap();
    assert!(end.file().get("/Sheet1/picture[1]").is_err());
}

#[test]
fn a_late_staging_error_cannot_hide_an_earlier_commit_failure() {
    let source = create(FileFormat::Xlsx).unwrap();
    let first = add("picture");
    let bytes = source.apply(&first).unwrap().diagnostics().snapshot_bytes();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(bytes - 1)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new().edit_options(EditOptions::new().semantic_limits(limits));
    let expected = source.apply_with(&first, &options).unwrap_err();
    let invalid = set(
        "/Sheet1/picture[1]".into(),
        props! {Key::wire("opacity") => 2},
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let failed = source
            .batch_with([&first, &invalid], &options.mode(mode))
            .unwrap_err();
        assert_eq!(failed.item(), Some(0));
        assert_eq!(failed.code(), expected.code());
        assert_eq!(failed.message(), expected.message());
    }
}

/// The command loop without worksheet grouping: consecutive scalar cells
/// already share a native step. Its exact history budget must still suffice.
fn streaming(file: &File, items: &[BatchItem<'_>]) -> (usize, Vec<u8>) {
    let edit = file
        .edit(|tx| {
            for item in items {
                tx.apply(litchi_ops::batch::BatchOp::try_from(item)?)?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    (
        edit.diagnostics().snapshot_bytes(),
        edit.file().to_bytes().unwrap(),
    )
}

#[test]
fn heights_and_cell_features_replay_with_the_streaming_history_budget() {
    let file = create(FileFormat::Xlsx).unwrap();
    for key in ["font.bold", "link", "merge", "formula"] {
        let mut items = Vec::new();
        for r in 1..=24 {
            items.push(set(
                format!("/Sheet1/row[{r}]"),
                props! {Key::wire("height")=>12+r%7},
            ));
            for c in 'A'..='G' {
                items.push(set(
                    format!("/Sheet1/{c}{r}"),
                    props! {Key::wire("value")=>r},
                ));
            }
            let extra = match key {
                "font.bold" => Props::new().with(Key::wire(key), true),
                "link" => Props::new().with(Key::wire(key), format!("#Sheet1!A{r}")),
                "merge" => Props::new().with(Key::wire(key), format!("H{r}:I{r}")),
                _ => Props::new().with(Key::wire(key), format!("A{r}+1")),
            };
            let extra = if key == "formula" {
                extra
            } else {
                extra.with(Key::wire("value"), r)
            };
            items.push(set(format!("/Sheet1/H{r}"), extra));
        }
        let book = litchi_ops::open_bytes(streaming(&file, &items).1).unwrap();
        let dump = book.dump().unwrap();
        assert!(
            dump.items().iter().any(|i| i
                .props
                .as_ref()
                .is_some_and(|p| p.get(Key::wire(key)).is_some())
                || (key == "link" && i.kind.as_deref() == Some("hyperlink"))),
            "{key}"
        );
        for commands in [items.as_slice(), dump.items()] {
            let (budget, expected) = streaming(&file, commands);
            let limits = SemanticLimits::builder()
                .max_snapshot_bytes(budget)
                .unwrap()
                .build()
                .unwrap();
            let edited = file
                .batch_with_options(
                    commands,
                    BatchMode::Atomic,
                    EditOptions::new().semantic_limits(limits),
                )
                .unwrap_or_else(|e| panic!("{key}: {e:?}"));
            assert_eq!(edited.file().to_bytes().unwrap(), expected, "{key}");
        }
    }
}

#[test]
fn a_failed_drawing_item_keeps_the_two_adjacent_runs_intact() {
    let file = create(FileFormat::Xlsx).unwrap();
    let mut items = vec![add("picture"); 20];
    items.insert(
        3,
        set(
            "/Sheet1/picture[9]".into(),
            props! {Key::wire("alt")=>"missing"},
        ),
    );
    let failure = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(failure.item(), Some(3));
    let batch = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(batch.diagnostics().commits(), 2);
    compare(&file, &items, &Options::new().mode(BatchMode::BestEffort));
}

#[test]
fn an_invalid_height_does_not_pull_in_a_whole_cell_tail() {
    let file = create(FileFormat::Xlsx).unwrap();
    let first = set("/Sheet1/row[1]".into(), props! {Key::wire("height")=>-1});
    let mut consumed = 0;
    let cells = (1..=8000).map(|row| {
        consumed += 1;
        set(format!("/Sheet1/A{row}"), props! {Key::wire("value")=>row})
    });
    let failure = file
        .batch(std::iter::once(first).chain(cells), BatchMode::Atomic)
        .unwrap_err();
    assert_eq!(failure.item(), Some(0));
    assert!(consumed < 100, "read ahead {consumed} cells");
}

#[test]
fn protected_bands_do_not_rollback_unrelated_commands() {
    let book = create(FileFormat::Xlsx)
        .unwrap()
        .add("/", litchi_ops::NewNode::wire("sheet"))
        .unwrap()
        .file
        .set("/sheet[1]", props! {Key::wire("protect")=>true})
        .unwrap();
    for (step, key, val) in [("B:D", "WiDtH", "14"), ("2:4", "HeiGHt", "24pt")] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let items = [
                set("/sheet[2]/A1".into(), props! {Key::wire("value")=>1}),
                set(
                    format!("/sheet[1]/{step}"),
                    props! {Key::wire(key)=>val,Key::wire("HiDdEn")=>true},
                ),
                set("/sheet[2]/A2".into(), props! {Key::wire("value")=>2}),
            ];
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = book.batch_with(&items, &options).unwrap();
            let ItemResult::Applied(item) = &result.value()[1] else {
                panic!("band failed")
            };
            assert!(!item.changed);
            assert_eq!(
                item.warnings
                    .iter()
                    .map(|w| w.property_wire().unwrap())
                    .collect::<Vec<_>>(),
                [key, "HiDdEn"]
            );
            for ix in [0, 2] {
                assert!(matches!(&result.value()[ix],ItemResult::Applied(v) if v.changed));
            }
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(result.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                book.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn alternating_row_bands_share_a_history_step_with_or_without_values() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let opts = Options::new().edit_options(
        EditOptions::new().semantic_limits(
            SemanticLimits::builder()
                .max_snapshot_bytes(512 * 1024)
                .unwrap()
                .build()
                .unwrap(),
        ),
    );
    for with_cells in [false, true] {
        let mut items = Vec::new();
        for i in 0..96 {
            let n = 2 * i + 1;
            items.push(set(
                format!("/Sheet1/{n}:{}", n + 1),
                props! {Key::wire("height")=>18+i%2},
            ));
            if with_cells {
                items.push(set(format!("/Sheet1/A{n}"), props! {Key::wire("value")=>i}));
            }
        }
        compare(&blank, &items[..10], &opts);
        let source = blank.batch_with(&items, &opts).unwrap().into_file();
        let replay = blank
            .batch_with(source.dump().unwrap().items(), &opts)
            .unwrap();
        assert_eq!(
            source.to_bytes().unwrap(),
            replay.file().to_bytes().unwrap()
        );
    }
}

#[test]
fn formats_and_column_widths_share_history_on_large_sheets() {
    let bytes = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A1:A10000", props! { Key::wire("value") => 7 })
        .unwrap()
        .to_bytes()
        .unwrap();
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(16 * 1024 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let cells = (1..=5000)
        .rev()
        .map(|i| {
            set(
                format!("/Sheet1/A{i}"),
                props! {
                    Key::wire("font.bold") => true,
                    Key::wire("numberformat") => "0.000",
                    Key::wire("border.all") => "thin"
                },
            )
        })
        .collect::<Vec<_>>();
    let widths = (1..=5000)
        .map(|i| {
            set(
                format!("/Sheet1/col[{i}]"),
                props! {Key::wire("width") => 16},
            )
        })
        .collect::<Vec<_>>();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for commands in [&cells, &widths] {
            let result = file
                .batch_with_options(commands, mode, EditOptions::new().semantic_limits(limits))
                .unwrap();
            assert_eq!(result.diagnostics().operations(), commands.len());
            assert_eq!(result.diagnostics().commits(), 1);
            assert!(
                result
                    .value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(a) if a.changed))
            );
            let restored = result.patch().inverse().apply(result.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), bytes);
            assert_eq!(
                result.patch().apply(&restored).unwrap().to_bytes().unwrap(),
                result.file().to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn format_runs_keep_style_order_noops_and_failure_positions() {
    let cell = |at, props| set(format!("/sheet[1]/{at}"), props);
    let commands = [
        cell("C3", Props::from_wire([("font.bold", true)])),
        cell("A1", Props::from_wire([("font.italic", true)])),
        cell("C2", Props::from_wire([("border.all", "thin")])),
        cell("C1", Props::from_wire([("numberformat", "0.000")])),
        cell("C3", Props::from_wire([("font.bold", true)])),
        cell("A1", Props::from_wire([("font.italic", false)])),
        cell("C3", Props::from_wire([("font.bold", false)])),
        cell("col[A]", Props::from_wire([("width", 16)])),
        cell("col[C]", Props::from_wire([("width", 14)])),
        cell("row[1]", Props::from_wire([("height", 24)])),
        cell("col[A]", Props::from_wire([("width", 16)])),
        cell("col[B]", Props::from_wire([("width", 16)])),
        cell("col[E]", Props::from_wire([("width", 18)])),
        cell("col[D]", Props::from_wire([("width", 18)])),
    ];
    for book in [
        create(FileFormat::Xlsx).unwrap(),
        litchi_ops::open_bytes(
            include_bytes!("../../../test-data/ooxml/xlsx/SimpleNormal.xlsx").to_vec(),
        )
        .unwrap(),
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode);
            compare(&book, &commands, &options);
            let mut with_error = commands.to_vec();
            with_error.insert(
                2,
                set("/sheet[1]/C4".into(), props! {Key::wire("font.size")=>-1}),
            );
            if mode == BatchMode::Atomic {
                let error = book.batch_with(&with_error, &options).unwrap_err();
                assert_eq!(error.item(), Some(2));
                assert_eq!(
                    error.message(),
                    book.apply(&with_error[2]).unwrap_err().message()
                );
            } else {
                compare(&book, &with_error, &options);
            }
            with_error[2] = set(
                "/sheet[1]/C4".into(),
                props! {Key::wire("border.LEFT.color")=>"#FF0000",Key::wire("font.bold")=>true},
            );
            let warn = options.unsupported(Unsupported::Warn);
            compare(&book, &with_error, &warn);
            with_error[2] = cell("C4", Props::from_wire([("NotAnXf", true), ("bold", true)]));
            compare(&book, &with_error, &warn);
            let commit = book.batch_with(&with_error, &warn).unwrap();
            let ItemResult::Applied(applied) = &commit.value()[2] else {
                panic!("the valid property should be applied");
            };
            assert!(applied.changed);
            assert_eq!(applied.warnings[0].property_wire(), Some("NotAnXf"));
        }
    }
}

#[test]
fn repeated_formats_observe_prior_changes_with_bounded_history() {
    let file = create(FileFormat::Xlsx).unwrap();
    let commands = (0..32)
        .map(|i| {
            set(
                "/sheet[1]/A1".into(),
                Props::from_wire([("font.bold", i % 2 == 0)]),
            )
        })
        .collect::<Vec<_>>();
    let charge = file
        .apply(&commands[0])
        .unwrap()
        .diagnostics()
        .snapshot_bytes();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let limits = SemanticLimits::builder()
            .max_snapshot_bytes(6 * charge)
            .unwrap()
            .build()
            .unwrap();
        compare(
            &file,
            &commands,
            &Options::new()
                .mode(mode)
                .edit_options(EditOptions::new().semantic_limits(limits)),
        );
        let limits = SemanticLimits::builder()
            .max_snapshot_bytes(charge - 1)
            .unwrap()
            .build()
            .unwrap();
        let error = file
            .batch_with_options(&commands, mode, EditOptions::new().semantic_limits(limits))
            .unwrap_err();
        assert_eq!(error.item(), Some(0));
        assert_eq!(error.code(), litchi_ops::Code::LimitExceeded);
    }
}
