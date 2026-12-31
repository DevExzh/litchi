//! A read belongs to one revision, even after the batch edits its target again.
#![cfg(all(feature = "docx", feature = "xlsx", feature = "pptx"))]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchMode, Code, EditOptions, File, ItemResult, batch, create, open_bytes};
use serde_json::{Value, json};

fn output(result: &ItemResult) -> Value {
    let ItemResult::Read(read) = result else {
        panic!("{result:?}")
    };
    serde_json::from_str(read.json()).unwrap()
}

fn execute(
    file: &File,
    commands: &Value,
    mode: BatchMode,
) -> litchi_ops::Result<batch::BatchCommit> {
    let text = commands.to_string();
    let items = batch::from_bytes(text.as_bytes(), &batch::SourceLimits::default())?;
    file.batch_with(
        items,
        &Options::new().mode(mode).unsupported(Unsupported::Warn),
    )
}

#[test]
fn reads_observe_pending_writes_and_preserve_undo() {
    for (format, seed, path, key) in [
        (
            FileFormat::Docx,
            json!([{"op":"add","parent":"/body","type":"paragraph","props":{"text":"before"}}]),
            "/body/p[1]",
            "text",
        ),
        (
            FileFormat::Pptx,
            json!([
                {"op":"add","parent":"/","type":"slide","props":{"layout":"Blank"}},
                {"op":"add","parent":"/slide[1]","type":"shape","props":{"text":"before","width":"2in","height":"1in"}}
            ]),
            "/slide[1]/shape[1]",
            "text",
        ),
        (
            FileFormat::Xlsx,
            json!([{"op":"set","path":"/Sheet1/A1","props":{"value":"before"}}]),
            "/Sheet1/A1",
            "value",
        ),
    ] {
        let file = execute(&create(format).unwrap(), &seed, BatchMode::Atomic)
            .unwrap()
            .into_file();
        let original = file.to_bytes().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commands = json!([
                {"op":"set","path":path,"props":{(key):"edited"}},
                {"op":"GET","path":path,"depth":0},
                {"op":"view","mode":"text"},
                {"op":"set","path":path,"props":{(key):"final"}},
                {"op":"get","path":path},
            ]);
            let commit = execute(&file, &commands, mode).unwrap();
            let results = commit.value();
            assert_eq!(output(&results[1])["text"], "edited", "{format:?}");
            assert!(output(&results[2]).to_string().contains("edited"));
            assert_eq!(output(&results[4])["text"], "final");
            assert_eq!(commit.diagnostics().operations(), 2);
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), original);
        }
    }
}

#[test]
fn read_failure_rolls_back_or_keeps_both_neighbors() {
    let file = create(FileFormat::Xlsx).unwrap();
    let commands = json!([
        {"op":"set","path":"/Sheet1/A1","props":{"value":"first","BadKey":true}},
        {"op":"get","path":"/missing/A1"},
        {"op":"query","path":"cell","depth":0},
        {"op":"set","path":"/Sheet1/A1","props":{"value":"last"}},
        {"op":"get","path":"/Sheet1/A1"}
    ]);
    let error = execute(&file, &commands, BatchMode::Atomic).unwrap_err();
    assert_eq!((error.code(), error.item()), (Code::PathNotFound, Some(1)));
    let commit = execute(&file, &commands, BatchMode::BestEffort).unwrap();
    let [
        ItemResult::Applied(first),
        ItemResult::Failed(error),
        query,
        _,
        last,
    ] = commit.value()
    else {
        panic!()
    };
    assert_eq!(first.warnings[0].property_wire(), Some("BadKey"));
    assert_eq!(first.warnings[0].item(), Some(0));
    assert_eq!((error.code(), error.item()), (Code::PathNotFound, Some(1)));
    assert_eq!(output(query)["results"][0]["text"], "first");
    assert_eq!(output(last)["text"], "last");
}

#[test]
fn bounded_outputs_and_strict_fields() {
    let file = create(FileFormat::Docx).unwrap();
    let commands = json!([
        {"op":"get","props":{"bold":true}},
        {"op":"query","selector":"p","path":"p"},
        {"op":"query"},
        {"op":"view","mode":"unknown"},
        {"op":"raw","xpath":"*"},
        {"op":"validate","depth":0},
        {"op":"get","depth":-1},
        {"op":"get","depth":9999},
        {"op":"get"}
    ]);
    let commit = execute(&file, &commands, BatchMode::BestEffort).unwrap();
    for (index, item) in commit.value()[..8].iter().enumerate() {
        let ItemResult::Failed(e) = item else {
            panic!("{index}: {item:?}")
        };
        assert_eq!(e.item(), Some(index));
    }
    assert_eq!(output(&commit.value()[8])["path"], "/");
    assert!(!commit.diagnostics().changed());
    let ItemResult::Read(read) = &commit.value()[8] else {
        panic!()
    };
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(read.json().len())
        .unwrap()
        .build()
        .unwrap();
    let items = [batch::BatchItem::new("get"), batch::BatchItem::new("get")];
    let error = file
        .batch_with_options(
            items,
            BatchMode::BestEffort,
            EditOptions::new().semantic_limits(limits),
        )
        .unwrap_err();
    assert_eq!((error.code(), error.item()), (Code::LimitExceeded, Some(1)));
}

#[test]
fn history_exhaustion_names_the_write_after_reads() {
    let file = execute(
        &create(FileFormat::Docx).unwrap(),
        &json!([{"op":"add","parent":"/body","type":"paragraph","props":{"text":"original"}}]),
        BatchMode::Atomic,
    )
    .unwrap()
    .into_file();
    let original = file.to_bytes().unwrap();
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(1024)
        .unwrap()
        .build()
        .unwrap();
    for write in [
        json!({"op":"set","path":"/body/p[1]","props":{"text":"changed"}}),
        json!({"op":"set","path":"/body/p[1]","props":{"bold":true}}),
        json!({"op":"add","parent":"/body","type":"paragraph","props":{"text":"more"}}),
    ] {
        let commands = json!([
            {"op":"get","path":"/body/p[1]","depth":0},
            {"op":"meta","dumpVersion":2},
            write,
            {"op":"get","path":"/body/p[1]","depth":0}
        ])
        .to_string();
        let items = batch::from_bytes(commands.as_bytes(), &Default::default()).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let error = file
                .batch_with_options(&items, mode, EditOptions::new().semantic_limits(limits))
                .unwrap_err();
            assert_eq!(
                (error.code(), error.item()),
                (Code::LimitExceeded, Some(2)),
                "{commands} {mode:?} {error}"
            );
        }
    }
    assert_eq!(file.to_bytes().unwrap(), original);
}

#[test]
fn reads_release_superseded_history_without_weakening_the_limit() {
    for (format, path, key, setup) in [
        (
            FileFormat::Docx,
            "/body/p[1]",
            "text",
            json!([{"op":"add","parent":"/body","type":"paragraph","props":{"text":"seed"}}]),
        ),
        (FileFormat::Xlsx, "/Sheet1/A1", "value", json!([])),
        #[cfg(feature = "xlsb")]
        (FileFormat::Xlsb, "/Sheet1/A1", "value", json!([])),
        #[cfg(feature = "ods")]
        (FileFormat::Ods, "/Sheet1/A1", "value", json!([])),
    ] {
        let file = execute(&create(format).unwrap(), &setup, BatchMode::Atomic)
            .unwrap()
            .into_file();
        let original = file.to_bytes().unwrap();
        let mut commands = Vec::new();
        for i in 0..12 {
            commands.push(json!({"op":"set","path":path,"props":{(key):format!("value{i}")}}));
            commands.push(json!({"op":"get","path":path,"depth":0}));
        }
        let text = json!(commands).to_string();
        let items = batch::from_bytes(text.as_bytes(), &Default::default()).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let run = |bytes| {
                let limits = litchi_ops::transaction::SemanticLimits::builder()
                    .max_snapshot_bytes(bytes)
                    .unwrap()
                    .build()
                    .unwrap();
                file.batch_with_options(&items, mode, EditOptions::new().semantic_limits(limits))
            };
            let first = file
                .batch(&items[..2], mode)
                .unwrap()
                .diagnostics()
                .snapshot_bytes();
            let commit = run(5 * first).unwrap_or_else(|e| panic!("{format:?} {mode:?}: {e}"));
            assert_eq!(commit.diagnostics().operations(), 12);
            assert!(commit.diagnostics().snapshot_bytes() <= 5 * first);
            for (i, pair) in commit.value().chunks_exact(2).enumerate() {
                assert_eq!(output(&pair[1])["text"], format!("value{i}"));
            }
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), original);
            assert_eq!(
                commit.patch().apply(&restored).unwrap().to_bytes().unwrap(),
                commit.file().to_bytes().unwrap()
            );
            let e = run(first - 1).unwrap_err();
            assert_eq!((e.code(), e.item()), (Code::LimitExceeded, Some(0)));
        }
    }
}

#[cfg(feature = "xlsb")]
#[test]
fn mixed_xlsb_batch_explains_a_retained_patch_limit() {
    let file = create(FileFormat::Xlsb).unwrap();
    let commands = br#"[
        {"command":"get","path":"/","depth":0},
        {"command":"set","path":"/Sheet1/A1","props":{"value":"test"}}
    ]"#;
    let items = batch::from_bytes(commands, &Default::default()).unwrap();
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(1024)
        .unwrap()
        .build()
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let e = file
            .batch_with_options(&items, mode, EditOptions::new().semantic_limits(limits))
            .unwrap_err();
        assert_eq!((e.code(), e.item()), (Code::LimitExceeded, Some(1)));
        assert!(e.message().contains("history"), "{e}");
        assert!(
            e.suggestion()
                .is_some_and(|s| s.contains("fewer reads") && s.contains("batches")),
            "{e}"
        );
    }
}

#[test]
fn rejected_read_arguments_include_the_standalone_advice() {
    let file = create(FileFormat::Docx).unwrap();
    for (item, message, suggestion) in [
        (
            json!({"op":"view","mode":"sideways"}),
            "unknown view mode `sideways`",
            "use text, annotated, outline, stats or issues",
        ),
        (
            json!({"op":"dump","path":"/body"}),
            "dump covers the whole document only",
            "dump `/` (the default); subtree dumps are not supported yet",
        ),
    ] {
        let e = execute(&file, &json!([item]), BatchMode::Atomic).unwrap_err();
        assert_eq!(e.message(), message);
        assert_eq!(e.suggestion(), Some(suggestion));
    }
}

#[cfg(feature = "xlsb")]
#[test]
fn distinct_xlsb_values_share_a_commit_only_while_their_reads_are_independent() {
    let file = create(FileFormat::Xlsb).unwrap();
    let mut commands = Vec::new();
    for i in 1..=32 {
        let path = format!("/sheet[1]/A{i}");
        commands.push(json!({"op":"set","path":path,"props":{"value":i.to_string()}}));
        commands.push(json!({"op":"get","path":path,"depth":0}));
    }
    commands.extend([
        json!({"op":"set","path":"/sheet[1]/a2","props":{"value":"99"}}),
        json!({"op":"get","path":"/sheet[1]/a2","depth":0}),
        json!({"op":"set","path":"/sheet[1]/B1","props":{"value":100}}),
        json!({"op":"get","path":"/sheet[1]/A2","depth":0}),
    ]);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = execute(&file, &json!(commands), mode).unwrap();
        assert!(
            result.diagnostics().commits() <= 4,
            "{:?}",
            result.diagnostics()
        );
        assert_eq!(result.diagnostics().operations(), 34);
        for (i, pair) in result.value().chunks_exact(2).enumerate() {
            let text = if i < 32 { i + 1 } else { 99 };
            assert_eq!(output(&pair[1])["text"], text.to_string());
        }
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[cfg(feature = "xlsb")]
#[test]
fn xlsb_read_failure_retries_in_wire_order() {
    let file = create(FileFormat::Xlsb).unwrap();
    let commands = json!([
        {"op":"get","depth":0},
        {"op":"set","path":"/Sheet1/A1","props":{"value":"first"}},
        {"op":"get","path":"/Sheet1/A1"},
        {"op":"set","path":"/Sheet1/B1","props":{"value":"second"}},
        {"op":"get","path":"/Sheet1/B1","depth":9999},
        {"op":"set","path":"/Sheet1/C1","props":{"value":"third"}},
        {"op":"get","path":"/Sheet1/C1"}
    ]);
    let error = execute(&file, &commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(
        (error.item(), error.code()),
        (Some(4), Code::MaxDepthExceeded)
    );
    let commit = execute(&file, &commands, BatchMode::BestEffort).unwrap();
    assert_eq!(commit.diagnostics().operations(), 3);
    assert_eq!(output(&commit.value()[2])["text"], "first");
    assert!(matches!(&commit.value()[4],ItemResult::Failed(e) if e.item()==Some(4)));
    assert_eq!(output(&commit.value()[6])["text"], "third");
}

/// A text edit takes over a presentation whose properties nobody has read.
#[test]
fn document_properties_survive_a_pptx_text_edit_before_the_first_read() {
    let source = include_bytes!("../../../test-data/ooxml/pptx/curvedConnectors.pptx");
    let commands = json!([
        {"op":"set","path":"/slide[1]/shape[1]","props":{"text":"t"}},
        {"op":"get","path":"/","depth":0},
    ]);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let file = open_bytes(source.to_vec()).unwrap();
        let commit = execute(&file, &commands, mode).unwrap();
        let read = output(&commit.value()[1]);
        assert!(read.to_string().contains("revisionNumber"), "{read}");
        let saved = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        let again = execute(&saved, &json!([commands[1]]), mode).unwrap();
        assert_eq!(read, output(&again.value()[0]));
    }
}

#[test]
fn isolated_commands_release_superseded_snapshots_without_a_read() {
    let paragraph =
        json!({"op":"add","parent":"/body","type":"paragraph","props":{"text":"seed".repeat(120)}});
    let mut paragraphs = vec![paragraph; 32];
    paragraphs[0]["props"]["text"] = json!("first");
    let document = execute(
        &create(FileFormat::Docx).unwrap(),
        &json!(paragraphs),
        BatchMode::Atomic,
    )
    .unwrap()
    .into_file();
    let mut cases = vec![
        (
            document.clone(),
            json!({"op":"add","parent":"/body","from":"/body/p[1]"}),
        ),
        (
            document,
            json!({"op":"move","path":"/body/p[1]","to":"/body","index":31}),
        ),
    ];
    for format in [
        #[cfg(feature = "xlsb")]
        FileFormat::Xlsb,
        #[cfg(feature = "xls")]
        FileFormat::Xls,
        #[cfg(feature = "ods")]
        FileFormat::Ods,
    ] {
        let numbers = (1..=16)
            .map(|i| json!({"op":"set","path":format!("/sheet[1]/A{i}"),"props":{"value":i}}))
            .collect::<Vec<_>>();
        let sheet = execute(&create(format).unwrap(), &json!(numbers), BatchMode::Atomic)
            .unwrap()
            .into_file();
        cases.push((
            sheet,
            json!({"op":"set","path":"/sheet[1]/A1","props":{"font.bold":true}}),
        ));
    }
    for (file, item) in cases {
        let original = file.to_bytes().unwrap();
        let mut commands = vec![item; 16];
        if file.format() != Some(FileFormat::Docx) {
            for (i, cmd) in commands.iter_mut().enumerate() {
                cmd["path"] = json!(format!("/sheet[1]/A{}", i + 1));
            }
        }
        let text = json!(commands).to_string();
        let items = batch::from_bytes(text.as_bytes(), &Default::default()).unwrap();
        let first = file
            .apply(&items[0])
            .unwrap()
            .diagnostics()
            .snapshot_bytes();
        let limits = litchi_ops::transaction::SemanticLimits::builder()
            .max_snapshot_bytes(first * 8)
            .unwrap()
            .build()
            .unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file
                .batch_with_options(&items, mode, EditOptions::new().semantic_limits(limits))
                .unwrap_or_else(|e| panic!("{:?} {mode:?}: {e}", file.format()));
            assert_eq!(result.diagnostics().operations(), items.len());
            if file.format() == Some(FileFormat::Xlsb) {
                assert_eq!(result.diagnostics().commits(), 1);
            }
            let undo = result.patch().inverse().apply(result.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), original);
            assert_eq!(
                result.patch().apply(&undo).unwrap().to_bytes().unwrap(),
                result.file().to_bytes().unwrap()
            );
        }
    }
}
