//! Command-channel semantics over the same immutable transaction coordinator.
#![cfg(feature = "docx")]
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, NewNode, OpenOptions, Placement, SourceMode,
    props,
};
use std::io::{Cursor, Write as _};

const XML: &str = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>FIRST_PRIVATE</w:t></w:r><w:r><w:t>tail</w:t></w:r></w:p><!--between--><w:p><w:r><w:t>second</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#;

fn bytes() -> Vec<u8> {
    bytes_with_xml(XML)
}

fn bytes_with_xml(xml: &str) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, text) in [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        ("word/document.xml", xml),
        ("opaque.xml", "<opaque>UNTOUCHED_PRIVATE</opaque>"),
    ] {
        writer.start_file(name, options).unwrap();
        writer.write_all(text.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

fn open(eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}
fn text(file: &File) -> String {
    file.get("/body/p[1]/r[1]")
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}
fn items(json: &str) -> Vec<BatchItem<'_>> {
    litchi_ops::batch::from_bytes(json.as_bytes(), &litchi_ops::batch::SourceLimits::default())
        .unwrap()
}
fn applied(result: &ItemResult) -> &litchi_ops::Applied {
    match result {
        ItemResult::Applied(value) => value,
        ItemResult::Failed(error) => panic!("unexpected item failure {error:?}"),
        _ => panic!("unknown result"),
    }
}
fn failed(result: &ItemResult, index: usize, code: Code) {
    let ItemResult::Failed(error) = result else {
        panic!("expected item failure")
    };
    assert_eq!(error.item(), Some(index));
    assert_eq!(error.code(), code);
}

#[test]
fn ordered_five_command_batches_match_single_operation_bytes_and_invert() {
    let input = items(
        r#"[
      {"command":"meta","dumpVersion":2},
      {"command":"ADD","parent":"/body","type":"paragraph","props":{"text":"third"}},
      {"command":"set","path":"/body/p[3]/r[1]","props":{"text":"last"}},
      {"command":"move","path":"/body/p[3]","index":0},
      {"command":"swap","path":"/body/p[1]","path2":"/body/p[2]"},
      {"command":"remove","path":"/body/p[3]"}
    ]"#,
    );
    for eager in [false, true] {
        let file = open(eager);
        let oracle = file
            .add(
                "/body",
                NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "third"),
            )
            .unwrap()
            .file
            .set(
                "/body/p[3]/r[1]",
                props! {litchi_ops::Key::wire("text")=>"last"},
            )
            .unwrap()
            .move_to("/body/p[3]", Placement::Start)
            .unwrap()
            .swap("/body/p[1]", "/body/p[2]")
            .unwrap()
            .remove("/body/p[3]")
            .unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(&input, mode).unwrap();
            assert_eq!(commit.value().len(), 6);
            assert!(!applied(&commit.value()[0]).changed);
            assert_eq!(
                applied(&commit.value()[1])
                    .path
                    .as_ref()
                    .unwrap()
                    .to_string(),
                "/body/p[3]"
            );
            assert!(
                commit.value()[1..]
                    .iter()
                    .all(|result| applied(result).changed)
            );
            assert_eq!(commit.diagnostics().operations(), 5);
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                oracle.to_bytes().unwrap()
            );
            assert_eq!(
                commit.patch().apply(&file).unwrap().to_bytes().unwrap(),
                oracle.to_bytes().unwrap()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes()
            );
            assert_eq!(file.to_bytes().unwrap(), bytes());
        }
    }
}

#[test]
fn atomic_stops_at_first_failure_with_original_wire_index() {
    let file = open(false);
    let input = items(
        r#"[
      {"command":"meta","dumpVersion":2},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"staged"}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"partial","wrong-property":true}},
      {"command":"remove","path":"/body/p[1]"}
    ]"#,
    );
    let pulls = std::cell::Cell::new(0);
    let error = file
        .batch(
            input.into_iter().inspect(|_| pulls.set(pulls.get() + 1)),
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(error.item(), Some(2));
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(pulls.get(), 3);
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn best_effort_discards_failed_candidates_and_keeps_original_item_indices() {
    for eager in [false, true] {
        let file = open(eager);
        let commit = file.batch(items(r#"[
          {"command":"unknown_PRIVATE"},
          {"command":"meta","dumpVersion":2},
          {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"staged"}},
          {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"partial","wrong-property":true}},
          {"command":"add","parent":"/body","type":"paragraph","props":{"text":"third"}},
          {"command":"remove","path":"/body/p[99]"},
          {"command":"set","path":"/body/p[3]/r[1]","props":{"bold":true}}
        ]"#), BatchMode::BestEffort).unwrap();
        assert_eq!(commit.value().len(), 7);
        failed(&commit.value()[0], 0, Code::UnsupportedCommand);
        failed(&commit.value()[3], 3, Code::UnsupportedProperty);
        failed(&commit.value()[5], 5, Code::PathNotFound);
        assert_eq!(commit.diagnostics().operations(), 3);
        assert_eq!(text(commit.file()), "staged");
        let oracle = file
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("text")=>"staged"},
            )
            .unwrap()
            .add(
                "/body",
                NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "third"),
            )
            .unwrap()
            .file
            .set(
                "/body/p[3]/r[1]",
                props! {litchi_ops::Key::wire("bold")=>true},
            )
            .unwrap();
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            oracle.to_bytes().unwrap()
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );
        assert!(!format!("{commit:?} {:?}", commit.value()).contains("PRIVATE"));
    }
}

#[test]
fn single_apply_preserves_path_value_and_has_the_same_strict_admission() {
    let file = open(false);
    let mut add = BatchItem::new("add");
    add.path = Some("/body".into());
    add.kind = Some("paragraph".into());
    let commit = file.apply(&add).unwrap();
    assert_eq!(
        commit.value().path.as_ref().unwrap().to_string(),
        "/body/p[3]"
    );
    assert!(commit.value().changed);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes()
    );
    let mut set = BatchItem::new("set");
    set.path = Some("/body/p[1]".into());
    let error = file.apply(set).unwrap_err();
    assert_eq!(error.code(), Code::MissingArgument);
    assert_eq!(error.item(), Some(0));
}

#[test]
fn strict_fields_aliases_and_placement_conflicts_never_drop_data() {
    let file = open(false);
    for json in [
        r#"[{"command":"set","path":"/body/p[1]","props":{"bold":true},"text":"unused"}]"#,
        r#"[{"command":"remove","path":"/body/p[1]","props":{}}]"#,
        r#"[{"command":"add","parent":"/body","path":"/body","type":"paragraph"}]"#,
        r#"[{"command":"add","parent":"/body","type":"paragraph","from":"/body/p[1]"}]"#,
        r#"[{"command":"add","parent":"/body","type":"paragraph","index":0,"after":"/body/p[1]"}]"#,
        r#"[{"command":"move","path":"/body/p[1]","before":"/body/p[2]","after":"/body/p[2]"}]"#,
        r#"[{"command":"swap","path":"/body/p[1]","path2":"/body/p[2]","to":"/body/p[2]"}]"#,
        r#"[{"command":"set","path":"/body/p[1]","props":{}}]"#,
        r#"[{"command":"move","path":"/body/p[1]","index":-1}]"#,
    ] {
        let error = file.batch(items(json), BatchMode::Atomic).unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument, "{json}");
        assert_eq!(error.item(), Some(0));
    }
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn placement_and_swap_aliases_use_current_positional_state() {
    let file = open(false);
    let input = items(
        r#"[
      {"op":"add","path":"/body","type":"paragraph","after":"/body/p[1]","props":{"text":"middle"}},
      {"command":"move","path":"/body/p[3]/r[1]","to":"/body/p[2]","index":0},
      {"command":"swap","path":"/body/p[1]","to":"/body/p[2]"}
    ]"#,
    );
    let commit = file.batch(input, BatchMode::Atomic).unwrap();
    let oracle = file
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(litchi_ops::Key::wire("text"), "middle")
                .at(Placement::after("/body/p[1]").unwrap()),
        )
        .unwrap()
        .file
        .move_to(
            "/body/p[3]/r[1]",
            Placement::inside_at("/body/p[2]", litchi_core::Position::new(0)).unwrap(),
        )
        .unwrap()
        .swap("/body/p[1]", "/body/p[2]")
        .unwrap();
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        oracle.to_bytes().unwrap()
    );
}

#[test]
fn every_known_pending_command_and_transfer_option_is_explicit() {
    let file = open(false);
    for command in [
        "get", "query", "view", "raw", "raw-set", "add-part", "validate", "import",
    ] {
        assert_eq!(
            file.apply(BatchItem::new(command)).unwrap_err().code(),
            Code::UnsupportedCapability
        );
    }
    for json in [
        r#"[{"command":"add","parent":"/body","from":"/body/p[1]"}]"#,
        r#"[{"command":"move","path":"/body/p[1]","props":{"text":"ignored"}}]"#,
        r#"[{"command":"move","path":"/body/p[1]","props":{}}]"#,
        r#"[{"command":"move","path":"/body/p[1]","to":"/body","after":"/body/p[2]"}]"#,
    ] {
        assert_eq!(
            file.batch(items(json), BatchMode::Atomic)
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
    }
    assert_eq!(
        file.apply(BatchItem::new("move")).unwrap_err().code(),
        Code::MissingArgument
    );
}

#[test]
fn metadata_outcomes_preserve_indices_and_unsupported_versions_abort_both_modes() {
    let file = open(false);
    let input = items(r#"[{"command":"meta","dumpVersion":2},{"command":"meta","dumpVersion":2}]"#);
    let commit = file.batch(input, BatchMode::Atomic).unwrap();
    assert!(commit.patch().is_noop());
    assert_eq!(commit.value().len(), 2);
    assert_eq!(commit.diagnostics().operations(), 0);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for version in [None, Some(-1), Some(0), Some(1), Some(3)] {
            let mut input =
                items(r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"staged"}}]"#);
            let mut meta = BatchItem::new("meta");
            meta.dump_version = version;
            input.push(meta);
            let error = file.batch(input, mode).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability);
            assert_eq!(error.item(), Some(1));
        }
    }
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn all_failed_empty_and_cancelling_batches_preserve_exact_input() {
    let file = open(false);
    let empty = file
        .batch(Vec::<BatchItem<'_>>::new(), BatchMode::Atomic)
        .unwrap();
    assert!(empty.value().is_empty());
    assert!(empty.patch().is_noop());
    let failed = file
        .batch(
            [BatchItem::new("bad"), BatchItem::new("get")],
            BatchMode::BestEffort,
        )
        .unwrap();
    assert_eq!(failed.diagnostics().operations(), 0);
    assert!(failed.patch().is_noop());
    let cancel = file
        .batch(
            items(
                r#"[
      {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"staged"}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"FIRST_PRIVATE"}}
    ]"#,
            ),
            BatchMode::Atomic,
        )
        .unwrap();
    assert!(cancel.value().iter().all(|r| applied(r).changed));
    assert!(cancel.patch().is_noop());
    assert!(!cancel.diagnostics().changed());
    for commit in [empty, failed, cancel] {
        assert_eq!(commit.file().to_bytes().unwrap(), bytes());
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );
    }
}

#[test]
fn input_bound_counts_failures_and_metadata_and_stops_unbounded_iterators() {
    let file = open(false);
    let limits = SemanticLimits::builder()
        .max_operations(2)
        .unwrap()
        .build()
        .unwrap();
    for command in ["bad", "meta"] {
        let pulls = std::cell::Cell::new(0);
        let input = std::iter::from_fn(|| {
            pulls.set(pulls.get() + 1);
            let mut item = BatchItem::new(command);
            if command == "meta" {
                item.dump_version = Some(2);
            }
            Some(item)
        });
        let error = file
            .batch_with_options(
                input,
                BatchMode::BestEffort,
                litchi_ops::EditOptions::new().semantic_limits(limits),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        assert_eq!(error.item(), Some(2));
        assert_eq!(pulls.get(), 3);
    }
}

#[test]
fn retained_byte_budget_is_aggregate_and_fatal_in_best_effort() {
    let file = open(false);
    let input =
        items(r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"FIRST_PRIVATE"}}]"#);
    let charge = file
        .apply(&input[0])
        .unwrap()
        .diagnostics()
        .snapshot_bytes();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(charge)
        .unwrap()
        .build()
        .unwrap();
    let pulls = std::cell::Cell::new(0);
    let commands = std::iter::repeat(input[0].clone()).inspect(|_| pulls.set(pulls.get() + 1));
    let error = file
        .batch_with_options(
            commands,
            BatchMode::BestEffort,
            litchi_ops::EditOptions::new().semantic_limits(limits),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
    assert_eq!(error.item(), Some(1));
    assert_eq!(pulls.get(), 2);
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn source_changes_during_iterator_execution_are_fatal_and_not_skipped() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("source.docx");
    std::fs::write(&path, bytes()).unwrap();
    let file = litchi_ops::open(&path).unwrap();
    let mut input = items(
        r#"[
      {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"staged"}},
      {"command":"remove","path":"/body/p[2]"},
      {"command":"add","parent":"/body","type":"paragraph"}
    ]"#,
    )
    .into_iter();
    let pulls = std::cell::Cell::new(0);
    let iter = std::iter::from_fn(|| {
        let item = input.next()?;
        pulls.set(pulls.get() + 1);
        if pulls.get() == 2 {
            std::fs::write(&path, b"changed source").unwrap();
        }
        Some(item)
    });
    let error = file.batch(iter, BatchMode::BestEffort).unwrap_err();
    assert_eq!(error.code(), Code::IoError);
    assert_eq!(pulls.get(), 2);
}

#[test]
fn selectors_resolve_against_prior_successes_and_failed_fanout_is_atomic() {
    for eager in [false, true] {
        let file = open(eager);
        let commit=file.batch(items(r#"[
          {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Drop"}},
          {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Drop"}},
          {"command":"set","path":"/body/p[text='Drop']","props":{"align":"center","wrong-property":true}},
          {"command":"remove","path":"/body/p[text='Drop']"},
          {"command":"set","path":"r","props":{"bold":true}}
        ]"#),BatchMode::BestEffort).unwrap();
        failed(&commit.value()[2], 2, Code::UnsupportedProperty);
        failed(&commit.value()[4], 4, Code::BareSelectorRejected);
        assert!(applied(&commit.value()[3]).changed);
        let oracle = file
            .add(
                "/body",
                NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "Drop"),
            )
            .unwrap()
            .file
            .add(
                "/body",
                NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "Drop"),
            )
            .unwrap()
            .file
            .remove("/body/p[text='Drop']")
            .unwrap();
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            oracle.to_bytes().unwrap()
        );
    }
}

#[test]
fn protection_and_read_only_admission_precede_iterator_consumption() {
    let signed_bytes = include_bytes!(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/xmldsign/hello-world-signed.docx"
    ));
    let signed = litchi_ops::open_bytes(signed_bytes.to_vec()).unwrap();
    let readonly =
        litchi_ops::open_bytes_with(bytes(), &OpenOptions::new().retain_source(false)).unwrap();
    for (file, code) in [
        (signed, Code::DocumentProtected),
        (readonly, Code::UnsupportedCapability),
    ] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let iter = std::iter::from_fn(|| -> Option<BatchItem<'static>> {
                panic!("protected batch polled iterator")
            });
            assert_eq!(file.batch(iter, mode).unwrap_err().code(), code);
        }
    }
}

#[test]
fn iterator_panics_cannot_mutate_the_original() {
    let file = open(false);
    let result = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let mut input = items(r#"[{"command":"remove","path":"/body/p[1]"}]"#).into_iter();
        let iter = std::iter::from_fn(|| Some(input.next().expect("user iterator panic")));
        let _ = file.batch(iter, BatchMode::BestEffort);
    }));
    assert!(result.is_err());
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn invalid_meta_fields_abort_even_best_effort_and_keep_input_untouched() {
    let file = open(false);
    let error = file
        .batch(
            items(
                r#"[
      {"command":"remove","path":"/body/p[1]"},
      {"command":"meta","dumpVersion":2,"text":"must not be ignored"}
    ]"#,
            ),
            BatchMode::BestEffort,
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
    assert_eq!(error.item(), Some(1));
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn command_run_text_controls_follow_literal_policy_with_metadata() {
    let file = open(false);
    for text in ["a\nb", "a\rb", "a\u{b}b"] {
        for meta in [false, true] {
            let mut commands = Vec::new();
            if meta {
                let mut item = BatchItem::new("meta");
                item.dump_version = Some(2);
                commands.push(item);
            }
            let mut set = BatchItem::new("set");
            set.path = Some("/body/p[1]/r[1]".into());
            set.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("TEXT"), text));
            commands.push(set);
            if text.contains('\u{b}') {
                let error = file.batch(commands, BatchMode::Atomic).unwrap_err();
                assert_eq!(error.item(), Some(usize::from(meta)));
            } else {
                let commit = file.batch(commands, BatchMode::Atomic).unwrap();
                assert_eq!(
                    commit
                        .file()
                        .get("/body/p[1]/r[1]")
                        .unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .as_deref(),
                    Some(text)
                );
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    bytes()
                );
            }
        }
    }
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn mutation_results_without_created_paths_stay_compact() {
    // Results are retained for every command. An absent path must not embed
    // the selector grammar's large inline path buffer for every simple set.
    assert!(size_of::<ItemResult>() <= 4 * size_of::<usize>());
}

#[test]
fn atomic_formatting_runs_match_sequential_bytes_and_preserve_item_changes() {
    let input = items(
        r#"[
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true,"italic":true}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
      {"command":"set","path":"/body/p[2]","props":{"align":"center"}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":false,"bold":true}}
    ]"#,
    );
    for eager in [false, true] {
        let file = open(eager);
        let oracle = file.batch(&input, BatchMode::BestEffort).unwrap();
        let grouped = file.batch(&input, BatchMode::Atomic).unwrap();
        assert_eq!(grouped.diagnostics().operations(), 4);
        assert_eq!(grouped.diagnostics().commits(), 1);
        assert_eq!(oracle.diagnostics().commits(), 4);
        assert_eq!(
            grouped
                .value()
                .iter()
                .map(|r| applied(r).changed)
                .collect::<Vec<_>>(),
            vec![true, false, true, false]
        );
        assert_eq!(
            grouped.file().to_bytes().unwrap(),
            oracle.file().to_bytes().unwrap()
        );
        assert_eq!(
            grouped
                .patch()
                .inverse()
                .apply(grouped.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );
    }
}

#[test]
fn text_metadata_and_structural_commands_close_formatting_runs() {
    let input = items(
        r#"[
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
      {"command":"set","path":"/body/p[2]","props":{"align":"center"}},
      {"command":"meta","dumpVersion":2},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"changed"}},
      {"command":"remove","path":"/body/p[1]"},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}}
    ]"#,
    );
    for eager in [false, true] {
        let file = open(eager);
        let grouped = file.batch(&input, BatchMode::Atomic).unwrap();
        let oracle = file.batch(&input, BatchMode::BestEffort).unwrap();
        assert_eq!(grouped.diagnostics().commits(), 5);
        assert_eq!(grouped.diagnostics().operations(), 6);
        assert_eq!(
            grouped.file().to_bytes().unwrap(),
            oracle.file().to_bytes().unwrap()
        );
    }
}

#[test]
fn formatting_failure_discards_pending_run_without_consuming_later_items() {
    let input = items(
        r#"[
      {"command":"meta","dumpVersion":2},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
      {"command":"set","path":"/body/p[2]","props":{"align":"center","wrong-property":true}},
      {"command":"remove","path":"/body/p[1]"}
    ]"#,
    );
    let file = open(true);
    let pulls = std::cell::Cell::new(0);
    let error = file
        .batch(
            input.iter().inspect(|_| pulls.set(pulls.get() + 1)),
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(error.item(), Some(2));
    assert_eq!(pulls.get(), 3);
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn formatting_flushes_before_native_operation_capacity_and_charges_one_snapshot_pair() {
    let input = items(
        r#"[
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":false}}
    ]"#,
    );
    let file = open(true);
    // One more than the native per-edit operation bound (65,536),
    // which is above the default batch bound.
    let wide = SemanticLimits::builder()
        .max_operations(65_537)
        .unwrap()
        .build()
        .unwrap();
    let grouped = file
        .batch_with_options(
            input.iter().cycle().take(65_537),
            BatchMode::Atomic,
            litchi_ops::EditOptions::new().semantic_limits(wide),
        )
        .unwrap();
    assert_eq!(grouped.diagnostics().operations(), 65_537);
    assert_eq!(grouped.diagnostics().commits(), 2);
    let expected = file
        .set(
            "/body/p[1]/r[1]",
            props! {litchi_ops::Key::wire("bold")=>true},
        )
        .unwrap();
    assert_eq!(
        grouped.file().to_bytes().unwrap(),
        expected.to_bytes().unwrap()
    );
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(2048)
        .unwrap()
        .build()
        .unwrap();
    let compact = file
        .batch_with_options(
            input.iter().cycle().take(100),
            BatchMode::Atomic,
            litchi_ops::EditOptions::new().semantic_limits(limits),
        )
        .unwrap();
    assert_eq!(compact.diagnostics().commits(), 1);
    assert_eq!(
        file.batch_with_options(
            input.iter().cycle().take(100),
            BatchMode::BestEffort,
            litchi_ops::EditOptions::new().semantic_limits(limits)
        )
        .unwrap_err()
        .code(),
        Code::LimitExceeded
    );
}

#[test]
fn source_change_at_end_of_pending_formatting_run_refuses_publication() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("source.docx");
    std::fs::write(&path, bytes()).unwrap();
    let file = litchi_ops::open(&path).unwrap();
    let mut input =
        items(r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}}]"#).into_iter();
    let iter = std::iter::from_fn(|| {
        let next = input.next();
        if next.is_none() {
            std::fs::write(&path, b"source changed at EOF").unwrap();
        }
        next
    });
    assert_eq!(
        file.batch(iter, BatchMode::Atomic).unwrap_err().code(),
        Code::IoError
    );
}

#[test]
fn formatting_preserves_opaque_properties_and_uncompacted_text_markup() {
    let xml = XML.replace("<w:r><w:t>FIRST_PRIVATE</w:t>",
        "<w:r><w:rPr><!--opaque--><x:custom xmlns:x=\"urn:test\"/></w:rPr><w:t>FIRST</w:t><w:t>_PRIVATE</w:t>");
    let original = bytes_with_xml(&xml);
    let input = items(
        r#"[
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"italic":true}}
    ]"#,
    );
    for mode in [SourceMode::Eager, SourceMode::Auto] {
        let file =
            litchi_ops::open_bytes_with(original.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let grouped = file.batch(&input, BatchMode::Atomic).unwrap();
        let oracle = file.batch(&input, BatchMode::BestEffort).unwrap();
        assert_eq!(
            grouped.file().to_bytes().unwrap(),
            oracle.file().to_bytes().unwrap()
        );
        assert_eq!(
            grouped
                .patch()
                .inverse()
                .apply(grouped.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
    }
}

#[test]
fn cached_formatting_target_does_not_bypass_source_revision_fences() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("source.docx");
    std::fs::write(&path, bytes()).unwrap();
    let file = litchi_ops::open(&path).unwrap();
    let input = items(
        r#"[
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":false}},
      {"command":"remove","path":"/body/p[2]"}
    ]"#,
    );
    let pulls = std::cell::Cell::new(0);
    let iter = input.into_iter().inspect(|_| {
        pulls.set(pulls.get() + 1);
        if pulls.get() == 2 {
            std::fs::write(&path, b"source changed before cached target").unwrap();
        }
    });
    assert_eq!(
        file.batch(iter, BatchMode::Atomic).unwrap_err().code(),
        Code::IoError
    );
    assert_eq!(pulls.get(), 2);
}

#[test]
fn command_run_add_normalizes_inline_controls_without_splitting_paragraphs() {
    use litchi_docx::{RunBreakType, RunContent};
    for eager in [false, true] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let file = open(eager);
            let mut add = BatchItem::new("add");
            add.parent = Some("/body/p[1]".into());
            add.kind = Some("RuN".into());
            add.props = Some(
                litchi_ops::Props::from_props(
                    props! { litchi_ops::Key::wire("TEXT") => "α\r\nβ\rγ\nδ\u{b}ε\t\\n", litchi_ops::Key::wire("bold") => true },
                )
                .unwrap(),
            );
            let commit = file.batch([add], mode).unwrap();
            assert!(
                matches!(&commit.value()[0], ItemResult::Applied(result) if result.path.as_ref().unwrap().to_string() == "/body/p[1]/r[3]")
            );
            let saved = commit.file().to_bytes().unwrap();
            let package = litchi_docx::Package::from_bytes(&saved).unwrap();
            let paragraphs = package.document().unwrap().paragraphs().unwrap();
            assert_eq!(paragraphs.len(), 2);
            let runs = paragraphs[0].runs().unwrap();
            assert_eq!(runs.len(), 3);
            assert_eq!(runs[2].bold().unwrap(), Some(true));
            let contents = runs[2].contents().unwrap();
            assert_eq!(contents.len(), 11);
            for index in [1, 3, 5, 7] {
                assert!(
                    matches!(contents[index], RunContent::Break(value) if value.break_type == RunBreakType::TextWrapping)
                );
            }
            assert!(matches!(contents[9], RunContent::Tab));
            assert!(matches!(&contents[10], RunContent::Text(value) if value == "\\n"));
            assert_eq!(runs[2].text().unwrap(), "α\nβ\nγ\nδ\nε\t\\n");
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes()
            );
            assert_eq!(file.to_bytes().unwrap(), bytes());
        }
    }
}

#[test]
fn run_add_controls_preserve_atomic_and_best_effort_failure_boundaries() {
    for eager in [false, true] {
        let file = open(eager);
        let mut add = BatchItem::new("add");
        add.parent = Some("/body/p[1]".into());
        add.kind = Some("r".into());
        add.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "a\u{b}b"));
        let mut invalid = add.clone();
        invalid.props =
            Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "bad\u{1}"));
        let error = file
            .batch([add.clone(), invalid.clone()], BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(error.item(), Some(1));
        let commit = file.batch([add, invalid], BatchMode::BestEffort).unwrap();
        assert!(matches!(commit.value()[0], ItemResult::Applied(_)));
        assert!(matches!(&commit.value()[1], ItemResult::Failed(error) if error.item() == Some(1)));
        assert_eq!(
            commit
                .file()
                .get("/body/p[1]/r[3]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("a\nb")
        );
        assert!(commit.file().get("/body/p[1]/r[4]").is_err());
        assert_eq!(file.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn wire_add_accepts_v2_run_and_paragraph_controls() {
    let file = open(false);
    let commands = items(
        r#"[{"command":"meta","dumpVersion":2},{"command":"add","parent":"/body/p[1]","type":"r","props":{"text":"earlier\r","TEXT":"final\r\n\u000b"}}]"#,
    );
    let batch = file.batch(&commands, BatchMode::Atomic).unwrap();
    let single = file.apply(&commands[1]).unwrap();
    assert_eq!(
        batch.file().to_bytes().unwrap(),
        single.file().to_bytes().unwrap()
    );
    assert_eq!(
        batch
            .file()
            .get("/body/p[1]/r[3]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("final\n\n")
    );
    for kind in ["p", "paragraph"] {
        let mut add = BatchItem::new("add");
        add.parent = Some("/body".into());
        add.kind = Some(kind.into());
        add.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "a\nb"));
        assert_eq!(
            file.apply(add)
                .unwrap()
                .into_value()
                .path
                .unwrap()
                .to_string(),
            "/body/p[3]"
        );
    }
}

#[test]
fn direct_paragraph_command_controls_normalize_and_preserve_transaction_boundaries() {
    for eager in [false, true] {
        let file = open(eager);
        let commands = items(
            r#"[{"command":"set","path":"/body/p[2]","props":{"align":"center"}},{"command":"set","path":"/body/Paragraph[2]","props":{"TEXT":"a\r\nb\rc\nd\u000be\tend"}}]"#,
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(&commands, mode).unwrap();
            assert_eq!(
                commit
                    .file()
                    .get("/body/p[2]")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("a\nb\nc\nd\ne\tend")
            );
            assert!(
                !commit
                    .file()
                    .apply(&commands[1])
                    .unwrap()
                    .diagnostics()
                    .changed()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes()
            );
            for target in ["/body/p, r", "/body"] {
                let mut invalid = commands[1].clone();
                invalid.path = Some(target.into());
                let error = file
                    .batch([commands[1].clone(), invalid.clone()], BatchMode::Atomic)
                    .unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedCapability);
                assert_eq!(error.item(), Some(1));
                let partial = file
                    .batch([commands[1].clone(), invalid], BatchMode::BestEffort)
                    .unwrap();
                assert!(
                    matches!(&partial.value()[1], ItemResult::Failed(error) if error.item() == Some(1))
                );
            }
        }
        assert_eq!(file.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn paragraph_selector_commands_normalize_controls_and_preserve_inverse() {
    for eager in [false, true] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let file = open(eager);
            let commands = items(
                r#"[{"command":"set","path":"/body/p[1]","props":{"align":"center"}},{"command":"set","path":"/body/p[text!='']","props":{"TEXT":"a\r\nb\rc\u000bd\tend"}}]"#,
            );
            let commit = file.batch(&commands, mode).unwrap();
            for index in [1, 2] {
                assert_eq!(
                    commit
                        .file()
                        .get(format!("/body/p[{index}]").as_str())
                        .unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .as_deref(),
                    Some("a\nb\nc\nd\tend")
                );
            }
            assert!(
                !commit
                    .file()
                    .apply(&commands[1])
                    .unwrap()
                    .diagnostics()
                    .changed()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes()
            );
            assert_eq!(file.to_bytes().unwrap(), bytes());
        }
    }
}

#[test]
fn command_text_selector_admission_keeps_diagnostics_and_target_scope() {
    for eager in [false, true] {
        let file = open(eager);
        for (target, code) in [
            ("p", Code::BareSelectorRejected),
            ("/body/p[text='missing']", Code::ZeroMatches),
            ("/body/p[not(unknown=secret)]", Code::InvalidSelector),
            ("/body/p, r", Code::UnsupportedCapability),
        ] {
            let mut set = BatchItem::new("set");
            set.path = Some(target.into());
            set.props =
                Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "a\u{b}b"));
            let error = file.apply(set).unwrap_err();
            assert_eq!(error.code(), code, "{target}");
            assert_eq!(error.item(), Some(0));
        }
        let commands = items(
            r#"[{"command":"set","path":"/body/p[2]","props":{"text":"selected"}},{"command":"set","path":"/body/p[text='selected']","props":{"text":"new\u000btext"}}]"#,
        );
        let commit = file.batch(commands, BatchMode::Atomic).unwrap();
        assert_eq!(
            commit
                .file()
                .get("/body/p[2]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("new\ntext")
        );
        assert_eq!(text(commit.file()), "FIRST_PRIVATE");
        assert_eq!(file.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn command_run_text_replaces_first_literal_node_and_preserves_other_content() {
    let source = bytes_with_xml(&XML.replace(
        "<w:t>FIRST_PRIVATE</w:t>",
        "<w:t xml:space=\"preserve\">FIRST_PRIVATE</w:t><w:t>suffix</w:t><w:tab/><w:br/>",
    ));
    let authored = " A\r\nB\rC\nD\tE\u{2011}\u{ad}&< ";
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            source.clone(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        let mut command = BatchItem::new("set");
        command.path = Some("/body/p[1]/r[1]".into());
        command.props = Some(
            litchi_ops::Props::new()
                .with(litchi_ops::Key::wire("TEXT"), authored)
                .with(litchi_ops::Key::wire("bold"), true),
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch([command.clone()], mode).unwrap();
            assert_eq!(text(commit.file()), format!("{authored}suffix\t\n"));
            assert!(
                !commit
                    .file()
                    .apply(&command)
                    .unwrap()
                    .diagnostics()
                    .changed()
            );
            assert_eq!(
                commit.patch().apply(&file).unwrap().to_bytes().unwrap(),
                commit.file().to_bytes().unwrap()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                source
            );
            let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
            assert_eq!(text(&reopened), format!("{authored}suffix\t\n"));
        }
        let native = file
            .set(
                "/body/p[1]/r[1]",
                props! {litchi_ops::Key::wire("text") => "native\ntext"},
            )
            .unwrap();
        assert_eq!(text(&native), "native\ntext");
        assert_eq!(file.to_bytes().unwrap(), source);
    }
}

#[test]
fn command_run_literal_text_obeys_selector_and_failure_boundaries() {
    for eager in [false, true] {
        let file = open(eager);
        let commands = items(
            r#"[{"command":"set","path":"/body/p/r[text!='']","props":{"text":"literal\r\nline\tend"}},{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"invalid\u000btext"}},{"command":"set","path":"/body/p[2]/r[1]","props":{"text":"last"}}]"#,
        );
        let error = file.batch(&commands, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(1));
        let commit = file.batch(&commands, BatchMode::BestEffort).unwrap();
        assert_eq!(text(commit.file()), "literal\r\nline\tend");
        assert!(matches!(&commit.value()[1], ItemResult::Failed(error) if error.item() == Some(1)));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );
        assert_eq!(file.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn command_run_text_refuses_special_content_and_empty_run_is_noop() {
    for eager in [false, true] {
        for child in [
            "<w:ptab/>",
            "<w:fldChar w:fldCharType=\"begin\"/>",
            "<w:instrText>PAGE</w:instrText>",
            "<w:drawing/>",
            "<w:pict/>",
            "<w:object/>",
        ] {
            let source = bytes_with_xml(&XML.replace(
                "<w:t>FIRST_PRIVATE</w:t>",
                &format!("<w:t>FIRST_PRIVATE</w:t>{child}"),
            ));
            let file = litchi_ops::open_bytes_with(
                source.clone(),
                &OpenOptions::new().source_mode(if eager {
                    SourceMode::Eager
                } else {
                    SourceMode::Auto
                }),
            )
            .unwrap();
            let command =
                items(r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"literal"}}]"#);
            assert!(file.apply(&command[0]).is_err(), "accepted {child}");
            assert_eq!(file.to_bytes().unwrap(), source);
        }
        let source = bytes_with_xml(&XML.replace("<w:t>FIRST_PRIVATE</w:t>", ""));
        let file = litchi_ops::open_bytes_with(
            source.clone(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        let command =
            items(r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"literal"}}]"#);
        let commit = file.apply(&command[0]).unwrap();
        assert!(!commit.diagnostics().changed());
        assert_eq!(commit.file().to_bytes().unwrap(), source);
    }
}

#[test]
fn command_run_literal_text_keeps_paragraph_local_namespace_context() {
    let xml = XML
        .replacen(
            "<w:p>",
            "<w:p xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
            1,
        )
        .replacen(
            "<w:r><w:t>FIRST_PRIVATE</w:t></w:r>",
            "<q:r><q:t>FIRST_PRIVATE</q:t><t xmlns=\"\">foreign</t></q:r>",
            1,
        );
    let source = bytes_with_xml(&xml);
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            source.clone(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        let command =
            items(r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"literal\r\n"}}]"#);
        let commit = file.apply(&command[0]).unwrap();
        assert_eq!(text(commit.file()), "literal\r\n");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
    }
}

#[test]
fn command_run_literal_text_expands_an_empty_text_node() {
    let source = bytes_with_xml(&XML.replace(
        "<w:t>FIRST_PRIVATE</w:t>",
        "<w:t xml:space=\"preserve\"/><w:t>tail-node</w:t>",
    ));
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            source.clone(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        let command =
            items(r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"literal\r\n"}}]"#);
        let commit = file.apply(&command[0]).unwrap();
        assert_eq!(text(commit.file()), "literal\r\ntail-node");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
    }
}

#[test]
fn paragraph_add_commands_split_blocks_copy_formatting_and_return_first_path() {
    let commands = items(
        r#"[{"command":"add","parent":"/body","type":"paragraph","after":"/body/p[1]","props":{"text":"\r\nA\rB\nC\u000bD\t\n","bold":true,"align":"center"}}]"#,
    );
    let lines = ["", "A", "B", "C\nD\t", ""];
    for eager in [false, true] {
        let file = open(eager);
        let mut oracle = file.clone();
        for (index, line) in lines.iter().enumerate() {
            oracle = oracle
                .add(
                    "/body",
                    NewNode::wire("paragraph")
                        .prop(litchi_ops::Key::wire("text"), *line)
                        .prop(litchi_ops::Key::wire("bold"), true)
                        .prop(litchi_ops::Key::wire("align"), "center")
                        .at(Placement::after(&format!("/body/p[{}]", index + 1)).unwrap()),
                )
                .unwrap()
                .file;
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(&commands, mode).unwrap();
            assert_eq!(
                applied(&commit.value()[0])
                    .path
                    .as_ref()
                    .unwrap()
                    .to_string(),
                "/body/p[2]"
            );
            assert_eq!(commit.diagnostics().operations(), 1);
            assert_eq!(commit.diagnostics().leaf_operations(), lines.len());
            assert_eq!(commit.diagnostics().commits(), 1);
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                oracle.to_bytes().unwrap()
            );
            assert_eq!(
                commit.patch().apply(&file).unwrap().to_bytes().unwrap(),
                commit.file().to_bytes().unwrap()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes()
            );
            let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
            for (index, line) in lines.iter().enumerate() {
                assert_eq!(
                    reopened
                        .get(&format!("/body/p[{}]", index + 2))
                        .unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .as_deref(),
                    Some(*line)
                );
            }
        }
        let native = file
            .add(
                "/body",
                NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "a\nb"),
            )
            .unwrap();
        assert_eq!(
            native
                .file
                .get("/body/p[3]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("a\nb")
        );
        assert!(native.file.get("/body/p[4]").is_err());
        assert_eq!(file.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn paragraph_split_is_one_atomic_item_and_later_paths_see_all_insertions() {
    for eager in [false, true] {
        let file = open(eager);
        let commands = items(
            r#"[{"command":"add","parent":"/body","type":"p","before":"/body/p[2]","props":{"text":"first\nsecond"}},{"command":"set","path":"/body/p[3]","props":{"text":"changed"}}]"#,
        );
        let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
        assert_eq!(
            commit
                .file()
                .get("/body/p[3]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("changed")
        );
        assert_eq!(
            commit
                .file()
                .get("/body/p[4]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("second")
        );
        let invalid = items(
            r#"[{"command":"add","parent":"/body","type":"p","props":{"text":"valid\ninvalid\u0001"}},{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"survives"}}]"#,
        );
        assert_eq!(
            file.batch(&invalid, BatchMode::Atomic).unwrap_err().item(),
            Some(0)
        );
        let partial = file.batch(&invalid, BatchMode::BestEffort).unwrap();
        assert!(
            matches!(&partial.value()[0], ItemResult::Failed(error) if error.item() == Some(0))
        );
        assert!(partial.file().get("/body/p[3]").is_err());
        assert_eq!(text(partial.file()), "survives");
        assert_eq!(
            partial
                .patch()
                .inverse()
                .apply(partial.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );
    }
}

#[test]
fn paragraph_split_refuses_native_capacity_before_staging() {
    let file = open(false);
    let mut add = BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("p".into());
    // 65,537 paragraphs: one more than the native operation bound.
    add.props =
        Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "\n".repeat(65_536)));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let error = file.batch([add.clone()], mode).unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        assert_eq!(error.item(), Some(0));
    }
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

fn main_document_xml(file: &File) -> String {
    use std::io::Read as _;
    let bytes = file.to_bytes().unwrap();
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    zip.by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

fn cached_field_bytes() -> Vec<u8> {
    bytes_with_xml(&XML.replace("<w:r><w:t>FIRST_PRIVATE</w:t></w:r>", r#"<w:r><w:fldChar w:fldCharType="begin" w:dirty="false"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>cached</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#))
}

#[test]
fn command_cached_run_text_marks_owner_dirty_even_for_unchanged_text() {
    let source = cached_field_bytes();
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            source.clone(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        for value in ["cached", "new\r\nresult"] {
            let mut command = BatchItem::new("set");
            command.path = Some("/body/p[1]/r[4]".into());
            command.props =
                Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), value));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch([command.clone()], mode).unwrap();
                assert!(commit.diagnostics().changed());
                assert_eq!(commit.diagnostics().operations(), 1);
                assert_eq!(commit.diagnostics().commits(), 1);
                assert_eq!(
                    commit.diagnostics().leaf_operations(),
                    if value == "cached" { 1 } else { 2 }
                );
                let xml = main_document_xml(commit.file());
                assert!(xml.contains("w:dirty=\"true\"") || xml.contains("w:dirty=\"1\""));
                assert!(xml.contains("<w:instrText>PAGE</w:instrText>"));
                assert_eq!(
                    commit
                        .file()
                        .get("/body/p[1]/r[4]")
                        .unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .as_deref(),
                    Some(value)
                );
                assert!(
                    !commit
                        .file()
                        .apply(&command)
                        .unwrap()
                        .diagnostics()
                        .changed()
                );
                assert_eq!(
                    commit.patch().apply(&file).unwrap().to_bytes().unwrap(),
                    commit.file().to_bytes().unwrap()
                );
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    source
                );
                let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
                assert_eq!(main_document_xml(&reopened), xml);
            }
        }
        let native = file
            .set(
                "/body/p[1]/r[4]",
                props! {litchi_ops::Key::wire("text") => "native"},
            )
            .unwrap();
        assert!(main_document_xml(&native).contains("w:dirty=\"false\""));
        assert_eq!(file.to_bytes().unwrap(), source);
    }
}

#[test]
fn cached_field_marker_and_text_rollback_together() {
    let source = cached_field_bytes();
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            source.clone(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        let commands = items(
            r#"[{"command":"set","path":"/body/p[1]/r[4]","props":{"text":"changed"}},{"command":"set","path":"/body/p[1]/r[4]","props":{"text":"bad\u000b"}}]"#,
        );
        assert_eq!(
            file.batch(&commands, BatchMode::Atomic).unwrap_err().item(),
            Some(1)
        );
        let partial = file.batch(&commands, BatchMode::BestEffort).unwrap();
        assert!(
            matches!(&partial.value()[1], ItemResult::Failed(error) if error.item() == Some(1))
        );
        assert_eq!(
            partial
                .file()
                .get("/body/p[1]/r[4]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("changed")
        );
        assert_eq!(
            partial
                .patch()
                .inverse()
                .apply(partial.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
        assert_eq!(file.to_bytes().unwrap(), source);
    }
}

#[test]
fn cached_run_command_skips_closed_nested_field_and_stops_at_end() {
    let source = bytes_with_xml(&XML.replace("<w:r><w:t>FIRST_PRIVATE</w:t></w:r>", r#"<w:r><w:fldChar w:fldCharType="begin" w:dirty="false"/></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="begin" w:dirty="false"/></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>inner</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>outer</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#));
    for eager in [false, true] {
        let file = litchi_ops::open_bytes_with(
            source.clone(),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        let outer =
            items(r#"[{"command":"set","path":"/body/p[1]/r[7]","props":{"text":"changed"}}]"#);
        let commit = file.apply(&outer[0]).unwrap();
        let xml = main_document_xml(commit.file());
        let begins: Vec<_> = xml
            .split("<w:fldChar")
            .skip(1)
            .map(|s| s.split("/>").next().unwrap())
            .filter(|s| s.contains("\"begin\""))
            .collect();
        assert_eq!(begins.len(), 2);
        assert!(begins[0].contains("w:dirty=\"true\"") || begins[0].contains("w:dirty=\"1\""));
        assert!(begins[1].contains("w:dirty=\"false\""));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
        let inner = items(
            r#"[{"command":"set","path":"/body/p[1]/r[5]","props":{"text":"changed inner"}}]"#,
        );
        let inner_commit = file.apply(&inner[0]).unwrap();
        let inner_xml = main_document_xml(inner_commit.file());
        let inner_begins: Vec<_> = inner_xml
            .split("<w:fldChar")
            .skip(1)
            .map(|s| s.split("/>").next().unwrap())
            .filter(|s| s.contains("\"begin\""))
            .collect();
        assert!(inner_begins[0].contains("w:dirty=\"false\""));
        assert!(
            inner_begins[1].contains("w:dirty=\"true\"")
                || inner_begins[1].contains("w:dirty=\"1\"")
        );
        assert_eq!(
            inner_commit
                .patch()
                .inverse()
                .apply(inner_commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
        let outside =
            items(r#"[{"command":"set","path":"/body/p[1]/r[9]","props":{"text":"outside"}}]"#);
        let commit = file.apply(&outside[0]).unwrap();
        assert_eq!(commit.diagnostics().leaf_operations(), 1);
        assert_eq!(
            main_document_xml(commit.file())
                .matches("w:dirty=\"false\"")
                .count(),
            2
        );
    }
}

/// `text` on direct body paragraphs joins the coalesced run.
/// A batch still equals its items applied one at a time, including run
/// paths inside a paragraph whose text the run replaced (a barrier), a
/// repeated paragraph, formatting between texts, both owners, both modes,
/// and the closure edit; a refused item keeps its wire index.
#[test]
fn coalesced_paragraph_text_sets_match_single_operations() {
    let input = items(
        r#"[
      {"command":"set","path":"/body/p[1]","props":{"text":"one"}},
      {"command":"set","path":"/body/p[2]","props":{"align":"right"}},
      {"command":"set","path":"/body/p[2]","props":{"text":"two"}},
      {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}},
      {"command":"set","path":"/body/p[1]","props":{"text":"again"}},
      {"command":"set","path":"/body/p[2]/r[1]","props":{"text":"run"}},
      {"command":"set","path":"/body/p[1]","props":{"align":"center"}},
      {"command":"set","path":"/body/p[2]","props":{"text":"last"}}
    ]"#,
    );
    for eager in [false, true] {
        let file = open(eager);
        let mut oracle = file.clone();
        for item in &input {
            let props = item.props.clone().unwrap();
            oracle = oracle.set(item.path.as_deref().unwrap(), props).unwrap();
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(&input, mode).unwrap();
            assert!(commit.value().iter().all(|result| applied(result).changed));
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                oracle.to_bytes().unwrap()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes()
            );
        }
        let edited = file
            .edit(|tx| {
                for item in &input {
                    tx.set(item.path.as_deref().unwrap(), item.props.clone().unwrap())?;
                }
                Ok(())
            })
            .unwrap()
            .into_file();
        assert_eq!(edited.to_bytes().unwrap(), oracle.to_bytes().unwrap());

        // A refused text keeps its own wire index; best effort keeps the rest.
        let refused = items(
            r#"[
          {"command":"set","path":"/body/p[1]","props":{"text":"kept"}},
          {"command":"set","path":"/body/p[2]","props":{"text":"bad\u000bvalue"}},
          {"command":"set","path":"/body/p[2]","props":{"text":"after"}}
        ]"#,
        );
        let error = file.batch(&refused, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(1));
        let code = file
            .set(
                "/body/p[2]",
                props! {litchi_ops::Key::wire("text")=>"bad\u{b}value"},
            )
            .unwrap_err()
            .code();
        assert_eq!(error.code(), code);
        let commit = file.batch(&refused, BatchMode::BestEffort).unwrap();
        applied(&commit.value()[0]);
        failed(&commit.value()[1], 1, code);
        applied(&commit.value()[2]);
        let expected = file
            .set("/body/p[1]", props! {litchi_ops::Key::wire("text")=>"kept"})
            .unwrap()
            .set(
                "/body/p[2]",
                props! {litchi_ops::Key::wire("text")=>"after"},
            )
            .unwrap();
        assert_eq!(
            commit.file().to_bytes().unwrap(),
            expected.to_bytes().unwrap()
        );
    }
}

/// Every malformed command and the refusal it gets: the code, the message
/// and whether the refusal aborts a best-effort batch.
const MALFORMED: &[(&str, Code, &str)] = &[
    // Unknown and read-only verbs.
    (
        r#"{"command":"frobnicate","path":"/body/p[1]"}"#,
        Code::UnsupportedCommand,
        "unknown batch command",
    ),
    (
        r#"{"command":" set ","path":"/body/p[1]","props":{"bold":true}}"#,
        Code::UnsupportedCommand,
        "unknown batch command",
    ),
    (
        r#"{"command":"get","path":"/body/p[1]"}"#,
        Code::UnsupportedCapability,
        "this command is not integrated into the batch result channel",
    ),
    (
        r#"{"command":"QUERY","selector":"p"}"#,
        Code::UnsupportedCapability,
        "this command is not integrated into the batch result channel",
    ),
    (
        r#"{"command":"view","mode":"text"}"#,
        Code::UnsupportedCapability,
        "this command is not integrated into the batch result channel",
    ),
    (
        r#"{"command":"raw","part":"/word/document.xml"}"#,
        Code::UnsupportedCapability,
        "this command is not integrated into the batch result channel",
    ),
    (
        r#"{"command":"raw-set","part":"/word/document.xml","xpath":"//w:p","action":"remove"}"#,
        Code::UnsupportedCapability,
        "this command is not integrated into the batch result channel",
    ),
    (
        r#"{"command":"add-part","parent":"/"}"#,
        Code::UnsupportedCapability,
        "this command is not integrated into the batch result channel",
    ),
    (
        r#"{"command":"validate"}"#,
        Code::UnsupportedCapability,
        "this command is not integrated into the batch result channel",
    ),
    (
        r#"{"command":"import","from":"x.csv"}"#,
        Code::UnsupportedCapability,
        "this command is not integrated into the batch result channel",
    ),
    // set
    (
        r#"{"command":"set","props":{"bold":true}}"#,
        Code::MissingArgument,
        "set requires path",
    ),
    (
        r#"{"command":"SET","path":"  ","props":{"bold":true}}"#,
        Code::MissingArgument,
        "set requires path",
    ),
    (
        r#"{"command":"set","path":"/body/p[1]"}"#,
        Code::MissingArgument,
        "set requires props",
    ),
    (
        r#"{"command":"set","path":"/body/p[1]","props":{}}"#,
        Code::InvalidArgument,
        "set requires at least one property",
    ),
    (
        r#"{"command":"set","path":"/body/p[1]","props":{"bold":true},"parent":"/body"}"#,
        Code::InvalidArgument,
        "this batch command does not accept the parent field",
    ),
    (
        r#"{"command":"set","props":{"bold":true},"type":"p","path2":"/body/p[2]"}"#,
        Code::InvalidArgument,
        "this batch command does not accept the path2 field",
    ),
    (
        r#"{"command":"set","path":"/body/p[1]","props":{"bold":true},"dumpVersion":2}"#,
        Code::InvalidArgument,
        "this batch command does not accept the dumpVersion field",
    ),
    // remove
    (
        r#"{"command":"remove"}"#,
        Code::MissingArgument,
        "remove requires path",
    ),
    (
        r#"{"command":"Remove","path":""}"#,
        Code::MissingArgument,
        "remove requires path",
    ),
    (
        r#"{"command":"remove","path":"/body/p[1]","props":{"bold":true}}"#,
        Code::InvalidArgument,
        "this batch command does not accept the props field",
    ),
    (
        r#"{"command":"remove","to":"/body"}"#,
        Code::InvalidArgument,
        "this batch command does not accept the to field",
    ),
    // add
    (
        r#"{"command":"add","type":"paragraph"}"#,
        Code::MissingArgument,
        "add requires parent or path",
    ),
    (
        r#"{"command":"add","parent":"/body"}"#,
        Code::MissingArgument,
        "add requires type",
    ),
    (
        r#"{"command":"add","parent":"/body","index":0,"after":"/body/p[1]"}"#,
        Code::MissingArgument,
        "add requires type",
    ),
    (
        r#"{"command":"add","parent":"/body","path":"/body","type":"paragraph"}"#,
        Code::InvalidArgument,
        "add accepts either parent or path",
    ),
    (
        r#"{"command":"add","type":"paragraph","from":"/body/p[1]"}"#,
        Code::InvalidArgument,
        "add accepts either type or from",
    ),
    (
        r#"{"command":"add","from":"/body/p[1]"}"#,
        Code::UnsupportedCapability,
        "add-from copying is not integrated",
    ),
    (
        r#"{"command":"add","parent":"/body","type":"paragraph","index":0,"after":"/body/p[1]"}"#,
        Code::InvalidArgument,
        "only one of index, after or before is allowed",
    ),
    (
        r#"{"command":"add","parent":"/body","type":"paragraph","index":-1}"#,
        Code::InvalidArgument,
        "index must be nonnegative",
    ),
    (
        r#"{"command":"add","parent":"/body","type":"paragraph","to":"/body","from":"/body/p[1]"}"#,
        Code::InvalidArgument,
        "this batch command does not accept the to field",
    ),
    (
        r#"{"command":"add","parent":"/body","type":"table","props":{"text":"a\nb"},"index":-1}"#,
        Code::UnsupportedCapability,
        "OfficeCLI text controls are not integrated for this command target",
    ),
    // move
    (
        r#"{"command":"move","to":"/body"}"#,
        Code::MissingArgument,
        "move requires path",
    ),
    (
        r#"{"command":"move","props":{"bold":true}}"#,
        Code::UnsupportedCapability,
        "move-time property assignments are not integrated",
    ),
    (
        r#"{"command":"move","path":"/body/p[1]","type":"paragraph"}"#,
        Code::InvalidArgument,
        "this batch command does not accept the type field",
    ),
    (
        r#"{"command":"move","path":"/body/p[1]","to":"/body","after":"/body/p[2]"}"#,
        Code::UnsupportedCapability,
        "move to a parent combined with a relative anchor is not integrated",
    ),
    (
        r#"{"command":"move","path":"/body/p[1]","before":"/body/p[2]","after":"/body/p[2]"}"#,
        Code::InvalidArgument,
        "only one of index, after or before is allowed",
    ),
    (
        r#"{"command":"move","index":-1}"#,
        Code::MissingArgument,
        "move requires path",
    ),
    // swap
    (
        r#"{"command":"swap","path2":"/body/p[2]"}"#,
        Code::MissingArgument,
        "swap requires path",
    ),
    (
        r#"{"command":"swap","path":"/body/p[1]"}"#,
        Code::MissingArgument,
        "swap requires path2 or to",
    ),
    (
        r#"{"command":"swap","path2":"/body/p[2]","to":"/body/p[2]"}"#,
        Code::InvalidArgument,
        "swap accepts either path2 or to",
    ),
    (
        r#"{"command":"swap","path":"/body/p[1]","path2":"/body/p[2]","index":0}"#,
        Code::InvalidArgument,
        "this batch command does not accept the index field",
    ),
    // meta
    (
        r#"{"command":"meta","dumpVersion":2,"path":"/body"}"#,
        Code::InvalidArgument,
        "this batch command does not accept the path field",
    ),
    (
        r#"{"command":"meta"}"#,
        Code::UnsupportedCapability,
        "batch dump versions other than explicit v2 are not integrated",
    ),
    (
        r#"{"command":"Meta","dumpVersion":1}"#,
        Code::UnsupportedCapability,
        "batch dump versions other than explicit v2 are not integrated",
    ),
];

#[test]
fn malformed_commands_keep_their_refusal_on_every_route() {
    use litchi_ops::batch::{Options, Unsupported};

    const VALID: &str = r#"{"command":"set","path":"/body/p[2]/r[1]","props":{"bold":true}}"#;
    let file = open(false);
    let modes = [BatchMode::Atomic, BatchMode::BestEffort];
    let policies = [Unsupported::Refuse, Unsupported::Warn];
    for &(json, code, message) in MALFORMED {
        let check = |error: &litchi_ops::Error, index: usize, route: &str| {
            assert_eq!(error.code(), code, "{json} ({route})");
            assert_eq!(error.message(), message, "{json} ({route})");
            assert_eq!(error.item(), Some(index), "{json} ({route})");
            assert!(error.warnings().is_empty(), "{json} ({route})");
        };
        let single = format!("[{json}]");
        let item = items(&single).remove(0);
        let meta = item.command == litchi_ops::batch::Command::Meta;

        // A single command.
        for unsupported in policies {
            let options = Options::new().unsupported(unsupported);
            check(&file.apply_with(&item, &options).unwrap_err(), 0, "apply");
        }

        for mode in modes {
            for unsupported in policies {
                let options = Options::new().mode(mode).unsupported(unsupported);
                let route = format!("{mode:?}, {unsupported:?}");
                let best_effort = mode == BatchMode::BestEffort && !meta;

                // Alone, and after a valid command that an atomic batch still
                // holds in a pending native run.
                for (position, payload) in [single.clone(), format!("[{VALID},{json}]")]
                    .iter()
                    .enumerate()
                {
                    match file.batch_with(items(payload), &options) {
                        Err(error) => {
                            assert!(!best_effort, "{json} ({route}): aborted");
                            check(&error, position, &route);
                        },
                        Ok(commit) => {
                            assert!(best_effort, "{json} ({route}): continued");
                            let ItemResult::Failed(error) = &commit.value()[position] else {
                                panic!("{json} ({route}): expected an item failure");
                            };
                            check(error, position, &route);
                            assert_eq!(commit.diagnostics().changed(), position == 1);
                        },
                    }
                }

                // Before a valid command: best effort continues past it.
                match file.batch_with(items(&format!("[{json},{VALID}]")), &options) {
                    Err(error) => {
                        assert!(!best_effort, "{json} ({route}): aborted");
                        check(&error, 0, &route);
                    },
                    Ok(commit) => {
                        assert!(best_effort, "{json} ({route}): continued");
                        let ItemResult::Failed(error) = &commit.value()[0] else {
                            panic!("{json} ({route}): expected an item failure");
                        };
                        check(error, 0, &route);
                        assert!(applied(&commit.value()[1]).changed, "{json} ({route})");
                    },
                }
            }
        }
    }
    assert_eq!(file.to_bytes().unwrap(), bytes());
}

#[test]
fn a_blank_command_is_a_corrupt_batch_on_every_route() {
    let file = open(false);
    for command in ["", "  ", "\t"] {
        let mut item = BatchItem::new(command);
        item.path = Some("/body/p[1]".into());
        item.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("bold"), true));
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::CorruptBatch);
        assert_eq!(error.message(), "a batch item requires a command");
        assert_eq!(error.item(), Some(0));
        let error = file.batch([&item], BatchMode::Atomic).unwrap_err();
        assert_eq!(error.code(), Code::CorruptBatch);
        assert_eq!(error.item(), Some(0));
        let commit = file.batch([&item], BatchMode::BestEffort).unwrap();
        failed(&commit.value()[0], 0, Code::CorruptBatch);
    }
}

/// One item with an out-of-vocabulary or out-of-range wire value fails on
/// its own in a best-effort batch; the items around it still apply.
#[test]
fn best_effort_refuses_one_malformed_wire_value_per_item() {
    for bad in [
        r#"{"command":"move","path":"/body/p[1]","index":-1}"#,
        r#"{"command":"view","mode":"sideways"}"#,
        r#"{"command":"raw-set","part":"/word/document.xml","xpath":"//w:p","action":"explode"}"#,
        r#"{"command":"get","path":"/body","depth":-1}"#,
    ] {
        let file = open(false);
        let json = format!(
            r#"[{{"command":"set","path":"/body/p[1]/r[1]","props":{{"text":"staged"}}}},{bad},{{"command":"set","path":"/body/p[1]/r[1]","props":{{"bold":true}}}}]"#
        );
        let commit = file
            .batch(items(&json), BatchMode::BestEffort)
            .unwrap_or_else(|error| panic!("{bad}: {error}"));
        assert_eq!(commit.value().len(), 3, "{bad}");
        assert!(!matches!(commit.value()[0], ItemResult::Failed(_)), "{bad}");
        assert!(matches!(commit.value()[1], ItemResult::Failed(_)), "{bad}");
        assert!(!matches!(commit.value()[2], ItemResult::Failed(_)), "{bad}");
        assert_eq!(text(commit.file()), "staged", "{bad}");
    }
    // A dump version declaration governs the whole batch: it decodes, and
    // the batch is refused at that item rather than at decoding.
    let json = r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"text":"staged"}},{"command":"meta","dumpVersion":-1},{"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}}]"#;
    let error = open(false)
        .batch(items(json), BatchMode::BestEffort)
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
}

const TABLE_PATH: &str = "/body/tbl[1]";
const CELL_PATH: &str = "/body/tbl[1]/tr[1]/tc[2]";

fn layout_file(mode: SourceMode, cell_properties: &str) -> File {
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2160"/><w:gridCol w:w="2160"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc><w:tc>{cell_properties}<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r><w:r><w:t>Shown</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
    );
    let data = bytes_with_xml(&XML.replace("<w:sectPr/>", &table));
    litchi_ops::open_bytes_with(data, &OpenOptions::new().source_mode(mode)).unwrap()
}

fn layout_value(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

#[test]
fn paragraph_layout_and_mark_round_trip_independently_of_runs() {
    use litchi_ops::{Key, PropValue};
    let path = "/body/p[1]";
    let source = XML.replacen(
        "<w:p>",
        r#"<w:p><w:pPr><w:framePr w:wrap="around"/><w:jc w:val="center"/><w:sectPr/></w:pPr>"#,
        1,
    );
    let file = litchi_ops::open_bytes(bytes_with_xml(&source)).unwrap();
    let edited = file
        .set(
            path,
            props! {
                Key::wire("markRPr.size") => "12pt",
                Key::wire("markRPr.bold") => true,
                Key::wire("wordWrap") => false,
                Key::wire("tabstops") => "-180:clear,720,1440:decimal:dot",
                Key::wire("mirrorIndents") => true,
                Key::wire("suppressLineNumbers") => true,
                Key::wire("textAlignment") => "baseline",
            },
        )
        .unwrap();
    let saved = litchi_ops::open_bytes(edited.to_bytes().unwrap()).unwrap();
    let xml = main_document_xml(&saved);
    let mut rest = xml.as_str();
    for tag in [
        "framePr",
        "suppressLineNumbers",
        "tabs",
        "wordWrap",
        "mirrorIndents",
        "jc",
        "textAlignment",
        "rPr",
        "b",
        "sz",
        "sectPr",
    ] {
        rest = rest
            .split_once(&format!("<w:{tag}"))
            .unwrap_or_else(|| panic!("{tag} in {xml}"))
            .1;
    }
    assert_eq!(
        layout_value(&saved, path, "wordWrap").as_deref(),
        Some("false")
    );
    assert_eq!(
        layout_value(&saved, path, "markRPr.bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        layout_value(&saved, path, "tabs").as_deref(),
        Some("-180:clear, 720, 1440:decimal:dot")
    );
    assert!(layout_value(&saved, "/body/p[1]/r[1]", "bold").is_none());
    let cleared = saved
        .set(
            path,
            props! {
                Key::wire("markRPr.bold") => PropValue::Null,
                Key::wire("wordWrap") => PropValue::Null,
                Key::wire("tabs") => PropValue::Null,
            },
        )
        .unwrap();
    for key in ["tabs", "markRPr.bold", "wordWrap"] {
        assert!(layout_value(&cleared, path, key).is_none());
    }
    assert_eq!(
        layout_value(&cleared, path, "markRPr.size").as_deref(),
        Some("12pt")
    );
    for (key, value) in [
        ("tabs", "720,,1440"),
        ("tabs", "3000,720,720:center"),
        ("tabs", "31681"),
        ("tabs", "90:invalid"),
        ("tabs", "720:end:bad"),
        ("markRPr.kern", "-1"),
        ("markRPr.kern", "1639"),
        ("textAlignment", "left"),
    ] {
        let error = saved
            .set(
                path,
                props! {Key::wire("kinsoku")=>true,Key::wire(key)=>value},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key}");
    }
}

#[test]
fn clearing_the_last_mark_field_preserves_authored_paragraph_markup() {
    let commands = items(
        r#"[
        {"command":"set","path":"/body/p[1]","props":{"markRPr.bold":true,"markRPr.italic":false}},
        {"command":"set","path":"/body/p[1]","props":{"markRPr.bold":null,"markRPr.italic":null}}
    ]"#,
    );
    for original in [
        "",
        "<w:pPr></w:pPr>",
        "<w:pPr><w:keepLines/></w:pPr>",
        r#"<w:pPr><w:rPr><w:ins w:id="1" w:author="A"/><w:rPrChange w:id="2" w:author="B"><w:rPr/></w:rPrChange></w:rPr><w:sectPr/></w:pPr>"#,
        r#"<w:pPr><w:rPr><!--note--><x:flag xmlns:x="urn:test"/></w:rPr></w:pPr>"#,
    ] {
        let xml = XML.replacen("<w:p>", &format!("<w:p>{original}"), 1);
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = litchi_ops::open_bytes_with(
                bytes_with_xml(&xml),
                &OpenOptions::new().source_mode(mode),
            )
            .unwrap();
            let edited = file.batch(&commands, BatchMode::Atomic).unwrap();
            assert_eq!(main_document_xml(edited.file()), xml);
        }
    }
}

#[test]
fn clearing_an_authored_mark_keeps_its_paragraph_container() {
    use litchi_ops::{Key, PropValue};
    let xml = XML.replacen("<w:p>", "<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>", 1);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let cleared = file
        .set(
            "/body/p[1]",
            props! { Key::wire("markRPr.bold") => PropValue::Null },
        )
        .unwrap();
    assert_eq!(
        main_document_xml(&cleared),
        xml.replace("<w:rPr><w:b/></w:rPr>", "")
    );
}

#[test]
fn paragraph_tabs_are_unique_sorted_and_clearable() {
    use litchi_ops::Key;
    let path = "/body/p[1]";
    let commands = items(
        r#"[
        {"command":"set","path":"/body/p[1]","props":{"tabs":[]}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"tabs":[],"text":"third"}}
    ]"#,
    );
    for eager in [false, true] {
        let file = open(eager)
            .set(
                path,
                props! {
                    Key::wire("tabs") => "3000:decimal:dot,720,-180:clear",
                    Key::wire("markRPr.kern") => 1638,
                },
            )
            .unwrap();
        assert_eq!(
            layout_value(&file, path, "tabs").as_deref(),
            Some("-180:clear, 720, 3000:decimal:dot")
        );
        let error = file
            .set(
                path,
                props! {
                    Key::wire("TabStops") => "480", Key::wire("tabs") => "720",
                },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("tabs"));
        let error = file
            .add(
                "/body",
                NewNode::wire("paragraph")
                    .prop(Key::wire("tabs"), "720")
                    .prop(Key::wire("TabStops"), "1440"),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("tabs"));
        let cleared = file
            .batch(&commands, BatchMode::Atomic)
            .unwrap()
            .into_file();
        assert!(!main_document_xml(&cleared).contains("<w:tabs"));
        assert_eq!(
            layout_value(&cleared, path, "markRPr.kern").as_deref(),
            Some("1638")
        );
    }
}

#[test]
fn paragraph_dump_replays_an_empty_tab_list_as_removal() {
    let xml = XML.replacen("<w:p>", "<w:p><w:pPr><w:tabs/><w:keepNext/></w:pPr>", 1);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty());
    let json = serde_json::to_string(&dump).unwrap();
    assert!(json.contains(r#""tabs":[]"#));
    let copy = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .batch(items(&json), BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert!(!main_document_xml(&copy).contains("<w:tabs"));
    assert_eq!(
        layout_value(&copy, "/body/p[1]", "keepNext").as_deref(),
        Some("true")
    );
}

#[test]
fn paragraph_dump_replays_tab_descriptors_and_mark_fonts() {
    use litchi_ops::{Key, keys::mark_rpr, tokens};
    let source = open(false)
        .set(
            "/body/p[1]",
            props! {
                Key::wire("tabs") => "720:left,1440:end:dot",
                Key::wire("markRPr.font.latin") => "Georgia",
                Key::wire("markRPr.lang.ea") => "ja-JP",
                mark_rpr::HIGHLIGHT => tokens::Highlight::Yellow,
                mark_rpr::UNDERLINE => tokens::Underline::Double,
            },
        )
        .unwrap();
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let copy = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .batch(
            items(&serde_json::to_string(&dump).unwrap()),
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    assert_eq!(copy.dump().unwrap().items(), dump.items());
    assert_eq!(
        layout_value(&copy, "/body/p[1]", "markRPr.highlight").as_deref(),
        Some("yellow")
    );
    assert_eq!(
        layout_value(&copy, "/body/p[1]", "markRPr.underline").as_deref(),
        Some("double")
    );
    assert_eq!(
        layout_value(&copy, "/body/p[1]", "tabs").as_deref(),
        Some("720:left, 1440:end:dot")
    );
}

#[test]
fn table_layout_reopens_repeats_and_rejects_invalid_values() {
    use litchi_ops::Key;
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let source = layout_file(mode, "");
        for (path, key, value, bad) in [
            (TABLE_PATH, "align", "center", "both"),
            (TABLE_PATH, "layout", "fixed", "auto"),
            (TABLE_PATH, "padding.top", "-5", "1.5"),
            (TABLE_PATH, "padding.left", "40000", "1in"),
            (TABLE_PATH, "padding.bottom", "122", "9223372036854775808"),
            (TABLE_PATH, "padding.right", "123", "-9223372036854775809"),
            (CELL_PATH, "valign", "bottom", "right"),
            (CELL_PATH, "padding.top", "0", "1.5"),
            (CELL_PATH, "padding.left", "-5", "1in"),
            (CELL_PATH, "padding.bottom", "40000", "-9223372036854775809"),
            (CELL_PATH, "padding.right", "31680", "9223372036854775808"),
        ] {
            assert_eq!(layout_value(&source, path, key), None);
            let set = |file: &File, text: &str| file.set(path, props! {Key::wire(key) => text});
            let bytes = set(&source, value).unwrap().to_bytes().unwrap();
            let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
            assert_eq!(layout_value(&reopened, path, key).as_deref(), Some(value));
            assert_eq!(set(&reopened, value).unwrap().to_bytes().unwrap(), bytes);
            assert_eq!(
                set(&source, bad).unwrap_err().code(),
                Code::InvalidValue,
                "{key}"
            );
            if path == CELL_PATH {
                assert_eq!(
                    layout_value(&reopened, "/body/tbl[1]/tr[1]/tc[1]", key),
                    None
                );
            }
        }
    }
}

#[test]
fn table_layout_batch_transaction_and_inverse_agree() {
    use litchi_ops::Key;
    let commands = items(
        r#"[
        {"command":"set","path":"/body/tbl[1]","props":{"layout":"fixed","align":"center","padding.top":43,"padding.left":44,"padding.bottom":45,"padding.right":46}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"valign":"center","padding.top":51,"padding.left":52,"padding.bottom":53,"padding.right":54}}
    ]"#,
    );
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = layout_file(mode, "<w:tcPr/>");
        let expected = file
            .edit(|edit| {
                edit.set(
                    TABLE_PATH,
                    props! {
                        Key::wire("ALIGN")=>"right", Key::wire("align")=>"center", Key::wire("layout")=>"fixed",
                        Key::wire("padding.left")=>44, Key::wire("padding.right")=>46,
                        Key::wire("padding.top")=>43, Key::wire("padding.bottom")=>45
                    },
                )?;
                edit.set(
                    CELL_PATH,
                    props! {
                        Key::wire("valign")=>"center", Key::wire("padding.top")=>51,
                        Key::wire("padding.left")=>52, Key::wire("padding.right")=>54,
                        Key::wire("padding.bottom")=>53
                    },
                )?;
                Ok(())
            })
            .unwrap();
        for batch_mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(&commands, batch_mode).unwrap();
            assert!(commit.value().iter().all(|r| applied(r).changed));
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                expected.file().to_bytes().unwrap()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
            let repeated = commit.file().batch(&commands, batch_mode).unwrap();
            assert!(repeated.value().iter().all(|r| !applied(r).changed));
        }
    }
}

#[test]
fn table_layout_never_combines_replacement_text_or_commits_a_partial_update() {
    use litchi_ops::Key;
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = layout_file(
            mode,
            r#"<w:tcPr><w:vAlign w:val="top"><w:extLst/></w:vAlign></w:tcPr>"#,
        );
        let before = file.to_bytes().unwrap();
        for props in [
            props! {Key::wire("padding.top")=>32, Key::wire("text")=>"erase"},
            props! {Key::wire("padding.top")=>32, Key::wire("valign")=>"center"},
        ] {
            assert_eq!(
                file.set(CELL_PATH, props).unwrap_err().code(),
                Code::UnsupportedCapability
            );
        }
        let failed = file.edit(|edit| {
            edit.set(TABLE_PATH, props! {Key::wire("layout")=>"fixed"})?;
            edit.set(CELL_PATH, props! {Key::wire("valign")=>"center"})?;
            Ok(())
        });
        assert_eq!(failed.unwrap_err().code(), Code::UnsupportedCapability);
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

#[test]
fn table_layout_dump_replays_signed_padding_and_every_alignment() {
    use litchi_ops::Key;
    const TRANSITIONAL: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    for (ns, align, layout, valign) in [
        (TRANSITIONAL, "left", "fixed", "top"),
        (TRANSITIONAL, "right", "autofit", "center"),
        (STRICT, "center", "fixed", "both"),
        (STRICT, "start", "autofit", "bottom"),
        (STRICT, "end", "fixed", "center"),
    ] {
        let source = format!(
            r#"<w:document xmlns:w="{ns}"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2160"/><w:gridCol w:w="2160"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc><w:tc><w:p><w:r><w:t>Retained</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#
        );
        let mut file = litchi_ops::open_bytes(bytes_with_xml(&source)).unwrap();
        for (path, key, value, limit) in [
            (TABLE_PATH, "align", align, i64::MAX),
            (CELL_PATH, "valign", valign, i64::MIN),
        ] {
            file = file
                .set(
                    path,
                    props! {
                        Key::wire(key)=>value,
                        Key::wire("padding.top")=>-5,
                        Key::wire("padding.left")=>40000,
                        Key::wire("padding.bottom")=>123,
                        Key::wire("padding.right")=>limit
                    },
                )
                .unwrap();
        }
        file = file
            .set(TABLE_PATH, props! {Key::wire("layout")=>layout})
            .unwrap();
        let file = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
        let dump = file.dump().unwrap();
        assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
        let json = serde_json::to_string(&dump).unwrap();
        let blank = if ns == STRICT {
            let xml =
                format!(r#"<w:document xmlns:w="{ns}"><w:body><w:sectPr/></w:body></w:document>"#);
            litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap()
        } else {
            litchi_ops::create(litchi_core::FileFormat::Docx).unwrap()
        };
        let rebuilt = blank
            .batch(items(&json), BatchMode::Atomic)
            .unwrap()
            .into_file();
        let reopened = litchi_ops::open_bytes(rebuilt.to_bytes().unwrap()).unwrap();
        if ns == STRICT {
            let xml = main_document_xml(&reopened);
            assert!(xml.contains(r#"<w:tblW w:w="0pt" w:type="auto"/>"#));
            assert!(xml.contains(r#"<w:tcW w:w="234.00pt" w:type="dxa"/>"#));
            assert!(xml.contains(r#"<w:top w:w="-0.25pt" w:type="dxa"/>"#));
            assert!(xml.contains(r#"<w:start w:w="2000.00pt" w:type="dxa"/>"#));
            assert!(!xml.contains("<w:left") && !xml.contains("<w:right"));
        }
        assert_eq!(reopened.dump().unwrap().items(), dump.items());
        assert_eq!(reopened.text().unwrap(), file.text().unwrap());
        for (path, key, value, limit) in [
            (TABLE_PATH, "align", align, i64::MAX),
            (CELL_PATH, "valign", valign, i64::MIN),
        ] {
            for (name, expected) in [
                (key, value),
                ("padding.top", "-5"),
                ("padding.left", "40000"),
                ("padding.bottom", "123"),
                ("padding.right", &limit.to_string()),
            ] {
                assert_eq!(
                    layout_value(&reopened, path, name).as_deref(),
                    Some(expected),
                    "{ns} {path} {name}"
                );
            }
        }
        assert_eq!(
            layout_value(&reopened, TABLE_PATH, "layout").as_deref(),
            Some(layout)
        );
    }
}

#[test]
fn table_layout_dump_emits_only_direct_keys_in_registry_order() {
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let plain = layout_file(mode, "").dump().unwrap();
        for xml in [
            "<w:tcPr/>",
            r#"<w:tcPr><w:tcW w:w="2160" w:type="dxa"/></w:tcPr>"#,
            r#"<w:tcPr><w:tcW w:type="pct" w:w="50%"/><w:gridSpan w:val="2"/></w:tcPr>"#,
            r#"<w:tcPr xmlns:x="urn:foreign"><x:vAlign w:val="bottom"/><x:tcMar><w:top w:w="10"/></x:tcMar></w:tcPr>"#,
            r#"<w:tcPr><w:tcPrChange w:id="1" w:author="A"><w:tcPr><w:vAlign w:val="top"/></w:tcPr></w:tcPrChange></w:tcPr>"#,
        ] {
            let dump = layout_file(mode, xml).dump().unwrap();
            assert_eq!(dump.items(), plain.items(), "{xml}");
            assert!(dump.warnings().is_empty());
        }

        let source = layout_file(
            mode,
            r#"<w:tcPr xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tcW w:w="2160"/><q:tcMar><q:top q:w="-5"/><w:start w:w="17"/><w:bottom w:w="40000"/><w:end w:w="11"/></q:tcMar><q:vAlign q:val="center"/></w:tcPr>"#,
        );
        let dump = source.dump().unwrap();
        let layout = dump
            .items()
            .iter()
            .find(|item| item.path.as_deref() == Some(CELL_PATH))
            .unwrap();
        assert_eq!(
            serde_json::to_string(&layout.props).unwrap(),
            r#"{"valign":"center","padding.top":-5,"padding.bottom":40000,"padding.left":17,"padding.right":11}"#
        );
    }
}

#[test]
fn table_layout_dump_keeps_text_when_cell_format_is_unreadable() {
    for props in [
        r#"<w:tcPr><w:vAlign w:val="unknown"/></w:tcPr>"#,
        r#"<w:tcPr><w:tcW w:w="bad" w:type="dxa"/></w:tcPr>"#,
        r#"<w:tcPr><w:shd w:val="unknown"/></w:tcPr>"#,
        "<w:tcPr/><w:tcPr/>",
    ] {
        let source = layout_file(SourceMode::Auto, props);
        let dump = source.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.code() == Code::UnsupportedProperty && w.message().contains(CELL_PATH)),
            "{props}"
        );
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .into_file();
        assert_eq!(replay.text().unwrap(), source.text().unwrap());
    }
}

#[test]
fn docx_dump_checks_the_retained_source_on_each_call() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("table.docx");
    let file = layout_file(SourceMode::Auto, r#"<w:tcPr><w:tcW w:w="800"/></w:tcPr>"#);
    std::fs::write(&path, file.to_bytes().unwrap()).unwrap();
    let source = litchi_ops::open(&path).unwrap();
    assert_eq!(source.dump().unwrap().items(), file.dump().unwrap().items());
    std::fs::write(&path, b"changed source").unwrap();
    assert_eq!(source.dump().unwrap_err().code(), Code::IoError);
    assert_eq!(source.get(CELL_PATH).unwrap_err().code(), Code::IoError);
}

#[test]
fn table_layout_refusals_name_the_owner_and_unsafe_markup() {
    use litchi_ops::Key;
    for (path, before, table, cell, key, value, cause) in [
        (
            TABLE_PATH,
            r#"<x:tbl xmlns:x="urn:foreign"/>"#,
            "",
            "",
            "align",
            "center",
            "element on the layout path has a foreign",
        ),
        (
            TABLE_PATH,
            "",
            r#"<w:jc xmlns:v="urn:vendor" w:val="left" v:opaque="private"/>"#,
            "",
            "align",
            "center",
            "attribute has a foreign",
        ),
        (
            TABLE_PATH,
            "",
            r#"<w:jc val="left"/>"#,
            "",
            "align",
            "center",
            "attribute is unqualified",
        ),
        (
            CELL_PATH,
            "",
            "",
            r#"<w:tcMar><w:top xmlns:v="urn:vendor" w:w="100" v:x="private"/></w:tcMar>"#,
            "padding.top",
            "120",
            "attribute has a foreign",
        ),
        (
            CELL_PATH,
            "",
            "",
            r#"<w:vAlign w:val="center">private</w:vAlign>"#,
            "valign",
            "bottom",
            "text or nested markup",
        ),
        (
            CELL_PATH,
            "",
            "",
            "<w:vMerge/>",
            "valign",
            "bottom",
            "continues a horizontal or vertical merge",
        ),
    ] {
        let body = format!(
            "<w:body>{before}<w:tbl><w:tblPr>{table}</w:tblPr><w:tblGrid/><w:tr><w:tc><w:p/></w:tc><w:tc><w:tcPr>{cell}</w:tcPr><w:p/></w:tc></w:tr></w:tbl>"
        );
        let bytes = bytes_with_xml(&XML.replace("<w:body>", &body));
        let source = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let error = source
            .set(path, props! {Key::wire(key)=>value})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
        let owner = if path == TABLE_PATH {
            "table layout"
        } else {
            "cell layout"
        };
        let message = error.message();
        assert!(
            message.contains(owner) && message.contains(cause),
            "{message}"
        );
        assert!(!message.contains("paragraph") && !message.contains("private"));
        assert_eq!(source.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn table_layout_dimensions_and_alt_text_survive_save_and_two_replays() {
    use litchi_ops::Key;
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = layout_file(mode, "");
        let commands = items(
            r#"[
            {"command":"set","path":"/body/tbl[1]","props":{"width":"50.26%","cellSpacing":90,"indent":-125,"caption":"R&D <新>","description":"A \"quote\"","rowBandSize":3,"colBandSize":2,"layout":"fixed","padding.top":40}},
            {"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"textDirection":"tbRl","valign":"center"}}
        ]"#,
        );
        let saved = file
            .batch(&commands, BatchMode::Atomic)
            .unwrap()
            .into_file();
        let bytes = saved.to_bytes().unwrap();
        let mut reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let xml = main_document_xml(&reopened);
        assert!(xml.contains("<w:vanish/></w:rPr><w:t>Hidden</w:t>"));
        assert!(xml.contains("<w:t>Shown</w:t>"));
        assert_eq!(
            reopened
                .batch(&commands, BatchMode::Atomic)
                .unwrap()
                .into_file()
                .to_bytes()
                .unwrap(),
            bytes
        );
        for _ in 0..3 {
            for (key, value) in [
                ("width", "50.26%"),
                ("indent", "-125"),
                ("cellSpacing", "90"),
                ("caption", "R&D <新>"),
                ("description", "A \"quote\""),
                ("rowBandSize", "3"),
                ("colBandSize", "2"),
                ("layout", "fixed"),
                ("padding.top", "40"),
            ] {
                assert_eq!(
                    layout_value(&reopened, TABLE_PATH, key).as_deref(),
                    Some(value),
                    "{key}"
                );
            }
            assert_eq!(
                layout_value(&reopened, CELL_PATH, "textDirection").as_deref(),
                Some("tbRl")
            );
            let dump = reopened.dump().unwrap();
            let rebuilt = litchi_ops::create(litchi_core::FileFormat::Docx)
                .unwrap()
                .batch(
                    items(&serde_json::to_string(&dump).unwrap()),
                    BatchMode::Atomic,
                )
                .unwrap()
                .into_file();
            reopened = litchi_ops::open_bytes(rebuilt.to_bytes().unwrap()).unwrap();
        }
        for (input, expected) in [("3600dxa", "3600"), ("45.5%", "45.5%"), ("auto", "auto")] {
            let changed = saved
                .set(TABLE_PATH, props! {Key::wire("width")=>input})
                .unwrap();
            let reopened = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
            assert_eq!(
                layout_value(&reopened, TABLE_PATH, "width").as_deref(),
                Some(expected)
            );
        }
    }
}

#[test]
fn table_layout_rejects_inexact_values_and_conflicting_edits_atomically() {
    use litchi_ops::Key;
    let file = layout_file(SourceMode::Auto, "");
    let bytes = file.to_bytes().unwrap();
    for (key, value) in [
        ("width", "-1"),
        ("width", "nil"),
        ("caption", ""),
        ("description", ""),
        ("width", "50.01%"),
        ("width", "2.009%"),
        ("width", "9999999999999999999999999999%"),
        ("indent", "3%"),
        ("cellSpacing", "-1"),
        ("rowBandSize", "-1"),
        ("colBandSize", "4294967296"),
    ] {
        let err = file
            .set(
                TABLE_PATH,
                props! {Key::wire("padding.top")=>15, Key::wire(key)=>value},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue, "{key} {value}");
    }
    for key in ["caption", "description"] {
        assert!(
            file.set(TABLE_PATH, props! {Key::wire(key)=>"bad\u{0}text"})
                .is_err()
        );
    }
    assert!(
        file.set(CELL_PATH, props! {Key::wire("textDirection")=>"sideways"})
            .is_err()
    );
    assert!(
        file.set(
            CELL_PATH,
            props! {Key::wire("textDirection")=>"lrTb", Key::wire("text")=>"erase"}
        )
        .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn table_layout_ignores_neither_compatibility_branches_nor_fields() {
    use litchi_ops::Key;
    let table = r#"<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    for wrapped in [
        format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:test"><mc:Choice Requires="v">{table}</mc:Choice><mc:Fallback>{table}</mc:Fallback></mc:AlternateContent>"#
        ),
        format!("<w:sdt><w:sdtContent>{table}</w:sdtContent></w:sdt>"),
        format!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:fldChar w:fldCharType="separate"/></w:r></w:p>{table}<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
        ),
    ] {
        let xml = XML.replace("<w:sectPr/>", &wrapped);
        let bytes = bytes_with_xml(&xml);
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert!(
            file.set(TABLE_PATH, props! { Key::wire("width")=>"123" })
                .is_err(),
            "{wrapped}"
        );
        assert!(
            file.set(CELL_PATH, props! { Key::wire("textDirection")=>"tbRl" })
                .is_err(),
            "{wrapped}"
        );
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn cell_formatting_after_a_page_field_is_reversible() {
    let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGE </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let table = format!(
        "<w:tbl><w:tr><w:tc>{field}</w:tc><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
    );
    let bytes = bytes_with_xml(&XML.replace("<w:sectPr/>", &format!("{field}{table}")));
    let commands = items(
        r##"[{"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{"bold":true,"fill":"#112233","nowrap":true,"border.top":"single;8;FF0000","textDirection":"tbRl"}}]"##,
    );
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
    let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(main_document_xml(&saved).matches(field).count(), 2);
    for (key, value) in [
        ("bold", "true"),
        ("fill", "#112233"),
        ("nowrap", "true"),
        ("border.top", "single;8;FF0000;0"),
        ("textDirection", "tbRl"),
    ] {
        assert_eq!(
            layout_value(&saved, CELL_PATH, key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&saved)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn table_layout_refuses_escaped_ordinals_inside_skipped_wrappers() {
    use litchi_ops::Key;
    let ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/ma&#105;n";
    let cell = "<x:tc><x:p><x:r><x:t>First</x:t></x:r></x:p></x:tc>";
    let row = format!("<x:tr>{cell}</x:tr>");
    for (before_row, before_cell) in [(row.as_str(), ""), ("", cell)] {
        let wrap = |inner: &str| {
            if inner.is_empty() {
                String::new()
            } else {
                format!(r#"<w:fldSimple xmlns:x="{ns}" w:instr="TEST">{inner}</w:fldSimple>"#)
            }
        };
        let table = format!(
            "<w:tbl><w:tblPr/><w:tblGrid/>{}<w:tr>{}<w:tc><w:p/></w:tc></w:tr></w:tbl>",
            wrap(before_row),
            wrap(before_cell)
        );
        let bytes = bytes_with_xml(&XML.replace("<w:sectPr/>", &table));
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file =
                litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                    .unwrap();
            let err = file
                .set(
                    "/body/tbl[1]/tr[1]/tc[1]",
                    props! {Key::wire("textDirection")=>"tbRl"},
                )
                .unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedCapability);
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn table_layout_bounds_serialized_alternative_text_and_preserves_the_source() {
    use litchi_ops::Key;
    let source = layout_file(SourceMode::Auto, "");
    let at_limit = format!("{}中a", "\"".repeat(174_762));
    let over_limit = format!("{at_limit}!");
    for key in ["caption", "description"] {
        let set = |file: &File, value: &str| file.set(TABLE_PATH, props! {Key::wire(key) => value});
        let original = set(&source, "before").unwrap();
        for file in [&source, &original] {
            let before = file.to_bytes().unwrap();
            assert_eq!(
                set(file, &over_limit).unwrap_err().code(),
                Code::LimitExceeded
            );
            let accepted = set(file, &at_limit).unwrap();
            let saved = litchi_ops::open_bytes(accepted.to_bytes().unwrap()).unwrap();
            assert_eq!(
                layout_value(&saved, TABLE_PATH, key).unwrap().len(),
                at_limit.len()
            );
            assert!(saved.dump().unwrap().warnings().is_empty());
            assert_eq!(file.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn table_layout_bounds_the_compatibility_projection_of_tabs() {
    use litchi_ops::Key;
    let source = layout_file(SourceMode::Auto, "");
    let xml = main_document_xml(&source).replace(
        "<w:document ",
        r#"<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    );
    let source = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    let set = |caption: &str| source.set(TABLE_PATH, props! {Key::wire("caption") => caption});
    // A tab takes four bytes as written and five when re-escaped.
    let at_limit = format!("{}x", "\t".repeat(209_715));
    assert_eq!(
        set(&format!("{at_limit}x")).unwrap_err().code(),
        Code::LimitExceeded
    );
    let saved = litchi_ops::open_bytes(set(&at_limit).unwrap().to_bytes().unwrap()).unwrap();
    assert!(layout_value(&saved, TABLE_PATH, "caption").as_deref() == Some(at_limit.as_str()));
    // Three tabs and a greater-than sign take sixteen bytes in both forms.
    assert!(set(&"\t\t\t>".repeat(65_536)).is_ok());
}

#[test]
fn table_layout_dump_warns_only_for_the_unwritable_alternative_text() {
    let quotes = "\"".repeat(174_763);
    let table = format!(
        r#"<w:tbl><w:tblPr><w:tblCaption w:val='{quotes}'/><w:tblDescription w:val="keep"/></w:tblPr><w:tblGrid/><w:tr><w:tc><w:p><w:r><w:t>Retained</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
    );
    let source =
        litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", &table))).unwrap();
    let dump = source.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    assert_eq!(dump.warnings()[0].code(), Code::UnsupportedProperty);
    assert_eq!(dump.warnings()[0].property_wire(), Some("caption"));
    let copy = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    let saved = litchi_ops::open_bytes(copy.to_bytes().unwrap()).unwrap();
    assert_eq!(layout_value(&saved, TABLE_PATH, "caption"), None);
    assert_eq!(
        layout_value(&saved, TABLE_PATH, "description").as_deref(),
        Some("keep")
    );
    assert_eq!(source.text().unwrap(), saved.text().unwrap());
}

#[test]
fn table_layout_accepts_insignificant_percentage_zeros_without_rounding() {
    use litchi_ops::Key;
    let source = layout_file(SourceMode::Auto, "");
    let set = |width: &str| source.set(TABLE_PATH, props! {Key::wire("width") => width});
    for (padded, canonical) in [
        ("50.020%", "50.02%"),
        ("12.500%", "12.5%"),
        ("1.000000%", "1%"),
        ("0.000%", "0%"),
    ] {
        let edited = set(padded).unwrap();
        assert_eq!(
            edited.to_bytes().unwrap(),
            set(canonical).unwrap().to_bytes().unwrap()
        );
        assert_eq!(
            layout_value(&edited, TABLE_PATH, "width").as_deref(),
            Some(canonical)
        );
    }
    for invalid in ["50.010%", "50.02001%", "50.%", "50.0.0%"] {
        assert_eq!(set(invalid).unwrap_err().code(), Code::InvalidValue);
    }
}

#[test]
fn block_attributes_use_the_destination_document_for_tab_expansion() {
    use litchi_ops::Key;
    let run = "/body/p[1]/r[1]";
    let value = "x".repeat(1_048_571) + "\tZ";
    let table = layout_file(SourceMode::Auto, "");
    for (path, key) in [
        (run, "font.ascii"),
        (run, "lang.latin"),
        (TABLE_PATH, "caption"),
    ] {
        let changed = table
            .set(path, props! {Key::wire(key) => value.as_str()})
            .unwrap();
        let saved = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
        assert!(layout_value(&saved, path, key).as_deref() == Some(value.as_str()));
        let bold = saved.set(run, props! {Key::wire("bold")=>true}).unwrap();
        assert!(layout_value(&bold, path, key).as_deref() == Some(value.as_str()));
        let projected = main_document_xml(&table).replace("<w:document ", r#"<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#);
        let source = litchi_ops::open_bytes(bytes_with_xml(&projected)).unwrap();
        assert_eq!(
            source
                .set(path, props! {Key::wire(key) => value.as_str()})
                .unwrap_err()
                .code(),
            Code::LimitExceeded
        );
    }
}

#[test]
fn block_attributes_do_not_restrict_style_and_numbering_parts() {
    use litchi_ops::Key;
    let original = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    let before = original.to_bytes().unwrap();
    for (path, key) in [
        ("/styles/Normal", "font.ascii"),
        ("/styles/Normal", "lang.latin"),
        ("/numbering/abstractNum[1]/level[1]", "font"),
    ] {
        let value = "a".repeat(1_048_577);
        let commit = original
            .edit(|edit| {
                edit.set(path, props! {Key::wire(key) => value.as_str()})?;
                Ok(())
            })
            .unwrap();
        let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        assert!(
            layout_value(&saved, path, key).as_deref() == Some(value.as_str()),
            "{path} {key}"
        );
        let added = saved
            .add(
                "/body",
                NewNode::wire("paragraph").prop(Key::wire("text"), "Next"),
            )
            .unwrap();
        let updated = litchi_ops::open_bytes(added.file.to_bytes().unwrap()).unwrap();
        assert!(layout_value(&updated, path, key).as_deref() == Some(value.as_str()));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn block_attributes_dump_warns_by_run_key_and_keeps_other_properties() {
    let quotes = "\"".repeat(174_763);
    for (markup, key) in [
        ("rFonts w:ascii", "font.ascii"),
        ("rFonts w:hAnsi", "font.hAnsi"),
        ("rFonts w:eastAsia", "font.ea"),
        ("rFonts w:cs", "font.cs"),
        ("lang w:val", "lang.latin"),
        ("lang w:eastAsia", "lang.ea"),
        ("lang w:bidi", "lang.cs"),
    ] {
        let xml = XML.replace(
            "<w:t>FIRST_PRIVATE",
            &format!("<w:rPr><w:{markup}='{quotes}'/><w:b/></w:rPr><w:t>FIRST_PRIVATE"),
        );
        let source = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        let dump = source.dump().unwrap();
        assert_eq!(dump.warnings().len(), 1, "{key}");
        assert_eq!(dump.warnings()[0].property_wire(), Some(key));
        let copy = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .into_file();
        let saved = litchi_ops::open_bytes(copy.to_bytes().unwrap()).unwrap();
        let path = "/body/p[1]/r[1]";
        assert!(layout_value(&saved, path, key).is_none());
        assert_eq!(layout_value(&saved, path, "bold").as_deref(), Some("true"));
        assert_eq!(source.text().unwrap(), saved.text().unwrap());
    }
}

#[test]
fn block_attributes_dump_table_style_limit_is_in_utf8_bytes() {
    for (style, allowed) in [("é".repeat(126) + "x", true), ("é".repeat(127), false)] {
        let table = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="{style}"/></w:tblPr><w:tblGrid/><w:tr><w:tc><w:p><w:r><w:t>Keep</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#
        );
        let source =
            litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", &table))).unwrap();
        let dump = source.dump().unwrap();
        assert_eq!(dump.warnings().is_empty(), allowed);
        if !allowed {
            assert_eq!(dump.warnings().len(), 1);
            assert_eq!(dump.warnings()[0].property_wire(), Some("style"));
        }
        let copy = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .into_file();
        let saved = litchi_ops::open_bytes(copy.to_bytes().unwrap()).unwrap();
        assert_eq!(
            layout_value(&saved, TABLE_PATH, "style").as_deref(),
            allowed.then_some(style.as_str())
        );
        assert_eq!(source.text().unwrap(), saved.text().unwrap());
    }
}

#[test]
fn block_attributes_refuse_unreadable_link_picture_and_simple_field_edits() {
    use litchi_ops::Key;
    const IMAGE: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
    let quotes = "\"".repeat(174_763);
    let source = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph").prop(Key::wire("text"), "Keep"),
        )
        .unwrap()
        .file;
    for (kind, key) in [
        ("picture", "name"),
        ("picture", "alt"),
        ("hyperlink", "tooltip"),
    ] {
        let node = if kind == "picture" {
            NewNode::wire(kind).prop(Key::wire("src"), IMAGE)
        } else {
            NewNode::wire(kind)
                .prop(Key::wire("url"), "https://example.test/")
                .prop(Key::wire("text"), "site")
        };
        let add = |value: &str| {
            source.add(
                "/body/p[1]",
                node.clone().prop(Key::wire(key), value.to_owned()),
            )
        };
        assert_eq!(add(&quotes).err().unwrap().code(), Code::LimitExceeded);
        let original = add("old").unwrap().file;
        let path = format!("/body/p[1]/{kind}[1]");
        let error = original
            .set(path.as_str(), props! {Key::wire(key)=>quotes.as_str()})
            .unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        assert_eq!(layout_value(&original, &path, key).as_deref(), Some("old"));
    }
    let field = r#"<w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>"#;
    let xml = XML.replace("<w:sectPr/>", field);
    let source = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    assert_eq!(
        source
            .set(
                "/field[1]",
                props! {Key::wire("instruction")=>format!("REF {quotes}")}
            )
            .unwrap_err()
            .code(),
        Code::LimitExceeded
    );
    assert_eq!(main_document_xml(&source), xml);
}

#[test]
fn block_attributes_follow_changes_to_the_compatibility_trigger() {
    use litchi_ops::Key;
    let uri = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    let text = "x".repeat(1_048_571) + "\tZ";
    let source = layout_file(SourceMode::Auto, "");
    // The reader looks for the literal URI anywhere in the part. Removing
    // its only occurrence makes the physical tab spelling authoritative.
    let caption =
        |file: &File, value: &str| file.set(TABLE_PATH, props! {Key::wire("caption") => value});
    let first = caption(&source, uri).unwrap();
    let saved =
        litchi_ops::open_bytes(caption(&first, &text).unwrap().to_bytes().unwrap()).unwrap();
    assert!(layout_value(&saved, TABLE_PATH, "caption").as_deref() == Some(text.as_str()));

    // Adding the URI must not invalidate an earlier, unrelated attribute.
    let run = "/body/p[1]/r[1]";
    let first = source
        .set(run, props! {Key::wire("font.ascii") => text.as_str()})
        .unwrap();
    assert_eq!(
        caption(&first, uri).unwrap_err().code(),
        Code::LimitExceeded
    );
    assert!(layout_value(&first, run, "font.ascii").as_deref() == Some(text.as_str()));
}

const COMPATIBILITY_URI: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

#[test]
fn block_attributes_recheck_the_entire_body_when_the_last_uri_is_removed() {
    use litchi_ops::Key;
    let font = ">".repeat(262_145);
    let run = "/body/p[1]/r[1]";
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = layout_file(mode, "");
        let prepared = file
            .set(
                TABLE_PATH,
                props! {Key::wire("caption") => COMPATIBILITY_URI},
            )
            .unwrap()
            .set(run, props! {Key::wire("font.ascii") => font.as_str()})
            .unwrap();
        let before = prepared.to_bytes().unwrap();
        let reopened =
            litchi_ops::open_bytes_with(before.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        assert!(layout_value(&reopened, run, "font.ascii").as_deref() == Some(font.as_str()));
        let err = reopened
            .set(TABLE_PATH, props! {Key::wire("caption") => "Done"})
            .unwrap_err();
        assert_eq!(err.code(), Code::LimitExceeded);
        let commands = serde_json::json!([
            {"command":"set","path":TABLE_PATH,"props":{"caption":COMPATIBILITY_URI}},
            {"command":"set","path":run,"props":{"font.ascii":font}},
            {"command":"set","path":TABLE_PATH,"props":{"caption":"Done"}}
        ])
        .to_string();
        assert_eq!(
            file.batch(items(&commands), BatchMode::Atomic)
                .unwrap_err()
                .code(),
            Code::LimitExceeded
        );
        assert_eq!(before, reopened.to_bytes().unwrap());
    }
}

#[test]
fn block_attributes_recheck_plain_text_cell_and_deferred_paragraph_edits() {
    use litchi_ops::Key;
    let tab = "x".repeat(1_048_571) + "\tZ";
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = layout_file(mode, "")
            .set(
                TABLE_PATH,
                props! {Key::wire("description") => tab.as_str()},
            )
            .unwrap();
        let before = file.to_bytes().unwrap();
        let file =
            litchi_ops::open_bytes_with(before.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        assert!(layout_value(&file, TABLE_PATH, "description").as_deref() == Some(tab.as_str()));
        for path in ["/body/p[2]", "/body/p[2]/r[1]", "/body/tbl[1]/tr[1]/tc[1]"] {
            let err = file
                .set(path, props! {Key::wire("text") => COMPATIBILITY_URI})
                .unwrap_err();
            assert_eq!(err.code(), Code::LimitExceeded, "{path}");
            let commands = serde_json::json!([
                {"command":"set","path":"/body/p[1]","props":{"text":"prefix"}},
                {"command":"set","path":path,"props":{"text":COMPATIBILITY_URI}}
            ])
            .to_string();
            assert_eq!(
                file.batch(items(&commands), BatchMode::Atomic)
                    .unwrap_err()
                    .code(),
                Code::LimitExceeded
            );
        }
        assert_eq!(before, file.to_bytes().unwrap());
    }
}

#[test]
fn block_attributes_check_added_and_replaced_header_and_footer_stories() {
    use litchi_ops::Key;
    let blank = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    let oversized = "x".repeat(1_048_577);
    for kind in ["header", "footer"] {
        let add = |font: &str| {
            blank.add(
                "/",
                NewNode::wire(kind)
                    .prop(Key::wire("text"), "Page")
                    .prop(Key::wire("font"), font.to_owned()),
            )
        };
        assert_eq!(add(&oversized).err().unwrap().code(), Code::LimitExceeded);
        let source = add("Before").unwrap().file;
        let path = format!("/{kind}[1]");
        let error = source
            .set(
                path.as_str(),
                props! {Key::wire("font")=>oversized.as_str()},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        let run = format!("{path}/p[1]/r[1]");
        assert_eq!(
            layout_value(&source, &run, "font.latin").as_deref(),
            Some("Before")
        );
    }
}

fn story_group_file(kind: &str, bom: bool, shared: bool) -> File {
    let xml = XML.replace("<w:sectPr/>", &format!(
        r#"<w:sectPr><w:{kind}Reference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:type="default" r:id="rId1"/></w:sectPr>"#
    ));
    let stem = if kind == "header" { "hdr" } else { "ftr" };
    let marker = if bom { "\u{feff}" } else { "" };
    let story = format!(
        r#"{marker}<w:{stem} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Keep</w:t></w:r></w:p></w:{stem}>"#
    );
    let relation = format!(
        r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{kind}1.xml"/>"#
    );
    let other = if shared {
        relation.replace("rId1", "rId2")
    } else {
        String::new()
    };
    let rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relation}{other}</Relationships>"#
    );
    let mut input = zip::ZipArchive::new(Cursor::new(bytes_with_xml(&xml))).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        writer
            .raw_copy_file(input.by_index(index).unwrap())
            .unwrap();
    }
    for (name, data) in [
        ("word/_rels/document.xml.rels".to_owned(), rels),
        (format!("word/{kind}1.xml"), story),
    ] {
        writer
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        writer.write_all(data.as_bytes()).unwrap();
    }
    litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn story_group_checks_only_the_final_payload_and_replays_both_endpoints() {
    for (kind, bom, shared) in [
        ("header", false, false),
        ("footer", false, false),
        ("header", true, false),
        ("header", false, true),
    ] {
        let file = story_group_file(kind, bom, shared);
        let original = file.to_bytes().unwrap();
        let path = format!("/{kind}[1]");
        let run = format!("{path}/p[1]/r[1]");
        let commands = serde_json::json!([
            {"command":"set","path":path,"props":{"font":"z".repeat(1_048_577)}},
            {"command":"set","path":"/body/p[1]","props":{"align":"center"}},
            {"command":"set","path":path,"props":{"font":"Arial"}}
        ])
        .to_string();
        let commands = items(&commands);
        for count in [1, 2] {
            let error = file
                .batch(&commands[..count], BatchMode::Atomic)
                .unwrap_err();
            assert_eq!(error.code(), Code::LimitExceeded);
            assert_eq!(error.item(), Some(0));
            assert_eq!(file.to_bytes().unwrap(), original);
        }
        let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let saved = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            layout_value(&saved, &run, "font.latin").as_deref(),
            Some("Arial")
        );
        let undone = commit.patch().inverse().apply(&saved).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), original);
        assert_eq!(
            commit.patch().apply(&undone).unwrap().to_bytes().unwrap(),
            bytes
        );
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn story_group_closure_and_best_effort_have_distinct_validation_boundaries() {
    use litchi_ops::Key;
    let file = story_group_file("footer", false, false);
    let font = "x".repeat(1_048_577);
    let path = "/footer[1]";
    let commit = file
        .edit(|edit| {
            edit.set(path, props! {Key::wire("font") => font.as_str()})?;
            edit.set(path, props! {Key::wire("font") => "Arial"})
        })
        .unwrap();
    let run = "/footer[1]/p[1]/r[1]";
    assert_eq!(
        layout_value(commit.file(), run, "font.latin").as_deref(),
        Some("Arial")
    );
    assert_eq!(
        commit
            .file()
            .set(path, props! {Key::wire("font") => font.as_str()})
            .unwrap_err()
            .code(),
        Code::LimitExceeded
    );
    let commands = serde_json::json!([
        {"command":"set","path":path,"props":{"font":font}},
        {"command":"set","path":path,"props":{"font":"Arial"}}
    ])
    .to_string();
    // A resource limit is fatal even in best-effort mode. Each item
    // publishes independently, so the correction cannot rescue the first.
    let error = file
        .batch(items(&commands), BatchMode::BestEffort)
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
    assert_eq!(error.item(), Some(0));
    assert_eq!(layout_value(&file, run, "font.latin"), None);
}

#[test]
fn story_group_metadata_retains_snapshot_charge_and_validates_the_last_story() {
    for eager in [false, true] {
        let file = open(eager);
        let meta = items(r#"[{"command":"set","path":"/metadata","props":{"title":"New title"}}]"#);
        let ordinary = file.batch(&meta, BatchMode::BestEffort).unwrap();
        let grouped = file.batch(&meta, BatchMode::Atomic).unwrap();
        assert_eq!(ordinary.diagnostics(), grouped.diagnostics());
        assert_eq!(
            ordinary.file().to_bytes().unwrap(),
            grouped.file().to_bytes().unwrap()
        );
        assert_eq!(
            grouped
                .patch()
                .inverse()
                .apply(grouped.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );
        let charge = grouped.diagnostics().snapshot_bytes();
        assert_eq!(charge, 2 * XML.len());
        let limits = SemanticLimits::builder()
            .max_snapshot_bytes(charge - 1)
            .unwrap()
            .build()
            .unwrap();
        let error = file
            .batch_with_options(
                &meta,
                BatchMode::Atomic,
                litchi_ops::EditOptions::new().semantic_limits(limits),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        assert_eq!(file.to_bytes().unwrap(), bytes());
    }

    let file = story_group_file("header", true, true);
    let original = file.to_bytes().unwrap();
    let commands = serde_json::json!([
        {"command":"set","path":"/header[1]","props":{"font":"x".repeat(1_048_577)}},
        {"command":"set","path":"/metadata","props":{"title":"New title"}},
        {"command":"set","path":"/header[1]","props":{"font":"Arial"}}
    ])
    .to_string();
    let commands = items(&commands);
    let error = file.batch(&commands[..2], BatchMode::Atomic).unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
    assert_eq!(error.item(), Some(0));
    assert_eq!(file.to_bytes().unwrap(), original);
    let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
    let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        layout_value(&saved, "/header[1]/p[1]/r[1]", "font.latin").as_deref(),
        Some("Arial")
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&saved)
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
}

#[test]
fn mixed_root_set_is_one_reversible_step_and_failed_groups_publish_nothing() {
    use litchi_ops::batch::{Options, Unsupported};

    let input = items(
        r#"[
        {"command":"set","path":"/","props":{"title":"Sample","docDefaults.bold":true,"updateFields":true}},
        {"command":"set","path":"/","props":{"title":"Rejected","docDefaults.alignment":"sideways","updateFields":false}},
        {"command":"set","path":"/","props":{"title":"Rejected","docDefaults.bold":false,"compatibility.mode":"13"}},
        {"command":"set","path":"/","props":{"created":"invalid","docDefaults.bold":false,"updateFields":false}},
        {"command":"set","path":"/","props":{"docDefaults.bold":false,"contentType":"unsupported","updateFields":false}}
    ]"#,
    );
    let unknown = items(
        r#"[{"command":"set","path":"/","props":{"title":"Sample","unknownOption":true,"docDefaults.bold":true,"updateFields":true}}]"#,
    );
    for eager in [false, true] {
        let file = open(eager);
        for invalid in &input[1..] {
            let error = file
                .batch([&input[0], invalid], BatchMode::Atomic)
                .unwrap_err();
            assert_eq!(error.item(), Some(1));
            assert_eq!(file.to_bytes().unwrap(), bytes());
        }
        let commit = file.batch(&input, BatchMode::BestEffort).unwrap();
        assert_eq!(commit.diagnostics().operations(), 1);
        assert_eq!(commit.diagnostics().commits(), 1);
        assert!(applied(&commit.value()[0]).changed);
        for i in 1..=3 {
            failed(&commit.value()[i], i, Code::InvalidValue);
        }
        failed(&commit.value()[4], 4, Code::UnsupportedProperty);
        let replay = commit.patch().apply(&file).unwrap();
        for (key, value) in [
            ("title", "Sample"),
            ("docDefaults.bold", "true"),
            ("updateFields", "true"),
        ] {
            assert_eq!(layout_value(&replay, "/", key).as_deref(), Some(value));
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&replay)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes()
        );

        let warn = Options::new().unsupported(Unsupported::Warn);
        let warned = file.apply_with(&unknown[0], &warn).unwrap();
        let warnings = &warned.value().warnings;
        assert_eq!(warnings.len(), 1);
        assert_eq!(warnings[0].property_wire(), Some("unknownOption"));
        assert_eq!(warnings[0].code(), Code::UnsupportedProperty);
        assert_eq!(warned.diagnostics().commits(), 1);
        assert_eq!(
            warned.file().to_bytes().unwrap(),
            replay.to_bytes().unwrap()
        );
    }
}

#[test]
fn cjk_flags_and_paragraph_defaults_share_one_styles_edit() {
    let input = items(
        r#"[{"command":"set","path":"/","props":{"kinsoku":true,"docDefaults.alignment":"center","autoSpaceDE":false,"docDefaults.bold":true,"overflowPunct":true,"autoSpaceDN":false}}]"#,
    );
    for eager in [false, true] {
        let file = open(eager);
        let commit = file.apply(&input[0]).unwrap();
        assert_eq!(commit.diagnostics().leaf_operations(), 1);
        let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        assert_eq!(
            layout_value(&saved, "/", "docDefaults.alignment").as_deref(),
            Some("center")
        );
        assert_eq!(
            layout_value(&saved, "/", "docDefaults.bold").as_deref(),
            Some("true")
        );
        assert!(saved.apply(&input[0]).unwrap().patch().is_noop());
    }
}

#[test]
fn document_defaults_create_a_reversible_styles_part() {
    let input = items(
        r#"[
        {"command":"set","path":"/","props":{"docDefaults.spaceAfter":"6pt"}},
        {"command":"set","path":"/","props":{"docDefaults.bold":false,"title":"Sample"}}
    ]"#,
    );
    for eager in [false, true] {
        let file = open(eager);
        let commit = file.batch(&input, BatchMode::Atomic).unwrap();
        let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        let root = saved.get("/").unwrap();
        for (key, value) in [
            ("title", "Sample"),
            ("docDefaults.spaceAfter", "6pt"),
            ("docDefaults.bold", "false"),
        ] {
            let prop = root
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .unwrap();
            assert_eq!(prop.to_string(), value, "{key}");
        }
        let original = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(original.to_bytes().unwrap(), bytes());
    }
}

#[test]
fn cell_edges_fill_and_flags_round_trip_without_changing_other_cells() {
    use litchi_ops::{Key, PropValue};
    let history =
        r#"<w:tcPrChange w:id="1" w:author="A"><w:tcPr><w:noWrap/></w:tcPr></w:tcPrChange>"#;
    let extra = r#"<w:insideV w:val="dotted"/><q:ext xmlns:q="urn:extra"/>"#;
    let tc_pr = format!(
        r#"<w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:tcBorders>{extra}</w:tcBorders><w:shd w:val="pct10" w:color="332211"/><w:vAlign w:val="center"/>{history}</w:tcPr>"#
    );
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = layout_file(mode, &tc_pr);
        let bytes = file.to_bytes().unwrap();
        let commands = items(
            r##"[{"command":"set","path":"/body/tbl[1]/tr[1]/tc[2]","props":{
            "border.all":"single;8;FF0000","border.tl2br":"double;6;00FF00",
            "border.tr2bl":"dotted;4;0000FF","fill":"#112233","nowrap":true,"tcFitText":true,"hideMark":true
        }}]"##,
        );
        let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
        let saved = commit.file().to_bytes().unwrap();
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let file = litchi_ops::open_bytes(saved.clone()).unwrap();
        let xml = main_document_xml(&file);
        assert!(xml.contains("<w:tc><w:p/></w:tc>"));
        assert!(
            xml.contains(r#"<w:insideV w:val="dotted"/>"#)
                && xml.contains(r#"<q:ext xmlns:q="urn:extra"/>"#),
            "{xml}"
        );
        assert!(xml.contains(history));
        let mut rest = xml.as_str();
        for name in [
            "tcW",
            "top",
            "left",
            "bottom",
            "right",
            "insideV",
            "tl2br",
            "tr2bl",
            "shd",
            "noWrap",
            "tcFitText",
            "vAlign",
            "hideMark",
            "tcPrChange",
        ] {
            rest = rest
                .split_once(&format!("<w:{name}"))
                .unwrap_or_else(|| panic!("{name} in {xml}"))
                .1;
        }
        for side in ["top", "bottom", "left", "right", "all"] {
            assert_eq!(
                layout_value(&file, CELL_PATH, &format!("border.{side}")).unwrap(),
                "single;8;FF0000;0"
            );
        }
        assert_eq!(layout_value(&file, CELL_PATH, "fill").unwrap(), "#112233");
        assert_eq!(
            file.batch(&commands, BatchMode::Atomic)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            saved
        );
        let cleared = file.set(CELL_PATH,props!{
            Key::wire("border.left") => PropValue::Null, Key::wire("fill") => PropValue::Null,
            Key::wire("nowrap") => PropValue::Null, Key::wire("tcFitText") => false
        }).unwrap();
        for key in ["border.left", "border.all", "fill", "nowrap"] {
            assert!(layout_value(&cleared, CELL_PATH, key).is_none());
        }
        let xml = main_document_xml(&cleared);
        assert!(xml.contains(r#"<w:shd w:val="pct10" w:color="332211"/>"#));
        assert!(
            xml.contains(r#"<q:ext xmlns:q="urn:extra"/>"#)
                && xml.contains(history)
                && xml.contains("<w:tr2bl")
        );
        assert_eq!(
            layout_value(&cleared, CELL_PATH, "tcFitText").unwrap(),
            "false"
        );
    }
}

#[test]
fn cell_span_changes_only_in_free_trailing_grid_columns() {
    use litchi_ops::{Key, PropValue};
    let src = layout_file(SourceMode::Auto, "");
    let span = props! { Key::wire("colspan") => 2 };
    assert!(src.set(CELL_PATH, span.clone()).is_err());
    let xml =
        main_document_xml(&src).replace("</w:tblGrid>", r#"<w:gridCol w:w="1000"/></w:tblGrid>"#);
    let file = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
    assert!(file.set("/body/tbl[1]/tr[1]/tc[1]", span.clone()).is_err());
    let wide = file.set(CELL_PATH, span).unwrap();
    assert_eq!(layout_value(&wide, CELL_PATH, "colspan").unwrap(), "2");
    assert_eq!(
        main_document_xml(&wide).replace(r#"<w:tcPr><w:gridSpan w:val="2"/></w:tcPr>"#, ""),
        xml
    );
    let cleared = wide
        .set(
            CELL_PATH,
            props! { Key::wire("colspan") => PropValue::Null },
        )
        .unwrap();
    assert!(layout_value(&cleared, CELL_PATH, "colspan").is_none());
}

#[test]
fn cell_clear_keeps_unrelated_markup() {
    use litchi_ops::{Key, PropValue};
    let file = layout_file(
        SourceMode::Auto,
        r#"<w:tcPr><w:tcBorders><w:top w:val="single"><v:extra xmlns:v="urn:vendor"/></w:top></w:tcBorders><w:shd w:val="clear"/></w:tcPr><w:p><w:r><w:t>fitText</w:t></w:r></w:p>"#,
    );
    let bytes = file.to_bytes().unwrap();
    for key in ["fitText", "fill"] {
        let cleared = file
            .set(CELL_PATH, props! { Key::wire(key) => PropValue::Null })
            .unwrap();
        assert_eq!(cleared.to_bytes().unwrap(), bytes, "{key}");
    }
    // A side containing an unmodelled extension cannot be deleted safely.
    assert!(
        file.set(
            CELL_PATH,
            props! { Key::wire("border.top") => PropValue::Null }
        )
        .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn cell_shortcuts_respect_paragraph_and_run_boundaries() {
    use litchi_ops::{Key, PropValue};
    let nested = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
    let body = format!(
        r#"<w:tcPr><w:tcW w:w="2040" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><w:hyperlink w:anchor="a"><w:r><w:t>B</w:t></w:r></w:hyperlink></w:p>{nested}"#
    );
    let original = layout_file(SourceMode::Auto, &body);
    assert_eq!(layout_value(&original, CELL_PATH, "bold"), None);
    let file=original.set(CELL_PATH,props!{
        Key::wire("textDirection")=>"tbRl", Key::wire("align")=>"center", Key::wire("direction")=>"rtl", Key::wire("fitText")=>true,
        Key::wire("font")=>"A & B", Key::wire("size")=>"10.5pt", Key::wire("bold")=>true,
        Key::wire("italic")=>true, Key::wire("underline")=>"double", Key::wire("strike")=>true,
        Key::wire("color")=>"#AABBCC", Key::wire("highlight")=>"yellow",Key::wire("fill")=>"#113355"
    }).unwrap();
    let file = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    let xml = main_document_xml(&file);
    assert!(xml.contains(nested));
    assert_eq!(xml.matches("<w:rtl").count(), 6);
    assert_eq!(xml.matches(r#"<w:fitText w:val="2040"/>"#).count(), 4);
    for (key, expected) in [
        ("align", "center"),
        ("direction", "rtl"),
        ("size", "10.5pt"),
        ("bold", "true"),
        ("italic", "true"),
        ("font", "A & B"),
        ("underline", "double"),
        ("color", "#AABBCC"),
        ("strike", "true"),
        ("highlight", "yellow"),
    ] {
        assert_eq!(
            layout_value(&file, CELL_PATH, key).as_deref(),
            Some(expected),
            "{key} {xml}"
        );
    }
    let cleared=file.set(CELL_PATH,props!{Key::wire("bold")=>PropValue::Null,Key::wire("direction")=>PropValue::Null,Key::wire("fitText")=>PropValue::Null}).unwrap();
    let xml = main_document_xml(&cleared);
    assert!(!xml.contains("<w:rtl") && !xml.contains("<w:b/>") && !xml.contains("<w:fitText"));
    assert_eq!(layout_value(&cleared, CELL_PATH, "italic").unwrap(), "true");
}

#[test]
fn cell_add_then_text_and_formatting_use_the_new_run() {
    let file = layout_file(SourceMode::Auto, "");
    let commands = items(
        r##"[
    {"command":"add","parent":"/body/tbl[1]/tr[1]","type":"cell","props":{"text":"added","nowrap":true,"hideMark":true,"tcFitText":true,"border.all":"single;4;333333","border.tl2br":"double;4;555555","direction":"rtl"}},
    {"command":"set","path":"/body/tbl[1]/tr[1]/tc[3]","props":{"bold":true,"text":"replaced","fill":"#224466"}}
    ]"##,
    );
    let commit = file.batch(&commands, BatchMode::Atomic).unwrap();
    let path = "/body/tbl[1]/tr[1]/tc[3]";
    for key in ["nowrap", "hideMark", "tcFitText", "bold"] {
        assert_eq!(layout_value(commit.file(), path, key).unwrap(), "true");
    }
    assert!(main_document_xml(commit.file()).contains("replaced"));
    assert_eq!(
        layout_value(commit.file(), path, "border.tl2br").unwrap(),
        "double;4;555555;0"
    );
}

fn cell_with_content(body: &str) -> File {
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2100"/><w:gridCol w:w="1900"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc><w:tc>{body}</w:tc></w:tr></w:tbl>"#
    );
    litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", &table))).unwrap()
}

#[test]
fn empty_cell_mark_supplies_the_first_run_after_reopening() {
    use litchi_ops::Key;
    let file = cell_with_content("<w:p/><w:p/>");
    let styled = file.set(CELL_PATH, props! {
        Key::wire("bold") => true, Key::wire("size") => "12pt", Key::wire("align") => "center"
    }).unwrap();
    let restored = litchi_ops::open_bytes(styled.to_bytes().unwrap()).unwrap();
    assert_eq!(
        layout_value(&restored, CELL_PATH, "bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        layout_value(&restored, CELL_PATH, "size").as_deref(),
        Some("12pt")
    );
    let xml = main_document_xml(&restored);
    let mark = r#"<w:rPr><w:b/><w:sz w:val="24"/></w:rPr>"#;
    assert_eq!(xml.matches(mark).count(), 1, "{xml}");
    let filled = restored
        .set(CELL_PATH, props! { Key::wire("text") => "future" })
        .unwrap();
    let xml = main_document_xml(&filled);
    assert!(xml.contains(&format!("<w:r>{mark}<w:t")), "{xml}");
    assert_eq!(
        layout_value(&filled, CELL_PATH, "align").as_deref(),
        Some("center")
    );
}

#[test]
fn empty_cell_fit_text_reaches_the_new_run() {
    use litchi_ops::Key;
    let f = cell_with_content(r#"<w:tcPr><w:tcW w:w="2100" w:type="dxa"/></w:tcPr><w:p/>"#);
    let marked = f
        .set(CELL_PATH, props! {Key::wire("fitText")=>true})
        .unwrap();
    let fit = r#"<w:rPr><w:fitText w:val="2100"/></w:rPr>"#;
    assert!(main_document_xml(&marked).contains(&format!("<w:pPr>{fit}</w:pPr>")));
    let filled = marked
        .set(CELL_PATH, props! {Key::wire("text")=>"fit"})
        .unwrap();
    assert!(main_document_xml(&filled).contains(&format!("<w:r>{fit}")));
}

#[test]
fn cell_shortcuts_format_all_runs_in_inline_wrappers() {
    use litchi_ops::Key;
    for name in ["ins", "smartTag", "customXml"] {
        let f = cell_with_content(&format!(
            "<w:p><w:{name}><w:r><w:t>A</w:t></w:r></w:{name}></w:p>"
        ));
        let file = f.set(CELL_PATH, props! {Key::wire("bold")=>true}).unwrap();
        assert_eq!(
            layout_value(&file, CELL_PATH, "bold").as_deref(),
            Some("true"),
            "{name}"
        );
        assert!(main_document_xml(&file).contains(&format!("<w:{name}><w:r><w:rPr><w:b/>")));
    }
}

#[test]
fn cell_shortcuts_cover_tracked_and_direct_runs_together() {
    use litchi_ops::Key;
    let file = cell_with_content(
        r#"<w:p><w:r><w:t>A</w:t></w:r><w:ins w:id="1" w:author="a"><w:r><w:t>I</w:t></w:r></w:ins><w:del w:id="2" w:author="a"><w:r><w:delText>D</w:delText></w:r></w:del></w:p>"#,
    );
    let file = file
        .set(CELL_PATH, props! {Key::wire("bold")=>true})
        .unwrap();
    let xml = main_document_xml(&file);
    assert_eq!(xml.matches("<w:b/>").count(), 3, "{xml}");
    assert_eq!(
        layout_value(&file, CELL_PATH, "bold").as_deref(),
        Some("true")
    );
}

fn refused_cell_content(body: &str, name: &str) {
    use litchi_ops::Key;
    let f = cell_with_content(body);
    let before = f.to_bytes().unwrap();
    for key in ["bold", "align"] {
        assert_eq!(layout_value(&f, CELL_PATH, key), None, "{key} in {body}");
    }
    let error=f.set(CELL_PATH,props!{Key::wire("fill")=>"#112233",Key::wire("bold")=>true,Key::wire("align")=>"center"}).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.message().contains(name), "{}", error.message());
    assert_eq!(f.to_bytes().unwrap(), before);
}

#[test]
fn cell_shortcuts_refuse_simple_fields_and_controls_without_direct_runs() {
    refused_cell_content(
        r#"<w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>"#,
        "fldSimple",
    );
    refused_cell_content(
        "<w:p><w:sdt><w:sdtContent><w:r><w:t>S</w:t></w:r></w:sdtContent></w:sdt></w:p>",
        "sdt",
    );
}

#[test]
fn cell_shortcuts_never_claim_uniformity_across_inline_controls() {
    refused_cell_content(
        r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><w:sdt><w:sdtContent><w:r><w:t>S</w:t></w:r></w:sdtContent></w:sdt></w:p>"#,
        "sdt",
    );
}

#[test]
fn cell_shortcuts_never_skip_a_block_control_before_an_empty_paragraph() {
    refused_cell_content(
        r#"<w:sdt><w:sdtContent><w:p><w:r><w:t>S</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>"#,
        "sdt",
    );
}

#[test]
fn cell_span_and_run_fitting_use_the_covered_grid_width() {
    use litchi_ops::{Key, PropValue};
    let f = cell_with_content(
        r#"<w:tcPr><w:tcW w:w="2100" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p>"#,
    );
    let big = f
        .set(
            CELL_PATH,
            props! {Key::wire("colspan")=>2, Key::wire("fitText")=>true},
        )
        .unwrap();
    assert_eq!(
        layout_value(&big, CELL_PATH, "width").as_deref(),
        Some("4000dxa")
    );
    assert!(main_document_xml(&big).contains(r#"<w:fitText w:val="4000"/>"#));
    let normal = big
        .set(
            CELL_PATH,
            props! {Key::wire("colspan")=>PropValue::Null, Key::wire("fitText")=>true},
        )
        .unwrap();
    assert_eq!(
        layout_value(&normal, CELL_PATH, "width").as_deref(),
        Some("2100dxa")
    );
    assert!(main_document_xml(&normal).contains(r#"<w:fitText w:val="2100"/>"#));
}

#[test]
fn cell_format_refusals_name_the_obstacle_and_remedy() {
    use litchi_ops::Key;
    let source = cell_with_content(r#"<w:tcPr><w:tcW w:w="2100" w:type="dxa"/></w:tcPr><w:p/>"#);
    let xml = main_document_xml(&source);
    for (xml, path, prop, reason) in [
        (
            xml.clone(),
            CELL_PATH,
            props! {Key::wire("colspan")=>3},
            "free grid columns",
        ),
        (
            xml.clone(),
            "/body/tbl[1]/tr[1]/tc[1]",
            props! {Key::wire("colspan")=>2},
            "last cell",
        ),
        (
            xml.replace("</w:tcPr>", r#"<w:vMerge w:val="restart"/></w:tcPr>"#),
            CELL_PATH,
            props! {Key::wire("colspan")=>2},
            "unmerge",
        ),
        (
            xml.replace(r#"w:w="1900""#, ""),
            CELL_PATH,
            props! {Key::wire("colspan")=>2},
            "readable width",
        ),
        (
            xml.replace("dxa", "pct"),
            CELL_PATH,
            props! {Key::wire("fitText")=>true},
            "percentage",
        ),
        (
            xml,
            "/body/tbl[1]/tr[1]/tc[1]",
            props! {Key::wire("fitText")=>true},
            "positive cell width",
        ),
    ] {
        let f = litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap();
        let e = f.set(path, prop).unwrap_err();
        assert_eq!(e.code(), Code::UnsupportedCapability);
        let msg = e.message();
        assert!(msg.contains("cell") && msg.contains(reason), "{msg}");
    }
}

#[test]
fn cell_border_aliases_collapse_on_set_and_clear_together() {
    use litchi_ops::{Key, PropValue};
    let f = cell_with_content(
        r#"<w:tcPr><w:tcBorders><w:start w:val="double"/><w:left w:val="single"/><w:end w:val="double"/><w:right w:val="single"/></w:tcBorders></w:tcPr><w:p/>"#,
    );
    for key in ["border.all", "border.left", "border.right"] {
        let set = f
            .set(CELL_PATH, props! {Key::wire(key)=>"thick;8;00FF00"})
            .unwrap();
        let cleared = f
            .set(CELL_PATH, props! {Key::wire(key)=>PropValue::Null})
            .unwrap();
        for (side, logical) in [("left", "start"), ("right", "end")] {
            if key == "border.all" || key.ends_with(side) {
                let xml = main_document_xml(&set);
                assert!(!xml.contains(&format!("<w:{side} ")), "{xml}");
                assert!(
                    xml.contains(&format!(r#"<w:{logical} w:val="thick""#)),
                    "{xml}"
                );
                assert_eq!(
                    layout_value(&cleared, CELL_PATH, &format!("border.{side}")),
                    None
                );
            }
        }
    }
}

#[test]
fn cell_shortcuts_do_not_project_uneditable_text_as_uniform() {
    refused_cell_content(
        r#"<w:customXml w:element="group"><w:p><w:r><w:t>wrapped</w:t></w:r></w:p></w:customXml><w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>"#,
        "customXml",
    );
    refused_cell_content(
        r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:v"><mc:Choice Requires="v"><w:r><w:t>hidden</w:t></w:r></mc:Choice><mc:Fallback><w:r><w:rPr><w:b/></w:rPr><w:t>B</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>"#,
        "compatibility",
    );
}

#[test]
fn cell_text_read_propagates_duplicate_run_property_containers() {
    let file = cell_with_content("<w:p><w:r><w:rPr/><w:rPr/><w:t>X</w:t></w:r></w:p>");
    assert!(file.get(CELL_PATH).unwrap().view().format().is_err());
}

#[test]
fn cell_shortcuts_require_complete_inline_coverage() {
    const START: &str = r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr>"#;
    const BOLD: &str = "<w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r>";
    for (wrapper, reason) in [
        (format!(r#"<w:bdo w:val="rtl">{BOLD}</w:bdo>"#), "bdo"),
        (format!(r#"<w:dir w:val="rtl">{BOLD}</w:dir>"#), "dir"),
        (format!("<w:ins><w:bdo>{BOLD}</w:bdo></w:ins>"), "bdo"),
        (
            format!(r#"<q:thing xmlns:q="urn:q">{BOLD}</q:thing>"#),
            "wrapper",
        ),
        (
            format!(r#"<w:ins><q:thing xmlns:q="urn:q">{BOLD}</q:thing></w:ins>"#),
            "wrapper",
        ),
        (
            format!(
                "<w:r><w:rPr><w:b/></w:rPr><w:ruby><w:rubyPr/><w:rt>{BOLD}</w:rt><w:rubyBase>{BOLD}</w:rubyBase></w:ruby></w:r>"
            ),
            "ruby",
        ),
        (
            format!(
                "<w:ins><w:r><w:ruby><w:rt>{BOLD}</w:rt><w:rubyBase>{BOLD}</w:rubyBase></w:ruby></w:r></w:ins>"
            ),
            "ruby",
        ),
    ] {
        for direct in ["", BOLD] {
            refused_cell_content(&format!("{START}{direct}{wrapper}</w:p>"), reason);
        }
    }
}

#[test]
fn cell_equations_are_opaque_to_shortcuts_but_allow_layout_edits() {
    use litchi_ops::Key;
    let equation = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#;
    let body = format!("<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t></w:r>{equation}</w:p>");
    refused_cell_content(&body, "equation");
    let edited = cell_with_content(&body)
        .set(
            CELL_PATH,
            props! {
                Key::wire("valign") => "center", Key::wire("textDirection") => "tbRl",
                Key::wire("padding.top") => 80
            },
        )
        .unwrap();
    assert!(main_document_xml(&edited).contains(&body));
    let aligned = edited
        .set(
            CELL_PATH,
            props! {
                Key::wire("align") => "center", Key::wire("direction") => "rtl"
            },
        )
        .unwrap();
    let reopened = litchi_ops::open_bytes(aligned.to_bytes().unwrap()).unwrap();
    assert!(main_document_xml(&reopened).contains(equation));
    assert_eq!(
        layout_value(&reopened, CELL_PATH, "align").as_deref(),
        Some("center")
    );
    assert_eq!(
        layout_value(&reopened, CELL_PATH, "direction").as_deref(),
        Some("rtl")
    );
    assert_eq!(layout_value(&reopened, CELL_PATH, "bold"), None);
    assert!(
        reopened
            .set(CELL_PATH, props! {Key::wire("bold") => true})
            .is_err()
    );
    let foreign = body.replace(
        "http://schemas.openxmlformats.org/officeDocument/2006/math",
        "urn:other",
    );
    assert!(
        cell_with_content(&foreign)
            .set(CELL_PATH, props! {Key::wire("align") => "center"})
            .is_err()
    );
}

#[test]
fn cell_shortcuts_keep_named_range_markers() {
    use litchi_ops::Key;
    let start = r#"<w:bookmarkStart w:id="2" w:name="x"/><w:proofErr w:type="spellStart"/>"#;
    let end = r#"<w:proofErr w:type="spellEnd"/><w:bookmarkEnd w:id="2"/>"#;
    let body = format!("<w:p>{start}<w:ins><w:r><w:t>A</w:t></w:r></w:ins>{end}</w:p>");
    let file = cell_with_content(&body)
        .set(CELL_PATH, props! {Key::wire("bold") => true})
        .unwrap();
    assert_eq!(
        layout_value(&file, CELL_PATH, "bold").as_deref(),
        Some("true")
    );
    let xml = main_document_xml(&file);
    assert!(xml.contains(start) && xml.contains(end));
}

#[test]
fn cell_text_replaces_a_carriage_return_between_proofing_marks_in_place() {
    use litchi_ops::Key;
    let body = r#"<w:p><w:proofErr w:type="spellStart"/><w:r><w:rPr><w:b/></w:rPr><w:cr/></w:r><w:proofErr w:type="spellEnd"/></w:p>"#;
    let file = cell_with_content(body);
    let edited = file
        .set(CELL_PATH, props! {Key::wire("text") => "later"})
        .unwrap();
    assert_eq!(
        main_document_xml(&edited),
        main_document_xml(&file).replace("<w:cr/>", "<w:t>later</w:t>")
    );
}

#[test]
fn cell_text_uses_the_formatted_empty_run() {
    use litchi_ops::Key;
    for run in ["<w:r/>", "<w:r><w:rPr><w:i/></w:rPr></w:r>"] {
        let file = cell_with_content(&format!(
            r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{run}</w:p>"#
        ));
        let styled = file
            .set(CELL_PATH, props! { Key::wire("bold") => true })
            .unwrap();
        let filled = litchi_ops::open_bytes(styled.to_bytes().unwrap())
            .unwrap()
            .set(CELL_PATH, props! { Key::wire("text") => "later" })
            .unwrap();
        assert_eq!(
            layout_value(&filled, CELL_PATH, "bold").as_deref(),
            Some("true")
        );
        assert_eq!(
            layout_value(&filled, CELL_PATH, "align").as_deref(),
            Some("center")
        );
        if run.contains("<w:i/>") {
            assert_eq!(
                layout_value(&filled, CELL_PATH, "italic").as_deref(),
                Some("true")
            );
        }
        assert!(main_document_xml(&filled).contains("<w:t>later</w:t>"));
    }
}

#[test]
fn cell_implicit_single_column_span_does_not_touch_the_grid() {
    use litchi_ops::Key;
    let file = cell_with_content("<w:p/>");
    let first = "/body/tbl[1]/tr[1]/tc[1]";
    let unchanged = file.set(first, props! {Key::wire("colspan")=>1}).unwrap();
    assert_eq!(file.to_bytes().unwrap(), unchanged.to_bytes().unwrap());
}

#[test]
fn cell_border_extension_refusal_names_the_cell() {
    use litchi_ops::Key;
    let file = cell_with_content(
        r#"<w:tcPr><w:tcBorders><w:start w:val="double"/><w:left w:val="single"><q:extra xmlns:q="urn:q"/></w:left></w:tcBorders></w:tcPr><w:p/>"#,
    );
    let error = file
        .set(CELL_PATH, props! {Key::wire("border.left")=>"thick"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(
        error.message().contains("cell border"),
        "{}",
        error.message()
    );
}
