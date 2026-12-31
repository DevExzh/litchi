//! Best-effort publication must preserve the results of individual commands.
#![cfg(all(feature = "doc", feature = "pptx"))]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, SourceLimits, Unsupported, from_bytes};
use litchi_ops::{BatchItem, BatchMode, Error, File, ItemResult, Props, create, open_bytes};

fn items(json: &str) -> Vec<BatchItem<'static>> {
    from_bytes(json.as_bytes(), &SourceLimits::default())
        .unwrap()
        .into_iter()
        .map(BatchItem::into_owned)
        .collect()
}

fn same_error(actual: &Error, expected: &Error, index: usize) {
    assert_eq!(actual.item(), Some(index));
    assert_eq!(actual.code(), expected.code());
    assert_eq!(actual.message(), expected.message());
    assert_eq!(actual.property_wire(), expected.property_wire());
    same_warnings(actual.warnings(), expected.warnings(), index);
}

fn same_warnings(actual: &[Error], expected: &[Error], index: usize) {
    assert_eq!(actual.len(), expected.len());
    for (a, b) in actual.iter().zip(expected) {
        same_error(a, b, index);
    }
}

fn compare(source: &File, commands: &[BatchItem<'_>], policy: Unsupported) {
    let options = Options::new()
        .mode(BatchMode::BestEffort)
        .unsupported(policy);
    let batch = source.batch_with(commands, &options).unwrap();
    let mut file = source.clone();
    assert_eq!(batch.value().len(), commands.len());
    for (i, (result, command)) in batch.value().iter().zip(commands).enumerate() {
        match (result, file.apply_with(command, &options)) {
            (ItemResult::Applied(actual), Ok(single)) => {
                let expected = single.value();
                assert_eq!(actual.path, expected.path, "item {i}");
                assert_eq!(actual.changed, expected.changed, "item {i}");
                assert_eq!(actual.matched(), expected.matched(), "item {i}");
                same_warnings(&actual.warnings, &expected.warnings, i);
                file = single.into_file();
            },
            (ItemResult::Failed(actual), Err(expected)) => same_error(actual, &expected, i),
            _ => panic!("different result at item {i}"),
        }
    }
    assert!(
        batch.file().to_bytes().unwrap() == file.to_bytes().unwrap(),
        "output bytes"
    );
    let undo = batch.patch().inverse().apply(batch.file()).unwrap();
    assert!(undo.to_bytes().unwrap() == source.to_bytes().unwrap());
}

fn check_orders(file: &File, pool: &str) {
    let pool = items(pool);
    let mut state = 17_u32;
    for i in 0..8 {
        let mut commands: Vec<_> = (0..8)
            .map(|_| {
                state = state.wrapping_mul(1664525).wrapping_add(1013904223);
                pool[(state >> 16) as usize % pool.len()].clone()
            })
            .collect();
        commands[i].path2 = Some("/".into());
        for policy in [Unsupported::Refuse, Unsupported::Warn] {
            compare(file, &commands, policy);
        }
    }
}

#[test]
fn paragraph_appends_keep_their_paths_after_failures() {
    let file = create(FileFormat::Doc).unwrap();
    check_orders(
        &file,
        r#"[
        {"command":"add","parent":"/body","type":"p","props":{"text":"first"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"second"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"third","Other":"bad"}},
        {"command":"set","path":"/body/p[last()]","props":{"text":"last"}},
        {"command":"set","path":"/body/p[2]/r[1]","props":{"bold":true}},
        {"command":"set","path":"/body/p[1]","props":{"text":"changed"}},
        {"command":"set","path":"/body/p[2]","props":{"align":"invalid"}}
    ]"#,
    );
}

fn deck() -> File {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let slide = builder.presentation().unwrap().add_slide().unwrap();
    for _ in 0..5 {
        slide.add_text_box("original", 0, 0, 914_400, 914_400);
    }
    open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap()
}

#[test]
fn shapes_keep_their_ordinals_and_changes_after_failures() {
    check_orders(
        &deck(),
        r#"[
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"1cm","height":"1cm","text":"hello"}},
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"-1cm"}},
        {"command":"set","path":"/slide[1]/shape[1]","props":{"text":"original"}},
        {"command":"set","path":"/slide[1]/shape[2]","props":{"text":"new","Mystery":"abc"}},
        {"command":"set","path":"/slide[1]/shape[1]","props":{"text":"changed"}},
        {"command":"set","path":"/slide[1]/shape[3]","props":{"width":"bogus"}},
        {"command":"remove","path":"/slide[1]/shape[1]"},
        {"command":"set","path":"/slide[1]/shape[last()]","props":{"text":"last"}}
    ]"#,
    );
}

#[test]
fn invalid_items_do_not_split_a_good_run() {
    let mut items = items(
        r#"[
        {"command":"set","path":"/slide[1]/shape[1]","props":{"text":"one"}},
        {"command":"set","path":"/slide[1]/shape[2]","props":{"width":"bad"}},
        {"command":"set","path":"/slide[1]/shape[3]","props":{"text":"three"}},
        {"command":"set","props":{"text":"missing"}},
        {"command":"set","path":"/slide[1]/shape[5]","props":{"text":"original"}}
    ]"#,
    );
    let source = deck();
    compare(&source, &items, Unsupported::Refuse);
    let done = source.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(done.diagnostics().commits(), 1);
    assert_eq!(done.diagnostics().operations(), 3);
    items.remove(3);
    items.remove(1);
    assert_eq!(
        done.diagnostics().snapshot_bytes(),
        source
            .batch(&items, BatchMode::Atomic)
            .unwrap()
            .diagnostics()
            .snapshot_bytes()
    );
}

#[test]
fn long_paragraph_run_fits_bounded_history() {
    let source = create(FileFormat::Doc).unwrap();
    let mut add = BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("p".into());
    add.props = Some(Props::from_wire([("text", "line")]));
    let commands = vec![add; 1_000];
    let atomic = source.batch(&commands, BatchMode::Atomic).unwrap();
    let best = source.batch(&commands, BatchMode::BestEffort).unwrap();
    assert_eq!(best.diagnostics().operations(), 1_000);
    assert_eq!(best.diagnostics().commits(), 4);
    assert_eq!(best.file().text().unwrap(), atomic.file().text().unwrap());
    assert!(
        best.patch()
            .inverse()
            .apply(best.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == source.to_bytes().unwrap()
    );
}

#[test]
fn a_partial_run_and_an_overlapping_set_observe_the_latest_revision() {
    let file = deck();
    let commands = items(
        r#"[
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"3cm","height":"2cm"}},
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"1cm","height":"bad"}},
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"2cm","height":"2cm"}},
        {"command":"set","path":"/slide[1]/shape[7]","props":{"text":"new"}},
        {"command":"set","path":"/slide[1]/shape[1]","props":{"text":"change"}},
        {"command":"set","path":"/slide[1]/shape[2]","props":{"text":"other","UnKnOwN":"bad"}},
        {"command":"set","path":"/slide[1]/shape[1]","props":{"text":"original"}},
        {"command":"set","path":"/slide[1]/shape[1]","props":{"text":"original"}}
    ]"#,
    );
    for policy in [Unsupported::Warn, Unsupported::Refuse] {
        compare(&file, &commands, policy);
    }
}

#[test]
fn direct_paragraph_saves_retain_their_physical_layout() {
    let file = create(FileFormat::Doc).unwrap();
    let commands = items(
        r#"[
        {"command":"add","parent":"/body","type":"p","props":{"text":"first"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"second"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"third"}},
        {"command":"set","path":"/body/p[4]/r[1]","props":{"bold":true}},
        {"command":"set","path":"/body/p[3]","props":{"text":"replacement"}}
    ]"#,
    );
    compare(&file, &commands, Unsupported::Refuse);
    let done = file.batch(&commands, BatchMode::BestEffort).unwrap();
    assert_eq!(done.diagnostics().commits(), 2);
    assert_eq!(done.diagnostics().operations(), commands.len());
}

#[test]
fn rejected_appends_do_not_exhaust_the_history_of_their_neighbours() {
    let file = create(FileFormat::Doc).unwrap();
    let group = items(
        r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"ok"}},
        {"command":"add","type":"paragraph","props":{"text":"missing"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"bad"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"Extra":"bad"}}
    ]"#,
    );
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(120_000)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new()
        .mode(BatchMode::BestEffort)
        .edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
    let result = file
        .batch_with(group.iter().cycle().take(64), &options)
        .unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    assert_eq!(result.diagnostics().operations(), 16);
    for (i, item) in result.value().iter().enumerate() {
        if i % 4 != 0 {
            let ItemResult::Failed(e) = item else {
                panic!("item {i}")
            };
            same_error(e, &file.apply(&group[i % 4]).unwrap_err(), i);
        }
    }
}

#[test]
fn best_effort_doc_replacements_keep_individual_saves() {
    let source = create(FileFormat::Doc).unwrap();
    let changes = items(
        r#"[
        {"command":"set","path":"/body/p[1]","props":{"text":"one"}},
        {"command":"set","path":"/body/p[1]","props":{"text":"two"}},
        {"command":"set","path":"/body/p[1]","props":{"text":"one"}}
    ]"#,
    );
    compare(&source, &changes, Unsupported::Refuse);
    let best = source.batch(&changes, BatchMode::BestEffort).unwrap();
    let atomic = source.batch(&changes, BatchMode::Atomic).unwrap();
    assert_eq!(best.diagnostics().commits(), changes.len());
    assert_eq!(atomic.diagnostics().commits(), 1);
    assert_eq!(best.file().text().unwrap(), atomic.file().text().unwrap());
}

#[test]
fn invalid_shapes_do_not_split_the_surviving_additions() {
    let file = deck();
    let add = items(r#"[{"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"2cm","height":"1cm","text":"box"}}]"#).remove(0);
    let mut invalid = add.clone();
    invalid.props = Some(Props::from_wire([("width", "bad"), ("height", "1cm")]));
    let mut missing = add.clone();
    missing.parent = Some("/slide[77]".into());
    let mut skipped = add.clone();
    skipped
        .props
        .as_mut()
        .unwrap()
        .push(litchi_ops::Key::wire("Extra"), "unavailable");
    let commands = [
        invalid.clone(),
        add.clone(),
        invalid.clone(),
        add.clone(),
        missing,
        skipped,
        add,
        invalid,
    ];
    compare(&file, &commands, Unsupported::Refuse);
    compare(&file, &commands, Unsupported::Warn);
    let batch = file.batch(commands, BatchMode::BestEffort).unwrap();
    assert_eq!(batch.diagnostics().commits(), 1);
}

#[test]
fn a_bad_run_value_precedes_a_missing_slide_even_after_an_add() {
    let batch = items(
        r#"[
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"2cm","height":"1cm"}},
        {"command":"set","path":"/slide[77]/placeholder[2]/paragraph[1]/run[1]","props":{"text":"two\nlines"}}
    ]"#,
    );
    compare(&deck(), &batch, Unsupported::Refuse);
}

#[test]
fn paragraph_appends_stay_compact_after_history_overflows() {
    let file = create(FileFormat::Doc).unwrap();
    let add =
        items(r#"[{"command":"add","parent":"/body","type":"paragraph","props":{"text":"line"}}]"#);
    let commands = vec![add[0].clone(); 260];
    let first = file.batch(&commands[..256], BatchMode::Atomic).unwrap();
    let rest = first
        .file()
        .batch(&commands[256..], BatchMode::Atomic)
        .unwrap();
    let done = file.batch(&commands, BatchMode::BestEffort).unwrap();
    assert_eq!(done.diagnostics().commits(), 2);
    assert!(done.file().to_bytes().unwrap() == rest.file().to_bytes().unwrap());
    assert!(
        done.patch()
            .inverse()
            .apply(done.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == file.to_bytes().unwrap()
    );
}

#[test]
fn missing_shapes_use_the_current_group_scene() {
    let add = items(
        r#"[{"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"2cm","height":"1cm","text":"six"}}]"#,
    );
    let file = deck()
        .batch(&add, BatchMode::BestEffort)
        .unwrap()
        .into_file();
    let edits = items(
        r#"[
        {"command":"set","path":"/slide[1]/shape[1]","props":{"text":"first"}},
        {"command":"set","path":"/slide[1]/shape[7]","props":{"text":"missing"}},
        {"command":"set","path":"/slide[1]/placeholder[8]","props":{"size":"12pt"}},
        {"command":"set","path":"/slide[1]/shape[9]","props":{"width":"bad"}},
        {"command":"set","path":"/slide[1]/shape[6]","props":{"text":"last"}}
    ]"#,
    );
    for policy in [Unsupported::Warn, Unsupported::Refuse] {
        compare(&file, &edits, policy);
    }
    let result = file.batch(&edits, BatchMode::BestEffort).unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    assert_eq!(result.diagnostics().operations(), 2);
    let changes = items(
        r#"[
        {"command":"remove","path":"/slide[1]/shape[7]"},
        {"command":"remove","path":"/slide[1]/shape[7]"},
        {"command":"remove","path":"/slide[1]/shape[7]","parent":"/"},
        {"command":"remove","path":"/slide[1]/shape[8]"},
        {"command":"remove","path":"/slide[1]/shape[1]"},
        {"command":"remove","path":"/slide[1]/shape[6]"},
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"1cm","height":"1cm","text":"new"}},
        {"command":"set","path":"/slide[1]/shape[6]","props":{"text":"now present"}}
    ]"#,
    );
    compare(result.file(), &changes, Unsupported::Refuse);
}

#[test]
fn missing_click_owners_precede_validation_of_other_shape_keys() {
    let file = deck();
    for key in ["LiNk", "ToolTip"] {
        for order in [true, false] {
            let mut props = [("height", "bad"), (key, "none")];
            if order {
                props.reverse();
            }
            let mut set = BatchItem::new("set");
            set.path = Some("/slide[1]/shape[10]".into());
            set.props = Some(Props::from_wire(props));
            let commands = [set.clone(), set];
            let batch = file.batch(&commands, BatchMode::BestEffort).unwrap();
            for item in batch.value() {
                let ItemResult::Failed(error) = item else {
                    panic!("missing shape")
                };
                assert_eq!(error.code(), litchi_ops::Code::PathNotFound);
            }
            for policy in [Unsupported::Warn, Unsupported::Refuse] {
                compare(&file, &commands, policy);
            }
        }
    }
}

#[test]
fn filled_shapes_do_not_buffer_unrelated_text_assignments() {
    let source = deck();
    let pair = items(
        r#"[
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"width":"2cm","height":"1cm","text":"already set"}},
        {"command":"set","path":"/slide[1]/shape[9999]","props":{"text":"missing"}}
    ]"#,
    );
    let mut consumed = 0;
    let stream = pair.iter().cycle().take(700).inspect(|_| consumed += 1);
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(1)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new()
        .mode(BatchMode::BestEffort)
        .edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
    let error = source.batch_with(stream, &options).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::LimitExceeded);
    assert_eq!(error.item(), Some(0));
    assert!(
        consumed <= 2,
        "read {consumed} commands for a single append"
    );
}

#[test]
fn formatting_alone_never_starts_a_doc_append_group() {
    let add =
        items(r#"[{"command":"add","parent":"/body","type":"p","props":{"text":"original"}}]"#);
    let source = create(FileFormat::Doc)
        .unwrap()
        .apply(&add[0])
        .unwrap()
        .into_file();
    let commands = items(
        r#"[
        {"command":"set","path":"/body/p[2]","props":{"align":"center"}},
        {"command":"set","path":"/body/p[2]","props":{"spaceAfter":"6pt"}},
        {"command":"set","path":"/body/p[2]","props":{"bold":true}},
        {"command":"set","path":"/body/p[2]","props":{"style":"Normal"}}
    ]"#,
    );
    compare(&source, &commands, Unsupported::Refuse);
    let best = source.batch(&commands, BatchMode::BestEffort).unwrap();
    assert_eq!(best.diagnostics().commits(), commands.len());
}

#[test]
fn formatting_does_not_restart_a_full_doc_append_group() {
    let source = create(FileFormat::Doc).unwrap();
    let mut commands = items(
        r#"[
        {"command":"add","parent":"/body","type":"p","props":{"text":"line"}}
    ]"#,
    );
    let align = items(
        r#"[
        {"command":"set","path":"/body/p[2]","props":{"align":"center"}},
        {"command":"set","path":"/body/p[2]","props":{"align":"right"}}
    ]"#,
    );
    commands.extend(align.iter().cycle().take(300).cloned());
    let best = source.batch(&commands, BatchMode::BestEffort).unwrap();
    assert!(best.diagnostics().commits() >= commands.len() - 255);
    commands.insert(
        0,
        items(r#"[{"command":"meta","dumpVersion":2}]"#).remove(0),
    );
    let replay = source.batch(&commands, BatchMode::BestEffort).unwrap();
    assert_eq!(replay.diagnostics().commits(), 2);
    assert!(best.file().to_bytes().unwrap() == replay.file().to_bytes().unwrap());
    assert!(
        best.patch()
            .inverse()
            .apply(best.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == source.to_bytes().unwrap()
    );
}

#[test]
fn a_retried_slide_copy_sees_only_the_text_before_it() {
    let file = deck();
    let commands = items(
        r#"[
        {"command":"add","parent":"/","from":"/slide[1]"},
        {"command":"set","path":"/slide[2]/shape[1]","props":{"text":"before copy"}},
        {"command":"add","parent":"/","from":"/slide[2]"},
        {"command":"set","path":"/slide[3]/shape[2]","props":{"text":"other"}},
        {"command":"set","path":"/slide[2]/shape[1]","props":{"text":"after copy"}}
    ]"#,
    );
    compare(&file, &commands, Unsupported::Refuse);
    let batch = file.batch(&commands, BatchMode::BestEffort).unwrap();
    let copied = batch.file().get("/slide[3]/shape[1]").unwrap();
    assert_eq!(copied.view().text().unwrap().unwrap(), "before copy");
}

#[cfg(all(feature = "docx", feature = "xls"))]
#[test]
fn dump_replay_shares_history_and_recovers_at_the_failed_item() {
    for (format, body) in [
        (
            FileFormat::Docx,
            r#"
        {"command":"add","parent":"/body","type":"paragraph"},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"one"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"two"}},
        {"command":"add","parent":"/body/p[2]","type":"run","props":{"bold":true,"text":"three"}}"#,
        ),
        (
            FileFormat::Xls,
            r#"
        {"command":"set","path":"/sheet[1]/row[1]","props":{"height":"14pt"}},
        {"command":"set","path":"/sheet[1]/row[2]","props":{"height":"15pt"}},
        {"command":"set","path":"/sheet[1]/A1","props":{"value":"one"}},
        {"command":"set","path":"/sheet[1]/A2","props":{"value":"two"}}"#,
        ),
    ] {
        let source = open_bytes(create(format).unwrap().to_bytes().unwrap()).unwrap();
        let mut commands = items(&format!(r#"[{{"command":"meta","dumpVersion":2}},{body}]"#));
        let atomic = source.batch(&commands, BatchMode::Atomic).unwrap();
        let best = source.batch(&commands, BatchMode::BestEffort).unwrap();
        assert_eq!(best.diagnostics().commits(), atomic.diagnostics().commits());
        assert!(best.diagnostics().commits() <= 2);
        assert_eq!(best.file().text().unwrap(), atomic.file().text().unwrap());
        let undo = best.patch().inverse().apply(best.file()).unwrap();
        assert!(undo.to_bytes().unwrap() == source.to_bytes().unwrap());

        let mut bad = commands[2].clone();
        if format == FileFormat::Docx {
            bad.parent = Some("/body/p[98]".into());
        } else {
            bad.props = Some(Props::from_wire([("height", "bad")]));
        }
        commands.insert(3, bad);
        for policy in [Unsupported::Refuse, Unsupported::Warn] {
            let options = Options::new()
                .mode(BatchMode::BestEffort)
                .unsupported(policy);
            let batch = source.batch_with(&commands, &options).unwrap();
            for (i, result) in batch.value().iter().enumerate() {
                if let ItemResult::Failed(error) = result {
                    assert_eq!(i, 3);
                    same_error(error, &source.apply(&commands[3]).unwrap_err(), i);
                }
            }
            assert!(matches!(batch.value()[3], ItemResult::Failed(_)));
            // Separate BIFF saves can lay out the compound file differently.
            let dump = |file: &File| serde_json::to_value(file.dump().unwrap().items()).unwrap();
            assert_eq!(dump(batch.file()), dump(atomic.file()));
            let undo = batch.patch().inverse().apply(batch.file()).unwrap();
            assert!(undo.to_bytes().unwrap() == source.to_bytes().unwrap());
        }
    }
}
