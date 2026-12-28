use super::{bytes, commands};
use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchMode, Code, ItemResult, create};

#[test]
fn a_single_table_keeps_its_supported_properties_in_warning_mode() {
    let blank = create(FileFormat::Rtf).unwrap();
    let items = commands(
        r#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"Cell","PaDDing":200}}
    ]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let result = blank.batch_with(&items, &options).unwrap();
        let ItemResult::Applied(table) = &result.value()[1] else {
            panic!("table was refused")
        };
        assert_eq!(table.warnings[0].property_wire(), Some("PaDDing"));
        assert_eq!(table.warnings[0].item(), Some(1));
        assert_eq!(table.path.as_ref().unwrap().to_string(), "/body/tbl[1]");
        assert!(
            String::from_utf8(bytes(result.file()))
                .unwrap()
                .contains("Cell")
        );
    }
}

#[test]
fn an_invalid_table_reports_the_warning_that_preceded_its_error() {
    let blank = create(FileFormat::Rtf).unwrap();
    let items = commands(
        r#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/body","type":"table","props":{"rows":-1,"cols":1,"PaDDing":200}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}}
    ]"#,
    );
    let error = blank
        .batch_with(&items, &Options::new().unsupported(Unsupported::Warn))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.property_wire(), Some("rows"));
    assert_eq!(error.warnings().len(), 1);
    assert_eq!(error.warnings()[0].property_wire(), Some("PaDDing"));
    assert_eq!(error.warnings()[0].item(), Some(1));
}

const META: &str = r#"{"command":"meta","dumpVersion":2}"#;
const TABLE: &str = r#"{"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"Cell"}}"#;
const PARA: &str =
    r#"{"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}}"#;
const RUN: &str =
    r#"{"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"After"}}"#;
const LATER: &str =
    r#"{"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"Later","bold":true}}"#;

#[test]
fn replay_run_after_a_table_also_works_in_a_separate_command() {
    let blank = create(FileFormat::Rtf).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for table in [true, false] {
            let mut rows = vec![META, PARA, RUN, LATER];
            if table {
                rows.insert(1, TABLE);
            }
            let script = format!("[{}]", rows.join(","));
            let items = commands(&script);
            let grouped = blank.batch(&items, mode).unwrap();
            let mut file = blank.clone();
            for (i, item) in items.iter().enumerate().skip(1) {
                let step = file.batch([&items[0], item], mode).unwrap();
                let ItemResult::Applied(single) = &step.value()[1] else {
                    panic!("item {i} refused")
                };
                let ItemResult::Applied(joined) = &grouped.value()[i] else {
                    panic!("batch refusal")
                };
                assert_eq!(single.path, joined.path);
                file = step.into_file();
            }
            assert_eq!(file.text().unwrap().trim_end(), "AfterLater");
            assert_eq!(bytes(&file), bytes(grouped.file()));
        }
    }
}

#[test]
fn custom_limits_close_groups_without_changing_the_replay_editor() {
    use litchi_ops::transaction::SemanticLimits;
    let blank = create(FileFormat::Rtf).unwrap();
    let script = format!("[{META},{TABLE},{PARA},{RUN},{LATER}]");
    let items = commands(&script);
    let grouped = blank.batch(&items, BatchMode::BestEffort).unwrap();
    let expected = bytes(grouped.file());
    for limits in [
        SemanticLimits::builder().max_operations(10_001).unwrap(),
        SemanticLimits::builder().max_expanded_targets(256).unwrap(),
        SemanticLimits::builder()
            .max_snapshot_bytes(1 << 20)
            .unwrap(),
        SemanticLimits::builder().max_staged_bytes(1 << 20).unwrap(),
        SemanticLimits::builder().max_staged_bytes(512).unwrap(),
    ] {
        let limits = limits.build().unwrap();
        let opts = Options::new()
            .mode(BatchMode::BestEffort)
            .edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
        let batch = blank.batch_with(&items, &opts).unwrap();
        assert!(
            batch
                .value()
                .iter()
                .all(|v| matches!(v, ItemResult::Applied(_)))
        );
        assert_eq!(bytes(batch.file()), expected);
        if limits.max_staged_bytes() > 512 {
            assert_eq!(batch.diagnostics().commits(), 1);
        }
    }
}

#[test]
fn full_staging_window_keeps_both_large_paragraphs() {
    let blank = create(FileFormat::Rtf).unwrap();
    let size = litchi_ops::transaction::SemanticLimits::default().max_staged_bytes() / 2;
    let json = format!(
        r#"[{META},{{"command":"add","parent":"/body","type":"paragraph","props":{{"text":"{}"}}}},{{"command":"add","parent":"/body","type":"paragraph","props":{{"text":"{}"}}}}]"#,
        "A".repeat(size),
        "B".repeat(size)
    );
    let items = commands(&json);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = blank.batch(&items, mode).unwrap();
        assert!(
            batch
                .value()
                .iter()
                .all(|v| matches!(v, ItemResult::Applied(_)))
        );
        assert_eq!(super::text(batch.file(), "/body/p[1]").len(), size);
        assert_eq!(super::text(batch.file(), "/body/p[2]").len(), size);
        assert!(bytes(&batch.patch().inverse().apply(batch.file()).unwrap()) == bytes(&blank));
    }
}

// Run each command with the same replay declaration. A grouped refusal
// must have the same wire key, warnings and index as that command alone.
fn error_at(error: &litchi_ops::Error, index: usize) -> String {
    assert_eq!(error.item(), Some(index));
    let warnings: Vec<_> = error
        .warnings()
        .iter()
        .map(|w| error_at(w, index))
        .collect();
    format!(
        "{:?} {:?} {warnings:?}",
        error.code(),
        error.property_wire()
    )
}

fn outcome(result: &ItemResult, index: usize) -> String {
    match result {
        ItemResult::Failed(e) => error_at(e, index),
        ItemResult::Applied(done) => {
            let path = done.path.as_ref().map(|p| p.to_string());
            let warnings: Vec<_> = done.warnings.iter().map(|w| error_at(w, index)).collect();
            format!("{path:?} {} {warnings:?}", done.changed)
        },
        _ => panic!("unexpected batch result"),
    }
}

#[test]
fn replay_with_invalid_commands_matches_single_execution_in_wire_order() {
    let blank = create(FileFormat::Rtf).unwrap();
    let bad = commands(
        r#"[
        {"command":"add","parent":"/body/p[1]","type":"bookmark","props":{"name":""}},
        {"command":"add","parent":"/body/p[1]","type":"hyperlink","props":{"url":""}},
        {"command":"add","parent":"/body/p[99]","type":"footnote","props":{"text":"bad"}},
        {"command":"add","parent":"/header[99]","type":"paragraph","props":{"align":"left"}},
        {"command":"add","parent":"/body","type":"table","props":{"rows":-1,"cols":1,"PaDDing":11}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"bogus"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":""}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"ok","UnKnown":"x"}},
        {"command":"set","path":"/body/p[99]","props":{"text":"bad"}},
        {"command":"remove","path":"/body/p[99]"},
        {"command":"move","path":"/body/p[99]","to":"/body"},
        {"command":"swap","path":"/body/p[99]","path2":"/body/p[98]"},
        {"command":"unknown"}
    ]"#,
    );
    let mut seed = 263u32;
    for item in bad {
        seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
        let mut script = vec![META, PARA, RUN, LATER];
        script.insert(1 + (seed as usize % 4), TABLE);
        if seed & 4 != 0 {
            let at = 2 + usize::from(script[1] == TABLE);
            script.swap(at, 4);
        }
        let json = format!("[{}]", script.join(","))
            .replace("After", &format!("After {seed}"))
            .replace("left", ["left", "right", "center"][seed as usize % 3]);
        let base = commands(&json);
        for pos in 1..=base.len() {
            let mut items = base.clone();
            items.insert(pos, item.clone());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                for policy in [Unsupported::Warn, Unsupported::Refuse] {
                    let opts = Options::new().mode(mode).unsupported(policy);
                    let grouped = blank.batch_with(&items, &opts);
                    let mut file = blank.clone();
                    let mut expected = Vec::new();
                    let mut failed = false;
                    for (i, command) in items.iter().enumerate().skip(1) {
                        match file.batch_with([&base[0], command], &opts) {
                            Ok(step) => {
                                expected.push(outcome(&step.value()[1], 1));
                                file = step.into_file();
                            },
                            Err(e) => {
                                assert_eq!(
                                    error_at(grouped.as_ref().unwrap_err(), i),
                                    error_at(&e, 1)
                                );
                                failed = true;
                                break;
                            },
                        }
                    }
                    if !failed {
                        let result = grouped.unwrap();
                        let actual: Vec<_> = result
                            .value()
                            .iter()
                            .enumerate()
                            .skip(1)
                            .map(|(i, v)| outcome(v, i))
                            .collect();
                        assert_eq!(actual, expected, "at {pos}, {json}");
                        assert_eq!(bytes(result.file()), bytes(&file), "at {pos}, {json}");
                        assert!(
                            bytes(&result.patch().inverse().apply(result.file()).unwrap())
                                == bytes(&blank)
                        );
                    }
                }
            }
        }
    }
}

#[test]
fn rejected_objects_do_not_consume_the_body_replay_history() {
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(80 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new()
        .mode(BatchMode::BestEffort)
        .edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
    let blank = create(FileFormat::Rtf).unwrap();
    let mut rows = vec![META, TABLE, PARA, RUN];
    rows.extend(std::iter::repeat_n(PARA, 120));
    let script = format!("[{}]", rows.join(","));
    let original = commands(&script);
    let expected = blank.batch_with(&original, &options).unwrap();
    let rejected = commands(
        r#"[
        {"command":"add","parent":"/body/p[1]","type":"bookmark","props":{"name":""}},
        {"command":"add","parent":"/body/p[999]","type":"footnote","props":{"text":"absent"}},
        {"command":"add","parent":"/header[50]","type":"paragraph","props":{"align":"left"}},
        {"command":"remove","path":"/body/p[999]"}
    ]"#,
    );
    for bad in rejected {
        for i in [1, 2, 3, 4, 60, original.len()] {
            let mut items = original.clone();
            items.insert(i, bad.clone());
            let result = blank.batch_with(&items, &options).unwrap();
            assert!(matches!(&result.value()[i], ItemResult::Failed(e) if e.item()==Some(i)));
            assert!(bytes(result.file()) == bytes(expected.file()));
        }
    }
}

#[test]
fn a_short_paragraph_cannot_bypass_its_own_staging_limit_in_a_group() {
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_staged_bytes(16)
        .unwrap()
        .build()
        .unwrap();
    let blank = create(FileFormat::Rtf).unwrap();
    let items = commands(
        r#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"A"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"B"}}
    ]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new()
            .mode(mode)
            .edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
        for n in [2, 3] {
            let error = blank.batch_with(&items[..n], &options).unwrap_err();
            assert_eq!((error.code(), error.item()), (Code::LimitExceeded, Some(1)));
        }
    }
}

#[test]
fn multiple_rejected_additions_keep_one_body_publication() {
    let blank = create(FileFormat::Rtf).unwrap();
    for invalid in [
        r#"{"command":"add","parent":"/body","type":"paragraph","props":{"align":"bogus"}}"#,
        r#"{"command":"add","parent":"/body/p[999]","type":"run","props":{"text":"absent"}}"#,
        r#"{"command":"add","parent":"/body/p[1]","type":"bookmark","props":{"name":""}}"#,
    ] {
        let mut script = vec![META.to_owned()];
        for i in 1..=32 {
            script.push(PARA.to_owned());
            script.push(RUN.replace("[1]", &format!("[{i}]")));
            if i % 4 == 0 {
                script.push(invalid.to_owned());
            }
        }
        let json = format!("[{}]", script.join(","));
        let result = blank.batch(commands(&json), BatchMode::BestEffort).unwrap();
        assert_eq!(
            result
                .value()
                .iter()
                .filter(|r| matches!(r, ItemResult::Failed(_)))
                .count(),
            8
        );
        assert_eq!(result.file().text().unwrap(), "After\n".repeat(32));
        assert_eq!(result.diagnostics().commits(), 1, "{invalid}");
    }
}
