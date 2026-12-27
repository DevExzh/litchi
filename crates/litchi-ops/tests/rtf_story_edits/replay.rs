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
