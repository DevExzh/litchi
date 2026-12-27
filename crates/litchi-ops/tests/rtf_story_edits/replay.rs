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
