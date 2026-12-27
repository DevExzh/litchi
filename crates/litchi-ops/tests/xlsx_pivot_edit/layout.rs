//! A dump that adds a pivot table also writes the layout of its sheet.
use super::*;

#[test]
fn merges_notes_and_protection_join_a_pivot_with_merged_labels() {
    let request = PIVOT
        .replace(
            "\"cols\":\"Year\"",
            "\"layout\":\"tabular\",\"mergeLabels\":true",
        )
        .replace("\"rows\":\"Region\"", "\"rows\":\"Region,Year\"");
    let file = run(&sales(), &format!("[{request}]"));
    let file = run(
        &file,
        r#"[{"command":"set","path":"/Report","props":{"merge":"K2:L3"}},
        {"command":"set","path":"/Report","props":{"freeze":"A2"}},
        {"command":"set","path":"/Report/col[B]","props":{"width":21}},
        {"command":"set","path":"/Report/2:9","props":{"height":19}},
        {"command":"set","path":"/Report/40:900","props":{"height":22}},
        {"command":"add","parent":"/Report","type":"comment","props":{"ref":"K9","text":"Checked"}},
        {"command":"add","parent":"/Report","type":"validation","props":{"ref":"K5:K8","type":"whole","formula1":"1","formula2":"9"}},
        {"command":"set","path":"/Report","props":{"protect":true}}]"#,
    );
    let dump = file.dump().unwrap();
    let warned = |what| {
        let mut warnings = dump.warnings().iter();
        warnings.any(|w| w.message().contains(what))
    };
    assert!(!warned("pivot tables") && !warned("merged ranges"));
    let sheet = part(&file, "/xl/worksheets/sheet2.xml");
    let own = sheet.matches("<mergeCell ").count();
    assert!(own > 1, "{sheet}");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let blank = litchi_ops::create(FileFormat::Xlsx).unwrap();
        let replay = blank.batch(dump.items(), mode).unwrap();
        let failed = |result: &ItemResult| matches!(result, ItemResult::Failed(_));
        assert!(!replay.value().iter().any(failed));
        let replay = replay.into_file();
        assert_eq!(cells(&file, "B2:G14"), cells(&replay, "B2:G14"));
        assert_eq!(prop(&replay, PATH, "mergeLabels").as_deref(), Some("true"));
        let sheet = part(&replay, "/xl/worksheets/sheet2.xml");
        assert_eq!(sheet.matches("<mergeCell ").count(), own);
        for kept in [
            "K2:L3",
            "<sheetProtection",
            "<dataValidation ",
            "ht=\"22\"",
            "width=\"21\"",
        ] {
            assert!(sheet.contains(kept), "{kept}: {sheet}");
        }
    }
}
