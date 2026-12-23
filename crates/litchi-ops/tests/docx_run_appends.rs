//! Paragraphs and runs added in a row share one native DOCX edit.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::batch::{self, SourceLimits};
use litchi_ops::{BatchItem, BatchMode, File, ItemResult};

fn items(json: &str) -> Vec<BatchItem<'_>> {
    batch::from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap()
}

fn blank() -> File {
    litchi_ops::create(FileFormat::Docx).unwrap()
}

/// Every item in a transaction of its own.
fn one_by_one(items: &[BatchItem<'_>]) -> (File, Vec<Option<String>>) {
    let mut file = blank();
    let mut paths = Vec::new();
    for item in items {
        let commit = file.batch([item.clone()], BatchMode::Atomic).unwrap();
        paths.extend(added(commit.value()));
        file = commit.file().clone();
    }
    (file, paths)
}

fn added(results: &[ItemResult]) -> Vec<Option<String>> {
    results
        .iter()
        .map(|result| match result {
            ItemResult::Applied(applied) => applied.path.as_ref().map(ToString::to_string),
            _ => panic!("the item failed"),
        })
        .collect()
}

const MIXED: &str = r##"[
    {"command":"add","parent":"/body","type":"paragraph"},
    {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"a & b","bold":true,"shading":"#FFFFFF"}},
    {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":" tail\n","font.latin":"Arial","size":"10.5pt"}},
    {"command":"add","parent":"/body","type":"paragraph","props":{"align":"center","text":"title"}},
    {"command":"add","parent":"/body/p[2]","type":"run"},
    {"command":"add","parent":"/body","type":"paragraph","props":{"text":"plain"}},
    {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"late"}},
    {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":2}},
    {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"run","props":{"text":"cell"}},
    {"command":"add","parent":"/body","type":"paragraph","props":{"style":"Heading1"}},
    {"command":"add","parent":"/body/p[4]","type":"run","props":{"text":"after the table","kern":28}},
    {"command":"set","path":"/body/p[4]/r[1]","props":{"italic":true}},
    {"command":"add","parent":"/body/p[4]","type":"run","props":{"text":"!"}}
]"##;

#[test]
fn grouped_additions_write_the_bytes_and_paths_of_single_ones() {
    let items = items(MIXED);
    let (expected, paths) = one_by_one(&items);
    let source = blank();
    let commit = source
        .batch(items.iter().cloned(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(added(commit.value()), paths);
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        expected.to_bytes().unwrap()
    );
    assert!(commit.diagnostics().commits() < items.len());
    let undone = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), source.to_bytes().unwrap());
}

#[test]
fn a_bad_run_names_its_own_item() {
    let mut items = items(MIXED);
    items.truncate(2);
    let source = blank();
    for bad in [
        r#"[{"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"x","kern":-1}}]"#,
        r#"[{"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"x","sparkle":"1"}}]"#,
        r#"[{"command":"add","parent":"/body/p[2]","type":"run","props":{"text":"x"}}]"#,
    ] {
        let mut items = items.clone();
        items.extend(self::items(bad));
        let error = source.batch(items, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(2), "{error}");
    }
}

fn shaded(path: &str, text: &str) -> String {
    format!(
        r##"{{"command":"add","parent":"{path}","type":"run","props":{{"font.latin":"Arial","font.cs":"Arial","color":"#222222","size":"10.5pt","shading":"#FFFFFF","text":"{text}"}}}}"##
    )
}

#[test]
fn many_formatted_runs_stay_within_the_history_limit() {
    let text = "Lorem ipsum dolor sit amet ".repeat(4);
    let mut commands = Vec::new();
    for paragraph in 1..=1500 {
        commands.push(r#"{"command":"add","parent":"/body","type":"paragraph"}"#.to_owned());
        for _ in 0..2 {
            commands.push(shaded(&format!("/body/p[{paragraph}]"), &text));
        }
    }
    let json = format!("[{}]", commands.join(","));
    let commit = blank().batch(items(&json), BatchMode::Atomic).unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    assert_eq!(commit.file().query("run").unwrap().count(), 3000);
}

#[test]
fn cell_runs_are_charged_for_what_they_insert() {
    let rows = 40;
    let mut commands = vec![format!(
        r#"{{"command":"add","parent":"/body","type":"table","props":{{"rows":{rows},"cols":4}}}}"#
    )];
    for row in 1..=rows {
        for cell in 1..=4 {
            commands.push(shaded(
                &format!("/body/tbl[1]/tr[{row}]/tc[{cell}]/p[1]"),
                "cell",
            ));
        }
    }
    let json = format!("[{}]", commands.join(","));
    let commit = blank().batch(items(&json), BatchMode::Atomic).unwrap();
    // The table charges the document before and after it, each run its bytes.
    assert!(commit.diagnostics().snapshot_bytes() < 300_000);
}

#[test]
fn paragraphs_after_a_table_join_one_edit() {
    let table =
        r#"[{"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1}}]"#;
    let source = blank().batch(items(table), BatchMode::Atomic).unwrap();
    let source = source.file();
    let commands = items(
        r#"[{"command":"add","parent":"/body","type":"p","props":{"text":"a"}},{"command":"add","parent":"/body","type":"p","props":{"text":"b"}}]"#,
    );
    let first = source.apply(&commands[0]).unwrap();
    let second = first.file().apply(&commands[1]).unwrap();
    let commit = source.batch(commands, BatchMode::Atomic).unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    assert!(
        commit.diagnostics().snapshot_bytes()
            < first.diagnostics().snapshot_bytes() + second.diagnostics().snapshot_bytes()
    );
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        second.file().to_bytes().unwrap()
    );
}
#[test]
fn cell_run_appends_preserve_paths_bytes_and_undo_across_barriers() {
    let batch = items(
        r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":2}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"run","props":{"text":"a & b","bold":true}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"run","props":{"text":"two","italic":true}},
        {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]/p[1]/r[2]","props":{"italic":true}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"run","props":{"text":"third"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[2]/p[1]","type":"run","props":{"text":"another"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[2]/p[1]","type":"run","props":{"text":"!"}}
    ]"#,
    );
    let (expected, paths) = one_by_one(&batch);
    let source = blank();
    let commit = source
        .batch(batch.iter().cloned(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(added(commit.value()), paths);
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        expected.to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn cell_run_group_is_one_edit_and_reports_the_failing_item() {
    let source = blank()
        .batch(
            items(r#"[{"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1}}]"#),
            BatchMode::Atomic,
        )
        .unwrap();
    let commands = items(
        r#"[
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"run","props":{"text":"First"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"run","props":{"text":"Second"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"run","props":{"text":"\u0001"}},
        {"command":"add","parent":"/body/tbl[1]/tr[1]/tc[1]/p[1]","type":"run","props":{"text":"Last"}}
    ]"#,
    );
    let valid = source
        .file()
        .batch(&commands[..2], BatchMode::Atomic)
        .unwrap();
    assert_eq!(valid.diagnostics().commits(), 1);
    let error = source
        .file()
        .batch(&commands, BatchMode::Atomic)
        .unwrap_err();
    assert_eq!(error.item(), Some(2), "{error}");
}
