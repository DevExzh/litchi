//! Row and column edits before and after changes to reports in one batch.
use super::*;

pub(super) const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];
const ADD_ROW: &str = r#"{"command":"add","parent":"/Sheet1","type":"row","index":0}"#;
const REMOVE_ROW: &str = r#"{"command":"remove","path":"/Sheet1/row[3]"}"#;
const MOVE_ROW: &str = r#"{"command":"move","path":"/Sheet1/row[3]","index":3}"#;
const ADD_COLUMN: &str = r#"{"command":"add","parent":"/Sheet1","type":"col","index":0}"#;
const REMOVE_COLUMN: &str = r#"{"command":"remove","path":"/Sheet1/col[D]"}"#;
const REBUILD: &str =
    r#"{"command":"set","path":"/Sheet1/pivottable[1]","props":{"values":"Amount:max"}}"#;
const REMOVE: &str = r#"{"command":"remove","path":"/Sheet1/pivottable[1]"}"#;

fn create(source: &str) -> String {
    format!(
        r#"{{"command":"add","parent":"/Sheet1","type":"pivottable","props":{{"source":"{source}","rows":"Region","values":"Amount","position":"H10"}}}}"#
    )
}

fn commit(file: &File, commands: &[&str], mode: BatchMode) -> litchi_ops::BatchCommit {
    let script = format!("[{}]", commands.join(","));
    let items = batch::from_bytes(script.as_bytes(), &batch::SourceLimits::default()).unwrap();
    file.batch(items, mode)
        .unwrap_or_else(|e| panic!("{mode:?} {script}: {e}"))
}

/// Run a batch whose commands all succeed. It gives the file that single
/// commands give, and its undo gives the first file back.
pub(super) fn run(file: &File, commands: &[&str], mode: BatchMode) -> File {
    let commit = commit(file, commands, mode);
    for result in commit.value() {
        assert!(
            matches!(result, litchi_ops::ItemResult::Applied(_)),
            "{mode:?} {commands:?}: {result:?}"
        );
    }
    let bytes = commit.file().to_bytes().unwrap();
    let mut single = file.clone();
    for command in commands {
        single = self::commit(&single, &[command], mode).into_file();
    }
    assert!(single.to_bytes().unwrap() == bytes, "{mode:?} {commands:?}");
    undone(&commit, file);
    litchi_ops::open_bytes(bytes).unwrap()
}

fn undone(commit: &litchi_ops::BatchCommit, file: &File) {
    let undo = commit.patch().inverse().apply(commit.file()).unwrap();
    assert!(undo.to_bytes().unwrap() == file.to_bytes().unwrap());
}

fn no_pivot_parts(file: &File) {
    let package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    assert!(
        !package
            .iter_parts()
            .any(|p| p.partname().as_str().contains("/pivot"))
    );
}

#[test]
fn lines_move_after_the_last_report_is_removed() {
    let file = reports();
    for mode in MODES {
        for (edit, at, value) in [
            (ADD_ROW, "C4", "40"),
            (REMOVE_ROW, "C3", "20"),
            (MOVE_ROW, "C4", "40"),
            (ADD_COLUMN, "D3", "40"),
            (REMOVE_COLUMN, "C3", "40"),
        ] {
            let next = run(&file, &[REBUILD, REMOVE, REMOVE, edit], mode);
            assert_eq!(prop(&next, &format!("/Sheet1/{at}"), "display"), value);
            no_pivot_parts(&next);
        }
    }
}

#[test]
fn a_report_is_created_rebuilt_and_removed_between_line_edits() {
    let file = reports();
    for mode in MODES {
        for (edit, source, second) in [
            (ADD_ROW, "A2:D5", "C4"),
            (ADD_COLUMN, "B1:E4", "D3"),
            (MOVE_ROW, "A1:D4", "C4"),
        ] {
            let add = create(source);
            let rebuilt = run(&file, &[REMOVE, REMOVE, edit, &add, REBUILD], mode);
            assert_eq!(prop(&rebuilt, FIRST, "source"), format!("Sheet1!{source}"));
            assert_eq!(prop(&rebuilt, FIRST, "values"), "Amount:max");
            assert_eq!(prop(&rebuilt, "/Sheet1/I13", "display"), "40");

            let all = [
                REMOVE, REMOVE, edit, &add, REBUILD, REMOVE, ADD_ROW, ADD_ROW,
            ];
            let next = run(&file, &all, mode);
            // Two more rows lie above the cell.
            let row: u32 = second[1..].parse().unwrap();
            let moved = format!("/Sheet1/{}{}", &second[..1], row + 2);
            assert_eq!(prop(&next, &moved, "display"), "40", "{edit}");
            no_pivot_parts(&next);
        }
    }
}

#[test]
fn a_report_stops_line_edits_by_name_and_the_batch_goes_on() {
    let file = reports();
    let name = prop(&file, FIRST, "name");
    for edit in [ADD_ROW, REMOVE_ROW, MOVE_ROW, ADD_COLUMN, REMOVE_COLUMN] {
        let commands = [REBUILD, edit, REMOVE, edit, REMOVE, edit];
        let commit = commit(&file, &commands, BatchMode::BestEffort);
        for (at, result) in commit.value().iter().enumerate() {
            match (at, result) {
                (1 | 3, litchi_ops::ItemResult::Failed(e)) => {
                    assert_eq!(e.code(), Code::UnsupportedCapability);
                    assert!(e.message().contains("pivot table"), "{e}");
                    assert_eq!(e.message().contains(&name), at == 1, "{e}");
                },
                (0 | 2 | 4 | 5, litchi_ops::ItemResult::Applied(_)) => {},
                _ => panic!("{edit} {at}: {result:?}"),
            }
        }
        undone(&commit, &file);
        no_pivot_parts(commit.file());

        let script = format!("[{REBUILD},{edit}]");
        let items = batch::from_bytes(script.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let before = file.to_bytes().unwrap();
        assert!(file.batch(items, BatchMode::Atomic).is_err());
        assert!(file.to_bytes().unwrap() == before);
    }
}

#[test]
fn results_that_depended_on_a_report_are_calculated_or_refused() {
    let formula = |text: &str| {
        format!(
            r#"{{"command":"set","path":"/Sheet1/M1","props":{{"formula":{}}}}}"#,
            serde_json::to_string(text).unwrap()
        )
    };
    let file = reports();
    // The formula reads cells of the present report.
    for text in ["SUM(G12:G14)", r#"GETPIVOTDATA("Amount",F10)"#] {
        let set = formula(text);
        let commit = commit(&file, &[&set, REMOVE_ROW], BatchMode::BestEffort);
        let litchi_ops::ItemResult::Failed(e) = &commit.value()[1] else {
            panic!("{text}")
        };
        assert!(e.message().contains("pivot table"), "{e}");
    }
    let cell = r#"{"command":"set","path":"/Sheet1/G12","props":{"value":5}}"#;
    let other = r#"{"command":"set","path":"/Sheet1/G13","props":{"value":7}}"#;
    let remove = r#"{"command":"remove","path":"/Sheet1/row[13]"}"#;
    for mode in MODES {
        let set = formula("SUM(G10:G14)");
        let next = run(&file, &[REMOVE, REMOVE, cell, other, &set, remove], mode);
        assert_eq!(prop(&next, "/Sheet1/M1", "formula"), "SUM(G10:G13)");
        assert_eq!(prop(&next, "/Sheet1/M1", "cachedValue"), "5");
    }
    let set = formula(r#"GETPIVOTDATA("Amount",F10)"#);
    let commands = [REMOVE, REMOVE, &set, REMOVE_ROW];
    let commit = commit(&file, &commands, BatchMode::BestEffort);
    let litchi_ops::ItemResult::Failed(e) = &commit.value()[3] else {
        panic!("the formula reads a cell that moves")
    };
    assert_eq!(e.code(), Code::UnsupportedCapability);
    assert!(e.message().contains("Sheet1!M1"), "{e}");
    undone(&commit, &file);
}
