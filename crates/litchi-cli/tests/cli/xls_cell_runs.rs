//! Failed batch items identify the offending XLS key in the text report.

use super::{arg, expect};

#[test]
fn invalid_runs_in_best_effort_name_the_supplied_key() {
    let dir = tempfile::tempdir().unwrap();
    let book = dir.path().join("book.xls");
    let input = dir.path().join("items.json");
    expect(0, ["create", arg(&book)]);
    std::fs::write(
        &input,
        r#"[{"command":"set","path":"/Sheet1/A1","props":{"RuNs":"[]","font.bold":true}}]"#,
    )
    .unwrap();
    let before = std::fs::read(&book).unwrap();
    let report = expect(
        9,
        [
            "batch",
            arg(&book),
            "--input",
            arg(&input),
            "--best-effort",
            "--unsupported",
            "warn",
        ],
    );
    assert!(
        report.stdout.contains("error[invalid_value]"),
        "{}",
        report.stdout
    );
    assert!(report.stdout.contains("RuNs"), "{}", report.stdout);
    assert_eq!(std::fs::read(&book).unwrap(), before);
}
