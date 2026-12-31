//! An advisory about a saved sort key does not mean the sort was skipped.
use super::{arg, expect, json, scratch, text_of};

#[test]
fn sorting_by_a_saved_key_succeeds_with_a_warning() {
    let dir = tempfile::tempdir().unwrap();
    let input = dir.path().join("batch.json");
    std::fs::write(
        &input,
        json!([
            {"command":"set","path":"/Sheet1/C2","props":{"value":100}},
            {"command":"set","path":"/Sheet1/A2:E5","props":{"SoRt":"D asc"}}
        ])
        .to_string(),
    )
    .unwrap();
    for json in [false, true] {
        let file = scratch(
            dir.path(),
            "prices.xlsx",
            Some("microsoft-office/excel/excel-values-formulas-chart.xlsx"),
        );
        let mut args = vec!["batch", arg(&file), "--input", arg(&input)];
        if json {
            args.extend(["--best-effort", "--unsupported", "warn", "--json"]);
        }
        let run = expect(0, args);
        if json {
            let result = run.json();
            assert_eq!(result["results"][1]["warnings"][0]["property"], "SoRt");
            assert_eq!(result["summary"]["failed"], 0);
        } else {
            assert!(run.stderr.contains("saved result"), "{}", run.stderr);
            assert!(!run.stdout.contains("skipped: SoRt"), "{}", run.stdout);
        }
        assert_eq!(text_of(&file, "/Sheet1/A3"), "Tea");
    }
}
