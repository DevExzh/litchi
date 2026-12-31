//! Completed merge warnings and skipped merge properties have different outcomes.
use super::{arg, expect, scratch};

#[test]
fn completed_merge_is_not_listed_as_skipped() {
    let dir = tempfile::tempdir().unwrap();
    for batch in [false, true] {
        let file = scratch(
            dir.path(),
            "merge.xlsx",
            Some("poi/test-data/spreadsheet/chart_sheet.xlsx"),
        );
        let path = arg(&file);
        let done = if batch {
            expect(
                9,
                [
                    "batch",
                    path,
                    "--commands",
                    r#"[{"command":"set","path":"/Sheet1/A1:C1","props":{"MeRgE":true}}]"#,
                ],
            )
        } else {
            expect(9, ["set", path, "/Sheet1/A1:C1", "--prop", "MeRgE=true"])
        };
        assert!(
            done.stdout.contains("B1") && !done.stdout.contains("skipped"),
            "{}",
            done.stdout
        );
        let skipped = expect(
            9,
            [
                "set",
                path,
                "/Sheet1/A1:B1",
                "--prop",
                "MeRgE=false",
                "--unsupported",
                "warn",
            ],
        );
        assert!(
            skipped.stdout.contains("skipped: MeRgE"),
            "{}",
            skipped.stdout
        );
    }
}
