//! Chart changes and skipped properties produce distinct warnings.
use super::{arg, expect, fixture, json};

#[test]
fn chart_preview_warning_is_not_a_skipped_property() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("graph.ppt");
    std::fs::copy(fixture("poi/test-data/slideshow/bug61881.ppt"), &path).unwrap();
    let target = "/slide[27]/chart[1]";
    let result = expect(9, ["set", arg(&path), target, "--prop", "axisTitle=Cases"]);
    assert!(result.stderr.contains("warning[stale_preview]"));
    assert!(result.stdout.contains("slide preview is out of date"));
    assert!(!result.stdout.contains("skipped"));
    let same = expect(
        0,
        [
            "set",
            arg(&path),
            target,
            "--prop",
            "axisTitle=Cases",
            "--json",
        ],
    );
    assert!(same.json()["results"][0].get("warnings").is_none());
    for json_mode in [false, true] {
        let items = json!([
          {"command":"set","path":target,"props":{"axisMax":if json_mode {500} else {400},"chartType":"pie"}},
          {"command":"set","path":target,"props":{"name":"Chart"}}
        ]).to_string();
        let mut args = vec![
            "batch",
            arg(&path),
            "--commands",
            &items,
            "--unsupported",
            "warn",
        ];
        if json_mode {
            args.push("--json");
        }
        let report = expect(9, args);
        if json_mode {
            let value = report.json();
            let warnings = &value["results"][0]["warnings"];
            assert_eq!(warnings[0]["code"], "unsupported_property");
            assert_eq!(warnings[0]["property"], "chartType");
            assert_eq!(warnings[1]["code"], "stale_preview");
            assert!(warnings[1].get("property").is_none());
            assert!(value["results"][1].get("warnings").is_none());
        } else {
            assert!(
                report
                    .stdout
                    .contains("#0: ok (skipped: chartType) (slide preview is out of date)"),
                "{}",
                report.stdout
            );
            assert!(!report.stdout.contains('?'));
        }
    }
}
