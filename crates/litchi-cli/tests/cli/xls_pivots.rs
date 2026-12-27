//! Loss of a live BIFF pivot is visible in both CLI output modes.
use super::{arg, expect, fixture};

#[test]
fn xls_conversion_names_pivot_losses_without_duplicating_xlsb_warnings() {
    let dir = tempfile::tempdir().unwrap();
    let source = fixture("microsoft-office/excel/excel-pivot-controls.xls");
    for extension in ["ods", "xlsb"] {
        let output = dir.path().join(format!("converted.{extension}"));
        let result = expect(0, ["convert", arg(&source), arg(&output), "--json"]).json();
        let warnings = result["warnings"].as_array().unwrap();
        let mut pivots = warnings.iter().filter(|w| w["category"] == "pivots");
        assert_eq!(pivots.next().unwrap()["location"]["sheet"], 1);
        assert!(pivots.next().is_none());
    }
    let output = dir.path().join("plain.ods");
    let result = expect(0, ["convert", arg(&source), arg(&output)]);
    assert!(
        result.stdout.contains("warning Pivots"),
        "{}",
        result.stdout
    );
}
