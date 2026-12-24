//! XLSB conversion reports skipped worksheet objects without repeating every cell.

use super::{arg, expect, fixture};

#[test]
fn xlsb_losses_are_named_once_per_sheet_and_kind() {
    let dir = tempfile::tempdir().unwrap();
    let source = fixture("ooxml/xlsx/StructuredRefs-lots-with-lookups.xlsx");
    let output = dir.path().join("converted.xlsb");
    let result = expect(0, ["convert", arg(&source), arg(&output), "--json"]).json();
    let warnings = result["warnings"].as_array().unwrap();
    let mut seen = std::collections::BTreeSet::new();
    for warning in warnings {
        assert!(seen.insert((
            warning["location"]["sheet"].as_u64(),
            warning["category"].as_str().unwrap(),
        )));
    }
    assert!(seen.iter().any(|(_, kind)| *kind == "worksheet_tables"));
    assert!(seen.iter().filter(|(_, kind)| *kind == "formulas").count() >= 2);
    assert!(seen.iter().any(|(_, kind)| *kind == "data_validation"));

    let source = fixture("ooxml/xlsx/NewStyleConditionalFormattings.xlsx");
    let output = dir.path().join("conditional.xlsb");
    let text = expect(0, ["convert", arg(&source), arg(&output)]).stdout;
    assert!(text.contains("warning ConditionalFormatting"), "{text}");
}
