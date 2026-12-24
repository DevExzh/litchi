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
    assert_eq!(
        warnings
            .iter()
            .map(|w| w["count"].as_u64().unwrap())
            .sum::<u64>(),
        result["findings_retained"].as_u64().unwrap()
            + result["findings_omitted"].as_u64().unwrap()
    );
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

#[test]
fn icon_direction_reads_excel_order_and_dump_names_the_omission() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("icons.xlsb");
    std::fs::copy(
        fixture("microsoft-office/excel/excel-conditional-drawings.xlsb"),
        &path,
    )
    .unwrap();
    let cf = "/sheet[1]/cf[3]";
    let props = || expect(0, ["get", arg(&path), cf, "--json"]).json()["format"].clone();
    assert_eq!(props()["iconset"], "3Arrows");
    assert!(props().get("reverse").is_none());
    let original = std::fs::read(&path).unwrap();
    expect(0, ["set", arg(&path), cf, "--prop", "reverse=false"]);
    assert_eq!(std::fs::read(&path).unwrap(), original);
    expect(0, ["set", arg(&path), cf, "--prop", "reverse=true"]);
    assert_eq!(props()["reverse"], true);
    let dump = dir.path().join("dump.json");
    let output = expect(0, ["dump", arg(&path), "--out", arg(&dump)]);
    assert_eq!(
        output
            .stderr
            .matches("conditional formatting on /sheet[1]")
            .count(),
        1,
        "{}",
        output.stderr
    );
    let contents = std::fs::read_to_string(&dump).unwrap();
    assert!(!contents.contains("reverse"));
}

#[test]
fn invalid_number_format_names_the_wire_key_and_rejects_the_whole_item() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("numbers.xlsb");
    expect(0, ["create", arg(&path)]);
    let original = std::fs::read(&path).unwrap();
    let key = "NuMbErFoRmAt";
    for value in ["\"unclosed".to_owned(), "0".repeat(256)] {
        for (target, other) in [
            ("/sheet[1]/A1", "bold=true"),
            ("/sheet[1]/col[A]", "width=12"),
        ] {
            let prop = format!("{key}={value}");
            for [a, b] in [[prop.as_str(), other], [other, prop.as_str()]] {
                let out = expect(
                    4,
                    [
                        "set",
                        arg(&path),
                        target,
                        "--prop",
                        a,
                        "--prop",
                        b,
                        "--unsupported",
                        "warn",
                        "--json",
                    ],
                );
                let error: serde_json::Value = serde_json::from_str(&out.stderr).unwrap();
                assert_eq!(error["code"], "invalid_value");
                assert_eq!(error["property"], key);
                assert_eq!(std::fs::read(&path).unwrap(), original);
            }
        }
    }
}
