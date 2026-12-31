//! Equation omissions are visible even outside the body.
use std::process::Command;

#[test]
fn text_warns_once_with_the_first_location() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("math.rtf");
    std::fs::write(
        &path,
        br"{\rtf1{\header H{\mmath{\mr a}}}A{\mmath{\mr b}}B}",
    )
    .unwrap();
    let output = Command::new(env!("CARGO_BIN_EXE_litchi"))
        .arg("view")
        .arg(path)
        .arg("text")
        .output()
        .unwrap();
    assert!(output.status.success());
    assert_eq!(String::from_utf8(output.stdout).unwrap().trim(), "AB");
    let warning = String::from_utf8(output.stderr).unwrap();
    assert_eq!(
        warning.matches("2 native RTF equations").count(),
        1,
        "{warning}"
    );
    assert!(
        warning.contains("header") && warning.contains("/equation[1]"),
        "{warning}"
    );
}

#[test]
fn rtf_conversion_reports_omissions_in_field_results_and_notes() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("source.rtf");
    let input = concat!(
        r#"{\rtf1\ftnbj A{\field{\*\fldinst HYPERLINK "https://example.org"}"#,
        r"{\fldrslt lead {\mmath{\mr x}} trail}}B\chftn{\footnote\chftn C{\mmath{\mr y}}}}",
    );
    std::fs::write(&path, input).unwrap();
    for extension in ["docx", "doc", "odt"] {
        let target = dir.path().join(format!("converted.{extension}"));
        let result = Command::new(env!("CARGO_BIN_EXE_litchi"))
            .arg("convert")
            .arg(&path)
            .arg(&target)
            .arg("--json")
            .output()
            .unwrap();
        assert!(
            result.status.success(),
            "{extension} {}",
            String::from_utf8_lossy(&result.stderr)
        );
        let json: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
        let warning = &json["warnings"][0];
        // DOC stores equations only in body paragraphs. DOCX and ODT
        // also keep the note equation, leaving just the field result.
        let omitted = if extension == "doc" { 2 } else { 1 };
        assert_eq!(warning["count"], omitted, "{extension} {json}");
        assert!(warning.to_string().contains("field result"), "{json}");
    }
}

#[test]
fn doc_warns_about_equations_the_writer_cannot_encode() {
    let dir = tempfile::tempdir().unwrap();
    let source = dir.path().join("source.rtf");
    std::fs::write(
        &source,
        br"{\rtf1 A{\mmath{\mr \u-10179?\u-8704?}}B{\mmath{\mr x}}C}",
    )
    .unwrap();
    let result = Command::new(env!("CARGO_BIN_EXE_litchi"))
        .arg("convert")
        .arg(source)
        .arg(dir.path().join("output.doc"))
        .arg("--json")
        .output()
        .unwrap();
    assert!(result.status.success());
    let json: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
    let warnings = json["warnings"].as_array().unwrap();
    assert_eq!(warnings.len(), 1, "{json}");
    assert_eq!(warnings[0]["category"], "equations");
    assert_eq!(warnings[0]["severity"], "dropped");
    assert_eq!(warnings[0]["reason"]["kind"], "equation_conversion_failed");
}
