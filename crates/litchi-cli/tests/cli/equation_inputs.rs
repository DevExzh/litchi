//! `formula` on equations of formats whose LaTeX this command does not write.
use super::{arg, expect, json, scratch};

#[test]
fn an_unwritable_formula_is_skipped_by_name() {
    let dir = tempfile::tempdir().unwrap();
    let source = scratch(
        dir.path(),
        "equation.pptx",
        Some("libreoffice-core/oox/qa/unit/data/import-mce.pptx"),
    );
    let out = dir.path().join("out.pptx");
    let run = expect(
        9,
        [
            "set",
            arg(&source),
            "/slide[1]/shape[1]/equation[1]",
            "--prop",
            "Formula=y",
            "--unsupported",
            "warn",
            "--out",
            arg(&out),
            "--json",
        ],
    );
    let warning = &run.json()["results"][0]["warnings"][0];
    assert_eq!(warning["code"], json!("unsupported_property"));
    assert_eq!(warning["property"], json!("Formula"));
}
