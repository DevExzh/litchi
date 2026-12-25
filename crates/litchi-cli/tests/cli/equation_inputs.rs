//! `formula` on an equation, in builds that write LaTeX and builds that do not.
use super::{arg, expect, json, litchi, scratch};

const EQUATION: &str = "/slide[1]/shape[1]/equation[1]";

/// The command line alone is built without equation writing, but a build of
/// the whole workspace with all features turns it on. The formula is written
/// or skipped by name; it never disappears silently.
#[test]
fn a_formula_is_written_or_skipped_by_name() {
    let dir = tempfile::tempdir().unwrap();
    let source = scratch(
        dir.path(),
        "equation.pptx",
        Some("libreoffice-core/oox/qa/unit/data/import-mce.pptx"),
    );
    let out = dir.path().join("out.pptx");
    let run = litchi([
        "set",
        arg(&source),
        EQUATION,
        "--prop",
        "Formula=y",
        "--unsupported",
        "warn",
        "--out",
        arg(&out),
        "--json",
    ]);
    let result = &run.json()["results"][0];
    match run.status {
        0 => {
            assert!(result.get("warnings").is_none(), "{result}");
            let equation = expect(0, ["get", arg(&out), EQUATION, "--json"]).json();
            let omml = equation["format"]["omml"]
                .as_str()
                .unwrap_or_else(|| panic!("no equation source: {equation}"));
            assert!(omml.contains(">y<"), "{omml}");
        },
        9 => {
            let warning = &result["warnings"][0];
            assert_eq!(warning["code"], json!("unsupported_property"));
            assert_eq!(warning["property"], json!("Formula"));
        },
        status => panic!("unexpected status {status}: {}{}", run.stdout, run.stderr),
    }
}
