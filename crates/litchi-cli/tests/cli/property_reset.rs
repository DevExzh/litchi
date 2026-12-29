//! The CLI and a JSON null share the same reset and warning paths.
use super::{arg, expect, fixture, text_of};
use serde_json::json;

#[test]
fn clear_keeps_strings_literal_and_does_not_write_an_absent_override() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("words.docx");
    let f = arg(&file);
    let path = "/body/p[1]/r[1]";
    expect(0, ["create", f]);
    expect(
        0,
        [
            "add",
            f,
            "/body",
            "--type",
            "p",
            "--prop",
            "text=before",
            "--prop",
            "bold=true",
        ],
    );
    for literal in ["none", "null"] {
        expect(
            0,
            [
                "set",
                f,
                path,
                "--clear",
                "bold",
                "--prop",
                &format!("text={literal}"),
            ],
        );
        assert_eq!(text_of(&file, path), json!(literal));
        let bytes = std::fs::read(&file).unwrap();
        let result = expect(
            0,
            [
                "set", f, path, "--clear", "bold", "--clear", "italic", "--json",
            ],
        );
        assert_eq!(result.json()["results"][0]["changed"], false);
        for args in [
            ["--prop", "bold=true", "--clear", "Bold"],
            ["--clear", "Bold", "--prop", "bold=true"],
            ["--clear", "Bold", "--clear", "bold"],
        ] {
            expect(4, ["set", f, path].into_iter().chain(args));
        }
        assert_eq!(std::fs::read(&file).unwrap(), bytes);
    }
}

#[test]
fn unremovable_table_flag_is_named_and_invalid_values_still_fail() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("layout.docx");
    let f = arg(&file);
    let path = "/body/tbl[1]";
    for mode in ["set", "--atomic", "--best-effort"] {
        std::fs::copy(
            fixture("microsoft-office/word/word-tables-layout.docx"),
            &file,
        )
        .unwrap();
        for invalid in [false, true] {
            let before = std::fs::read(&file).unwrap();
            let (name, value) = if invalid {
                ("rowBandSize", "-1")
            } else {
                ("caption", "none")
            };
            let batch =
                json!([{"command":"set","path":path,"props":{"FIRSTcolumn":null,(name):value}}])
                    .to_string();
            let prop = format!("{name}={value}");
            let args = if mode == "set" {
                vec!["set", f, path, "--clear", "FIRSTcolumn", "--prop", &prop]
            } else {
                vec!["batch", f, mode, "--commands", &batch]
            };
            let status = if invalid && mode != "--best-effort" {
                4
            } else {
                9
            };
            let result = expect(
                status,
                args.into_iter().chain(["--unsupported", "warn", "--json"]),
            );
            if invalid {
                assert!(format!("{}{}", result.stderr, result.stdout).contains("invalid_value"));
                assert_eq!(std::fs::read(&file).unwrap(), before);
            } else {
                let report = result.json();
                let warning = &report["results"][0]["warnings"][0];
                assert_eq!(warning["code"], "unsupported_property");
                assert_eq!(warning["property"], "FIRSTcolumn");
                let node = expect(0, ["get", f, path, "--json"]).json();
                assert_eq!(node["format"]["caption"], "none");
            }
        }
    }
}
