//! An unsupported function can be skipped independently of cell formatting.
use super::{arg, expect, json, scratch};

#[test]
fn formula_warnings_retain_the_wire_key_and_other_edits() {
    let dir = tempfile::tempdir().unwrap();
    let input = dir.path().join("ops.json");
    let key = "FoRmUlA";
    let target = "/Sheet1/C1";
    for mode in ["set", "batch", "best"] {
        let path = scratch(dir.path(), &format!("{mode}.xlsb"), None);
        let value = "_xlfn.XLOOKUP(1,A1:A2,B1:B2)";
        let assignment = format!("{key}={value}");
        let mut args = if mode == "set" {
            vec![
                "set",
                arg(&path),
                target,
                "--prop",
                &assignment,
                "--prop",
                "bold=true",
            ]
        } else {
            let ops = json!([
                {"command":"set","path":"/Sheet1/A1","props":{"value":"3"}},
                {"command":"set","path":target,"props":{"bold":"true",(key):value}}
            ]);
            std::fs::write(&input, ops.to_string()).unwrap();
            vec!["batch", arg(&path), "--input", arg(&input)]
        };
        if mode == "best" {
            args.push("--best-effort");
        }
        args.extend(["--unsupported", "warn", "--json"]);
        let result = expect(9, args).json();
        let warning = &result["results"][usize::from(mode != "set")]["warnings"][0];
        assert_eq!(warning["property"], key);
        assert_eq!(warning["code"], "unsupported_property");
        assert!(warning.to_string().contains("XLOOKUP"));
        let got = expect(0, ["get", arg(&path), target, "--json"]).json();
        assert_eq!(got["format"]["font.bold"], true);
        assert!(got["format"].get("formula").is_none());
    }
}

#[test]
fn malformed_calls_never_apply_a_sibling_property() {
    let dir = tempfile::tempdir().unwrap();
    let input = dir.path().join("batch.json");
    let target = "/Sheet1/C1";
    let key = "FoRmUlA";
    for (index, value) in [
        "XLOOKUP(",
        "XLOOKUP(1,A1:A2,B1:B2)+",
        "SUM(_xlfn.XLOOKUP(1,A1:A2,B1:B2),1+)",
    ]
    .into_iter()
    .enumerate()
    {
        for mode in ["set", "batch", "best"] {
            let path = scratch(dir.path(), &format!("{mode}-{index}.xlsb"), None);
            let before = std::fs::read(&path).unwrap();
            let assignment = format!("{key}={value}");
            let mut args = if mode == "set" {
                vec![
                    "set",
                    arg(&path),
                    target,
                    "--prop",
                    &assignment,
                    "--prop",
                    "bold=true",
                ]
            } else {
                let ops = json!([
                    {"command":"set","path":"/Sheet1/A1","props":{"value":"3"}},
                    {"command":"set","path":target,"props":{"bold":"true",(key):value}}
                ]);
                std::fs::write(&input, ops.to_string()).unwrap();
                vec!["batch", arg(&path), "--input", arg(&input)]
            };
            if mode == "best" {
                args.push("--best-effort");
            }
            args.extend(["--unsupported", "warn", "--json"]);
            let result = expect(if mode == "best" { 9 } else { 4 }, args);
            let error = if mode == "best" {
                let got = expect(0, ["get", arg(&path), target, "--json"]).json();
                assert_ne!(got["format"]["font.bold"], true);
                result.json()["results"][1].clone()
            } else {
                assert_eq!(std::fs::read(&path).unwrap(), before);
                serde_json::from_str(&result.stderr).unwrap()
            };
            assert_eq!(error["code"], "invalid_value");
            assert_eq!(error["property"], key);
        }
    }
}
