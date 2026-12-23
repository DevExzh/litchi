//! Drawing property diagnostics and warning retries through the command line.
use super::{arg, expect, json, scratch};

#[test]
fn retries_name_the_wire_key_and_keep_the_other_assignments() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "effects.xlsx", None);
    let input = dir.path().join("ops.json");
    let target = "/Sheet1/shape[1]";
    expect(
        0,
        [
            "add",
            arg(&path),
            "/Sheet1",
            "--type",
            "shape",
            "--prop",
            "name=test",
        ],
    );
    let before = std::fs::read(&path).unwrap();
    for (key, value, status) in [
        ("ShAdOw", "000000:4:45", 0),
        ("GlOw", "false", 0),
        ("Reflection", "Half", 0),
        ("gRadientFill", "RADIAL:FF0000-00FF00", 9),
        ("Hyperlink", "#Sheet1!A1", 9),
        ("Reflection", "33%", 9),
        ("softEDGE", "-1", 4),
        ("GLOW", "bad-color", 4),
        ("reflection", "101", 4),
        ("HyperLink", "https://example.org/\tinvalid", 4),
    ] {
        for mode in ["set", "batch", "best"] {
            std::fs::write(&path, &before).unwrap();
            let assignment = format!("{key}={value}");
            let mut args = if mode == "set" {
                vec![
                    "set",
                    arg(&path),
                    target,
                    "--prop",
                    &assignment,
                    "--prop",
                    "alt=ok",
                ]
            } else {
                let ops = json!([
                    {"command":"set","path":target,"props":{"name":"other"}},
                    {"command":"set","path":target,"props":{(key):value,"alt":"ok"}}
                ]);
                std::fs::write(&input, ops.to_string()).unwrap();
                vec!["batch", arg(&path), "--input", arg(&input)]
            };
            if mode == "best" {
                args.push("--best-effort");
            }
            args.extend(["--unsupported", "warn", "--json"]);
            let result = expect(
                if status == 4 && mode == "best" {
                    9
                } else {
                    status
                },
                args,
            );
            let i = usize::from(mode != "set");
            if status == 4 {
                let err = if mode == "best" {
                    result.json()["results"][i].clone()
                } else {
                    serde_json::from_str(&result.stderr).unwrap()
                };
                assert_eq!(err["code"], "invalid_value");
                assert_eq!(err["property"], key);
            } else if status == 9 {
                let report = result.json();
                let warning = &report["results"][i]["warnings"][0];
                assert_eq!(warning["code"], "unsupported_property");
                assert_eq!(warning["property"], key);
            }
            let got = expect(0, ["get", arg(&path), target, "--json"]).json();
            assert_eq!(
                got["format"]["alt"].as_str(),
                (status != 4).then_some("ok"),
                "{mode} {key}"
            );
            if mode != "set" {
                assert_eq!(
                    got["format"]["name"] == "other",
                    status != 4 || mode == "best"
                );
            }
        }
    }
}
