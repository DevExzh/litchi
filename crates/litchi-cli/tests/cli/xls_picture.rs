//! Worksheet picture warning and error reporting at the CLI boundary.

use super::{arg, expect, fixture};
use serde_json::{Value, json};

const PIC: &str = "/sheet[1]/picture[1]";
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";

fn exercise(source: &str, action: &str, props: Value, key: &str, kept: Option<(&str, Value)>) {
    let dir = tempfile::tempdir().unwrap();
    let book = dir.path().join("test.xls");
    let input = dir.path().join("items.json");
    let file = arg(&book);
    let mut item = json!({"command":action, "props":props});
    if action == "add" {
        item["type"] = json!("picture");
        item["parent"] = json!("/sheet[1]");
    } else {
        item["path"] = json!(PIC);
    }
    std::fs::write(&input, json!([item]).to_string()).unwrap();
    for mode in ["single", "atomic", "best-effort"] {
        if action == "add" {
            expect(0, ["create", file]);
        } else {
            std::fs::copy(fixture(source), &book).unwrap();
        }
        let original = std::fs::read(&book).unwrap();
        let mut args: Vec<String> = vec!["--json".into()];
        if mode == "single" {
            args.extend([action.into(), file.into()]);
            if action == "add" {
                args.extend(["/sheet[1]".into(), "--type".into(), "picture".into()]);
            } else {
                args.push(PIC.into());
            }
            for (k, v) in props.as_object().unwrap() {
                args.extend(["--prop".into(), format!("{k}={}", v.as_str().unwrap())]);
            }
        } else {
            args.extend([
                "batch".into(),
                file.into(),
                "--input".into(),
                arg(&input).into(),
            ]);
            if mode == "best-effort" {
                args.push("--best-effort".into());
            }
        }
        args.extend(["--unsupported".into(), "warn".into()]);
        let status = if kept.is_some() || mode == "best-effort" {
            9
        } else {
            4
        };
        let run = expect(status, args);
        let report = if run.stdout.is_empty() {
            serde_json::from_str(&run.stderr).unwrap()
        } else {
            run.json()
        };
        let result = &report["results"][0];
        if let Some((property, expected)) = &kept {
            let warning = &result["warnings"][0];
            assert_eq!(warning["code"], "unsupported_property", "{report}");
            assert_eq!(warning["property"], key, "{report}");
            let read = expect(0, ["get", file, PIC, "--json"]).json();
            assert_eq!(&read["format"][property], expected, "{read}");
        } else {
            let error = if mode == "single" { &report } else { result };
            assert_eq!(error["code"], "invalid_value", "{report}");
            assert_eq!(error["property"], key, "{report}");
            assert_eq!(original, std::fs::read(&book).unwrap());
        }
        if action == "add" {
            std::fs::remove_file(&book).unwrap();
        }
    }
}

#[test]
fn warnings_keep_the_other_assignments() {
    for source in [
        "poi/test-data/spreadsheet/59858.xls",
        "poi/test-data/spreadsheet/50939.xls",
    ] {
        for (key, value) in [("crop.l", "5"), ("hyperlink", "https://example.org")] {
            exercise(
                source,
                "set",
                json!({"name":"New",(key):value}),
                key,
                Some(("name", json!("New"))),
            );
        }
    }
    let source = "ole/xls/SimpleWithImages.xls";
    for (key, value) in [("crop.l", "5"), ("hyperlink", "https://example.org")] {
        exercise(
            source,
            "set",
            json!({"anchorMode":"absolute",(key):value}),
            key,
            Some(("anchorMode", json!("absolute"))),
        );
        exercise(
            source,
            "set",
            json!({"src":PNG,(key):value}),
            key,
            Some(("contentType", json!("image/png"))),
        );
    }
    let alt = "x".repeat(4000);
    exercise(
        source,
        "set",
        json!({"alt":alt, "Hyperlink":"https://example.org/some/long/target"}),
        "Hyperlink",
        Some(("alt", json!(alt))),
    );
    for action in ["add", "set"] {
        let mut base = json!({"name":"New"});
        if action == "add" {
            base["src"] = json!(PNG);
        }
        let mut conflict = base.clone();
        conflict["crop"] = json!("10");
        conflict["Crop.L"] = json!("5");
        exercise(
            source,
            action,
            conflict,
            "Crop.L",
            Some(("cropLeft", json!(10))),
        );
        base["hyperlink"] = json!("#Sheet1!A1");
        exercise(
            source,
            action,
            base,
            "hyperlink",
            Some(("name", json!("New"))),
        );
    }
}

#[test]
fn invalid_values_do_not_become_warnings() {
    exercise(
        "ole/xls/SimpleWithImages.xls",
        "set",
        json!({"anchorMode":"absolute","srcRect":"99"}),
        "srcRect",
        None,
    );
    for src in ["cid:no@xls", "cid:00000000000000000000000000000000@xls"] {
        exercise("", "add", json!({"name":"New","src":src}), "src", None);
    }
    let too_long = "a".repeat(2049);
    for (key, value) in [
        ("crop", "99"),
        ("srcRect", "l=8,L=9"),
        ("cropLeft", "-99999999"),
        ("crop", "1,2,3"),
        ("hyperlink", too_long.as_str()),
        ("hyperlink", " https://example.org"),
        ("hyperlink", "vbscript:test"),
        ("hyperlink", "data:text/plain,test"),
        ("hyperlink", "https://example.org/\u{ffff}"),
        ("crop.r", "garbage"),
        ("hyperlink", "file:///local"),
        ("hyperlink", "java\tscript:foo"),
        ("hyperlink", "a\nb"),
    ] {
        exercise(
            "ole/xls/SimpleWithImages.xls",
            "set",
            json!({"name":"New",(key):value}),
            key,
            None,
        );
    }
}
