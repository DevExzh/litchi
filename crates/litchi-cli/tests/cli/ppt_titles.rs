//! Binary slide titles can be stored in the shape or in the outline.
use super::{Value, arg, expect, scratch};

const SOURCE: &str = "microsoft-office/powerpoint/powerpoint-text-table.ppt";
const TITLE: &str = "Native PowerPoint feature fixture";
const SLIDE: &str = "/slide[1]";

#[test]
fn inline_titles_accept_replacement_and_exact_reapplication() {
    let dir = tempfile::tempdir().unwrap();
    let source = scratch(dir.path(), "inline.ppt", Some(SOURCE));
    let original = std::fs::read(&source).unwrap();
    for (i, title) in [TITLE, "New title", "  First\nSecond  "].iter().enumerate() {
        let out = dir.path().join(format!("out-{i}.ppt"));
        let mut args = vec!["set", arg(&source), SLIDE, "--prop"];
        let prop = format!("title={title}");
        args.extend([prop.as_str(), "--out", arg(&out)]);
        if i == 2 {
            args.extend(["--unsupported", "warn"]);
        }
        expect(0, args);
        let slide = expect(0, ["get", arg(&out), SLIDE, "--json"]).json();
        assert_eq!(slide["format"]["title"], title.replace('\n', "\u{b}"));
        assert_eq!(std::fs::read(&out).unwrap() == original, i == 0);
        assert!(std::fs::read(&source).unwrap() == original);
    }
}

#[test]
fn warning_skips_only_the_incompatible_title_and_never_an_invalid_value() {
    let dir = tempfile::tempdir().unwrap();
    for mode in ["single", "--atomic", "--best-effort"] {
        for value in ["New", ""] {
            for reverse in [false, true] {
                let source = scratch(dir.path(), "inline.ppt", Some(SOURCE));
                let original = std::fs::read(&source).unwrap();
                let field = format!("TiTle={value}");
                let mut props = [field.as_str(), "hidden=true"];
                if reverse {
                    props.reverse();
                }
                let object = props
                    .map(|p| {
                        let (key, v) = p.split_once('=').unwrap();
                        format!(r#""{key}":"{v}""#)
                    })
                    .join(",");
                let commands =
                    format!(r#"[{{"command":"set","path":"{SLIDE}","props":{{{object}}}}}]"#);
                let mut args = if mode == "single" {
                    vec![
                        "set",
                        arg(&source),
                        SLIDE,
                        "--prop",
                        props[0],
                        "--prop",
                        props[1],
                    ]
                } else {
                    vec!["batch", arg(&source), mode, "--commands", &commands]
                };
                args.extend(["--unsupported", "warn", "--json"]);
                let invalid = value.is_empty();
                let status = if invalid && mode != "--best-effort" {
                    4
                } else {
                    9
                };
                let run = expect(status, args);
                if invalid {
                    let error: Value = if mode == "single" {
                        serde_json::from_str(&run.stderr).unwrap()
                    } else {
                        run.json()["results"][0].clone()
                    };
                    assert_eq!(error["code"], "invalid_value");
                    assert_eq!(error["property"], "TiTle");
                    assert!(std::fs::read(source).unwrap() == original);
                } else {
                    let warning = &run.json()["results"][0]["warnings"][0];
                    assert_eq!(warning["code"], "unsupported_property");
                    assert_eq!(warning["property"], "TiTle");
                    let slide = expect(0, ["get", arg(&source), SLIDE, "--json"]).json();
                    assert_eq!(slide["format"]["hidden"], true);
                    assert_eq!(slide["format"]["title"], TITLE);
                }
            }
        }
    }
}
