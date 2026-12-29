//! The get command saves original bytes without printing them.
use std::process::Command;

#[test]
fn save_one_or_all() {
    let source = "../../test-data/microsoft-office/word/word-visual-objects.docx";
    let dir = tempfile::tempdir().unwrap();
    let run = |target: &str, extra: &[&str]| {
        Command::new(env!("CARGO_BIN_EXE_litchi"))
            .args(["get", source, target, "--save"])
            .arg(dir.path())
            .arg("--json")
            .args(extra)
            .output()
            .unwrap()
    };
    let saved = run("picture", &[]);
    assert!(saved.status.success(), "{saved:?}");
    let report: serde_json::Value = serde_json::from_slice(&saved.stdout).unwrap();
    let files: Vec<_> = report["saved"]
        .as_array()
        .unwrap()
        .iter()
        .map(|f| f["path"].as_str().unwrap())
        .collect();
    assert_eq!(files.len(), 2);
    assert!(std::fs::read(files[0]).unwrap().starts_with(&[0xff, 0xd8]));
    let path = "/body/p[3]/picture[1]";
    std::fs::write(files[0], b"existing").unwrap();
    assert!(!run(path, &[]).status.success());
    assert_eq!(std::fs::read(files[0]).unwrap(), b"existing");
    assert!(run(path, &["--force"]).status.success());
    assert!(std::fs::read(files[0]).unwrap().starts_with(&[0xff, 0xd8]));
}

#[test]
fn output_dash_is_not_a_filename() {
    let dir = tempfile::tempdir().unwrap();
    let source = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/word/word-visual-objects.docx");
    let output = Command::new(env!("CARGO_BIN_EXE_litchi"))
        .current_dir(dir.path())
        .arg("get")
        .arg(source)
        .args(["/body/p[3]/picture[1]", "--save", "-"])
        .output()
        .unwrap();
    assert!(!output.status.success());
    assert!(!dir.path().join("-").exists());
}

#[test]
fn partial_and_empty_extractions_are_explicit() {
    let dir = tempfile::tempdir().unwrap();
    let run = |selector: &str, name: &str, flags: &[&str]| {
        Command::new(env!("CARGO_BIN_EXE_litchi"))
            .args([
                "get",
                "../../test-data/ole/doc/testPictures.doc",
                selector,
                "--save",
            ])
            .arg(dir.path().join(name))
            .args(flags)
            .output()
            .unwrap()
    };
    let mixed = run("picture", "out", &["--json"]);
    assert_eq!(mixed.status.code(), Some(9));
    let result: serde_json::Value = serde_json::from_slice(&mixed.stdout).unwrap();
    assert_eq!(result["saved"].as_array().unwrap().len(), 6);
    assert_eq!(result["skipped"].as_array().unwrap().len(), 2);
    for key in ["saved", "skipped"] {
        assert!(result[key][0]["node"].as_str().unwrap().contains("picture"));
    }
    assert!(result["skipped"][0]["reason"].is_string());
    let text = run("picture", "text", &[]);
    let stdout = String::from_utf8(text.stdout).unwrap();
    assert_eq!(
        stdout.lines().filter(|l| l.starts_with("saved ")).count(),
        6
    );
    assert_eq!(
        stdout.lines().filter(|l| l.starts_with("skipped ")).count(),
        2
    );
    let miss = run("picture[999]", "none", &["--json"]);
    assert_eq!(miss.status.code(), Some(3));
    assert!(!dir.path().join("none").exists());
}

#[test]
fn limit_counts_the_sum_and_keeps_prior_results() {
    let dir = tempfile::tempdir().unwrap();
    let run = |limit: &str, name: &str| {
        Command::new(env!("CARGO_BIN_EXE_litchi"))
            .args([
                "get",
                "../../test-data/microsoft-office/word/word-visual-objects.docx",
                "picture",
                "--save",
            ])
            .arg(dir.path().join(name))
            .args(["--max-extract-bytes", limit, "--json"])
            .output()
            .unwrap()
    };
    let limited = run("84901", "limited");
    assert_eq!(limited.status.code(), Some(1));
    let v: serde_json::Value = serde_json::from_slice(&limited.stdout).unwrap();
    assert_eq!(v["saved"].as_array().unwrap().len(), 1);
    assert_eq!(v["stopped"]["code"], "output_too_large");
    assert!(
        v["stopped"]["reason"]
            .as_str()
            .unwrap()
            .contains("--max-extract-bytes")
    );
    assert_eq!(
        std::fs::read_dir(dir.path().join("limited"))
            .unwrap()
            .count(),
        1
    );
    assert!(run("84902", "allowed").status.success());
}
