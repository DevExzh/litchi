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
    let files: Vec<std::path::PathBuf> = serde_json::from_slice(&saved.stdout).unwrap();
    assert_eq!(files.len(), 2);
    assert!(std::fs::read(&files[0]).unwrap().starts_with(&[0xff, 0xd8]));
    let path = "/body/p[3]/picture[1]";
    std::fs::write(&files[0], b"existing").unwrap();
    assert!(!run(path, &[]).status.success());
    assert_eq!(std::fs::read(&files[0]).unwrap(), b"existing");
    assert!(run(path, &["--force"]).status.success());
    assert!(std::fs::read(&files[0]).unwrap().starts_with(&[0xff, 0xd8]));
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
