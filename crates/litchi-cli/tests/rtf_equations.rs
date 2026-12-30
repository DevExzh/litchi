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
