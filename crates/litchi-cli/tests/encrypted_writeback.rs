//! Passwords are supplied outside the command line and the batch payload.
use std::process::Command;

#[test]
fn locked_edits_preserve_the_password_and_do_not_echo_it() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("book.xlsx");
    std::fs::copy(
        concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/microsoft-office/excel/excel-encrypted.xlsx"
        ),
        &path,
    )
    .unwrap();
    let run = |key: &str, verb: &str, args: &[&str], expected| {
        let output = Command::new(env!("CARGO_BIN_EXE_litchi"))
            .env("TEST_INPUT", key)
            .args(["--password-env", "TEST_INPUT", "--json", verb])
            .arg(&path)
            .args(args)
            .output()
            .unwrap();
        for bytes in [&output.stdout, &output.stderr] {
            assert!(!String::from_utf8_lossy(bytes).contains(key));
        }
        assert_eq!(
            output.status.code(),
            Some(expected),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
    };
    let key = "OfficeFixture42!";
    let edit = ["/sheet[1]/A1", "--prop", "value=edited"];
    let before = std::fs::read(&path).unwrap();
    run("invalid-input-key", "set", &edit, 4);
    assert_eq!(std::fs::read(&path).unwrap(), before);
    run(key, "set", &edit, 0);
    let changed = std::fs::read(&path).unwrap();
    assert_ne!(changed, before);
    run(key, "set", &edit, 0);
    assert_eq!(std::fs::read(&path).unwrap(), changed);
    run(key, "dump", &[], 0);
    let mut damaged = changed.clone();
    let offset = damaged
        .windows(8)
        .position(|header| header == [4, 0, 4, 0, 64, 0, 0, 0])
        .unwrap();
    damaged[offset..offset + 4].fill(0);
    std::fs::write(&path, &damaged).unwrap();
    run(key, "set", &edit, 5);
    assert_eq!(std::fs::read(&path).unwrap(), damaged);
}
