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

fn locked_fixture(prefix: &str) -> std::path::PathBuf {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/sw/qa/extras/ooxmlexport/data");
    std::fs::read_dir(root)
        .unwrap()
        .flatten()
        .map(|entry| entry.path())
        .find(|path| {
            path.file_stem()
                .unwrap()
                .to_string_lossy()
                .starts_with(prefix)
        })
        .unwrap()
}

fn fixture_command(path: &std::path::Path, verb: &str) -> Command {
    let credential = path
        .file_stem()
        .unwrap()
        .to_str()
        .unwrap()
        .rsplit('_')
        .next()
        .unwrap();
    let mut command = Command::new(env!("CARGO_BIN_EXE_litchi"));
    command
        .env("INPUT_KEY", credential)
        .args(["--password-env", "INPUT_KEY", verb]);
    command
}

#[test]
fn clear_save_explains_what_is_left_out() {
    let source = locked_fixture("Encrypted_MSO2007_");
    let dir = tempfile::tempdir().unwrap();
    let copy = dir.path().join("clear.docx");
    for json in [false, true] {
        let mut cmd = fixture_command(&source, "save");
        cmd.arg(&source);
        if json {
            cmd.arg("--json");
        }
        let result = cmd
            .args(["--remove-password", "--out"])
            .arg(&copy)
            .output()
            .unwrap();
        assert!(result.status.success());
        assert!(std::fs::read(&copy).unwrap().starts_with(b"PK"));
        let message = String::from_utf8(result.stdout).unwrap();
        assert!(
            message.contains("outer")
                && message.contains("streams")
                && message.contains("storages")
        );
    }
}

#[test]
fn unrepresentable_outer_entry_leaves_the_destination_alone() {
    let source = locked_fixture("Encrypted_MSO2007_");
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("book.docx");
    let mut bytes = std::fs::read(&source).unwrap();
    let name: Vec<_> = "WordDocument"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    let start = bytes.windows(name.len()).position(|w| w == name).unwrap();
    bytes[start] = b'!';
    std::fs::write(&path, &bytes).unwrap();
    let result = fixture_command(&source, "set")
        .arg(&path)
        .args(["/metadata", "--prop", "title=Updated"])
        .output()
        .unwrap();
    assert_eq!(result.status.code(), Some(5));
    assert!(String::from_utf8_lossy(&result.stderr).contains("!ordDocument"));
    assert_eq!(std::fs::read(&path).unwrap(), bytes);
}

#[test]
fn password_examples_read_secrets_without_shell_history() {
    let text = include_str!("../../../docs/cli.md");
    for key in ["INPUT_KEY", "OUTPUT_KEY"] {
        assert!(text.contains(&format!("read -rs {key}")));
        assert!(text.contains(&format!("export {key}")));
        assert!(!text.contains(&format!("export {key}=")));
    }
}

#[test]
fn locked_calculations_ask_for_the_workbook_password() {
    for ext in ["xlsx", "xlsb", "xls"] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
            "../../test-data/microsoft-office/excel/excel-encrypted.{ext}"
        ));
        for verb in ["evaluate", "recalculate"] {
            for json in [false, true] {
                let mut cmd = Command::new(env!("CARGO_BIN_EXE_litchi"));
                cmd.arg(verb).arg(&path);
                if verb == "evaluate" {
                    cmd.arg("/Sheet1/A1");
                }
                if json {
                    cmd.arg("--json");
                }
                let result = cmd.output().unwrap();
                assert_eq!(result.status.code(), Some(8), "{verb} {ext}");
                assert!(String::from_utf8_lossy(&result.stderr).contains("--password-env"));
            }
        }
    }
}

#[test]
fn missing_data_spaces_explains_compatibility() {
    let source = locked_fixture("Encrypted_LO_Standard_");
    let result = fixture_command(&source, "get")
        .arg(&source)
        .output()
        .unwrap();
    assert_eq!(result.status.code(), Some(5));
    let message = String::from_utf8_lossy(&result.stderr);
    assert!(message.contains("LibreOffice") && message.contains("DataSpaces"));
}

#[test]
fn plain_workbook_keeps_column_width_at_the_history_boundary() {
    let output = Command::new(env!("CARGO_BIN_EXE_litchi"))
        .args([
            "dump",
            concat!(
                env!("CARGO_MANIFEST_DIR"),
                "/../../test-data/ooxml/xlsx/ConditionalFormattingSamples.xlsx"
            ),
        ])
        .output()
        .unwrap();
    assert!(output.status.success());
    let items: Vec<serde_json::Value> = serde_json::from_slice(&output.stdout).unwrap();
    assert!(
        items.iter().any(|item| {
            item["path"] == "/sheet[13]/col[E]" && item["props"]["width"].as_f64() == Some(8.0)
        }),
        "dump stopped before the last replayable column"
    );
}
