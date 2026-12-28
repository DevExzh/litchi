//! iWork views and validation through the command line.
use std::path::{Path, PathBuf};
use std::process::{Command, Output};

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(name)
}

fn cli(command: &str, path: &Path, args: &[&str], status: i32) -> Output {
    let output = Command::new(env!("CARGO_BIN_EXE_litchi"))
        .arg(command)
        .arg(path)
        .args(args)
        .output()
        .unwrap();
    assert_eq!(output.status.code(), Some(status), "{path:?} {output:?}");
    output
}

#[test]
fn chart_views_keep_siblings_and_warn_once() {
    let file = fixture("keynote/chart-data-native.key");
    for (command, args) in [
        ("get", &["/", "--depth", "6", "--json"][..]),
        ("query", &["*", "--json"]),
        ("query", &["*"]),
    ] {
        let output = cli(command, &file, args, 0);
        let warning = String::from_utf8(output.stderr).unwrap();
        assert_eq!(warning.matches("warning[").count(), 1, "{warning}");
        assert!(warning.contains("font.size"));
        if args.contains(&"--json") {
            let _: serde_json::Value = serde_json::from_slice(&output.stdout).unwrap();
        }
        let text = String::from_utf8(output.stdout).unwrap();
        assert!(text.contains("/slide[1]/chart[1]"));
        assert!(text.contains("/slide[1]/placeholder[1]"));
    }
    assert!(
        cli("get", &file, &["/", "--depth", "0", "--json"], 0)
            .stderr
            .is_empty()
    );
}

#[test]
fn validate_reports_missing_tiles_and_media_at_open_or_on_lazy_read() {
    let dir = tempfile::tempdir().unwrap();
    for (name, member) in [
        (
            "numbers/audio-playback-native.numbers",
            "Data/ringin-16.wav",
        ),
        (
            "keynote/slide-table-read-native.key",
            "Index/Tables/Tile.iwa",
        ),
        (
            "numbers/cell-value-native.numbers",
            "Index/Tables/Tile-905023.iwa",
        ),
        (
            "pages/body-table-cells-native.pages",
            "Index/Tables/Tile.iwa",
        ),
    ] {
        let file = fixture(name);
        let report = |path: &Path, status| {
            let output = cli("validate", path, &["--json"], status);
            serde_json::from_slice::<serde_json::Value>(&output.stdout).unwrap()
        };
        let valid = report(&file, 0);
        assert_eq!(valid["valid"], true);
        assert_eq!(valid["issues"], serde_json::json!([]));
        let broken = dir.path().join(file.file_name().unwrap());
        let mut bytes = std::fs::read(&file).unwrap();
        // Rename the member in the local and central ZIP headers, keeping
        // the package intact and its reference unresolved.
        for _ in 0..2 {
            let at = bytes
                .windows(member.len())
                .position(|name| name == member.as_bytes())
                .unwrap();
            bytes[at + member.len() - 1] = b'x';
        }
        std::fs::write(&broken, bytes).unwrap();
        let finding = report(&broken, 1);
        assert_eq!(finding["valid"], false);
        assert_eq!(finding["format"], valid["format"]);
        assert_eq!(finding["issues"][0]["severity"], "error");
        let location = &finding["issues"][0]["locations"][0];
        assert_eq!(location["part"], member);
        if name.starts_with("pages/") {
            assert_eq!(location["path"], "/body/tbl[1]");
        }
        if !name.contains("cell-value-native") {
            let view = cli("view", &broken, &["issues", "--json"], 0);
            assert_eq!(
                serde_json::from_slice::<serde_json::Value>(&view.stdout).unwrap(),
                finding
            );
        }
    }
}

#[test]
fn large_views_stream_without_a_writable_temp_directory() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("table.key");
    cli(
        "add",
        &fixture("keynote/table-discovery.key"),
        &[
            "/slide[1]",
            "--type",
            "table",
            "--prop",
            "rows=40",
            "--prop",
            "cols=40",
            "--out",
            path.to_str().unwrap(),
        ],
        0,
    );
    for (command, target) in [("get", "/"), ("query", "*")] {
        let out = Command::new(env!("CARGO_BIN_EXE_litchi"))
            .env("TMPDIR", dir.path().join("absent"))
            .env("TMP", dir.path().join("absent"))
            .arg(command)
            .arg(&path)
            .args([target, "--depth", "6", "--json"])
            .output()
            .unwrap();
        assert!(
            out.status.success(),
            "{:?}",
            String::from_utf8_lossy(&out.stderr)
        );
        assert!(out.stdout.len() > 65536);
        serde_json::from_slice::<serde_json::Value>(&out.stdout).unwrap();
    }
}

#[test]
fn damaged_archives_identify_the_component_without_relying_on_extensions() {
    use soapberry_zip::{ZipArchiveWriter, office::ArchiveReader};
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("input.bin");
    for name in [
        "keynote/slide-table-read-native.key",
        "numbers/cell-value-native.numbers",
        "pages/body-table-cells-native.pages",
    ] {
        let bytes = std::fs::read(fixture(name)).unwrap();
        let zip = ArchiveReader::new(&bytes, Default::default()).unwrap();
        let tile = zip
            .file_names()
            .find(|n| n.starts_with("Index/Tables/Tile"))
            .unwrap();
        for duplicate in [true, false] {
            let mut writer = ZipArchiveWriter::new(std::fs::File::create(&path).unwrap());
            for member in zip.file_names() {
                let mut data = zip.read(member).unwrap();
                if member == tile {
                    if duplicate {
                        data.extend_from_within(..);
                    } else {
                        data.truncate(data.len() - 4);
                    }
                }
                writer.write_stored_file(member, &data).unwrap();
            }
            writer.finish().unwrap();
            let report = cli("validate", &path, &["--json"], 1);
            let json: serde_json::Value = serde_json::from_slice(&report.stdout).unwrap();
            assert_eq!(json["issues"][0]["locations"][0]["part"], tile);
        }
        std::fs::write(&path, &bytes[..bytes.len() - 14]).unwrap();
        let report = cli("validate", &path, &["--json"], 1);
        assert_eq!(
            serde_json::from_slice::<serde_json::Value>(&report.stdout).unwrap()["valid"],
            false
        );
    }
    std::fs::write(&path, b"unrecognized").unwrap();
    cli("validate", &path, &["--json"], 5);
}
