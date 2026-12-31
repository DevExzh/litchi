//! Metadata options are applied before a new file is published.

use super::{arg, expect};
use serde_json::json;

#[test]
fn late_read_errors_leave_no_partial_json_on_stdout() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("late.fodt");
    let file = arg(&path);
    let xml = format!(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
            xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
            xmlns:m="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"
            office:mimetype="application/vnd.oasis.opendocument.text">
            <office:meta><m:document-statistic m:page-count="-2"/></office:meta>
            <office:body><office:text><text:p>{}</text:p></office:text></office:body>
        </office:document>"#,
        "x".repeat(65536)
    );
    for args in [
        &["get", file, "/", "--depth", "3", "--json"][..],
        &["query", file, "p,metadata", "--json"],
        &["view", file, "/metadata", "--json"],
    ] {
        std::fs::write(&path, &xml).unwrap();
        let run = expect(7, args);
        assert!(run.stdout.is_empty(), "{args:?}");
        let error: serde_json::Value = serde_json::from_str(&run.stderr).unwrap();
        assert_eq!(error["code"], "corrupt_file");
        assert!(error["error"].as_str().unwrap().contains("-2"));
        std::fs::write(&path, xml.replace("-2", "2")).unwrap();
        expect(0, args).json();
    }
}

#[test]
fn create_and_read_metadata() {
    let dir = tempfile::tempdir().unwrap();
    for ext in ["rtf", "docx", "xlsb", "pptx"] {
        let path = dir.path().join(format!("file.{ext}"));
        let file = arg(&path);
        let unsupported = if ext == "rtf" {
            "ApPLicAtion"
        } else {
            "ConTentType"
        };
        let report = expect(
            9,
            [
                "create",
                file,
                "--prop",
                "title=Report",
                "--prop",
                &format!("{unsupported}=skip"),
                "--unsupported",
                "warn",
                "--json",
            ],
        )
        .json();
        assert_eq!(report["warnings"][0]["property"], unsupported);
        let before = std::fs::read(&path).unwrap();
        for verb in ["get", "view"] {
            let view = expect(0, [verb, file, "/metadata/title", "--json"]).json();
            assert_eq!(view["format"], json!({"title":"Report"}));
        }
        let found = expect(0, ["query", file, "metadata[title=Report]", "--json"]).json();
        assert_eq!(found["matches"], 1);
        assert_eq!(std::fs::read(&path).unwrap(), before);
    }
}

#[test]
fn initial_properties_on_a_template_copy_leave_the_template_intact() {
    let dir = tempfile::tempdir().unwrap();
    let template = dir.path().join("report.dotx");
    let doc = dir.path().join("report.docx");
    let saved = expect(
        0,
        ["create", arg(&template), "--prop", "title=Base", "--json"],
    );
    assert_eq!(saved.json()["type"], "dotx");
    let original = std::fs::read(&template).unwrap();
    expect(
        0,
        [
            "create",
            arg(&doc),
            "--from",
            arg(&template),
            "--prop",
            "title=Copy",
        ],
    );
    assert_eq!(std::fs::read(&template).unwrap(), original);
    let read = expect(0, ["get", arg(&doc), "/metadata/title", "--json"]);
    assert_eq!(read.json()["format"]["title"], "Copy");
}

#[test]
fn read_only_properties_name_the_initial_key() {
    let dir = tempfile::tempdir().unwrap();
    for ext in ["numbers", "key"] {
        let path = dir.path().join(format!("sample.{ext}"));
        let result = super::litchi(["create", arg(&path), "--prop", "TiTle=Book", "--json"]);
        assert_ne!(result.status, 0);
        let error: serde_json::Value = serde_json::from_str(&result.stderr).unwrap();
        assert_eq!(error["property"], "TiTle", "{ext}: {error}");
        assert!(error["error"].as_str().unwrap().contains("read-only"));
        assert!(!path.exists());
        let report = expect(
            9,
            [
                "create",
                arg(&path),
                "--prop",
                "TiTle=Book",
                "--unsupported",
                "warn",
                "--json",
            ],
        )
        .json();
        assert_eq!(report["warnings"][0]["property"], "TiTle");
    }
}
