//! Metadata options are applied before a new file is published.

use super::{arg, expect};
use serde_json::json;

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
