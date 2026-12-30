//! Template extensions select native kinds and macro-enabled copies retain VBA.
use super::{arg, expect, fixture};
use soapberry_zip::office::ArchiveReader;

#[test]
fn create_infers_template_names_and_rejects_conflicts() {
    let dir = tempfile::tempdir().unwrap();
    for ext in [
        "dot", "xlt", "pot", "dotx", "xltx", "potx", "dotm", "xltm", "potm",
    ] {
        let path = dir.path().join(format!("created.{ext}"));
        assert_eq!(
            expect(0, ["create", arg(&path), "--json"]).json()["type"],
            ext
        );
        let base = dir.path().join("by-type");
        expect(
            0,
            [
                "create",
                arg(&base),
                "--type",
                &format!(".{}", ext.to_uppercase()),
            ],
        );
        assert!(std::fs::read(&path).unwrap() == std::fs::read(base.with_extension(ext)).unwrap());
        expect(0, ["dump", arg(&path)]);
    }
    let output = dir.path().join("conflict.dotx");
    expect(4, ["create", arg(&output), "--type", "dotm"]);
    expect(4, ["create", arg(&output), "--type", "docx"]);
    let strict = expect(5, ["create", arg(&output), "--strict"]);
    assert!(strict.stderr.contains("Transitional"));
    let source = fixture("microsoft-office/word/word-recorded-macro.dotm");
    let refused = expect(4, ["create", arg(&output), "--from", arg(&source)]);
    assert!(refused.stderr.contains(".docm"));
    assert!(!output.exists());
}

#[test]
fn edited_word_templates_save_to_a_copy_of_the_same_kind() {
    let dir = tempfile::tempdir().unwrap();
    for ext in ["dotx", "dotm"] {
        let source = dir.path().join(format!("source.{ext}"));
        let copy = dir.path().join(format!("copy.{ext}"));
        expect(0, ["create", arg(&source)]);
        for text in ["text=First", "text=Second"] {
            expect(
                0,
                [
                    "add",
                    arg(&source),
                    "/body",
                    "--type",
                    "paragraph",
                    "--prop",
                    text,
                ],
            );
        }
        let before = std::fs::read(&source).unwrap();
        expect(
            0,
            ["remove", arg(&source), "/body/p[1]", "--out", arg(&copy)],
        );
        assert_eq!(super::text_of(&copy, "/body/p[1]"), "Second");
        assert!(before == std::fs::read(&source).unwrap());
        expect(
            4,
            [
                "remove",
                arg(&source),
                "/body/p[1]",
                "--out",
                arg(&copy.with_extension("docx")),
            ],
        );
    }
}

#[test]
fn copying_an_office_template_changes_only_the_main_content_type() {
    let dir = tempfile::tempdir().unwrap();
    for (name, extension) in [
        ("word/word-layout-extensions.dotx", "docx"),
        ("word/word-recorded-macro.dotm", "docm"),
        ("excel/excel-visual-analytics.xltx", "xlsx"),
        ("excel/excel-recorded-macro.xltm", "xlsm"),
        ("powerpoint/powerpoint-visual-objects.potx", "pptx"),
        ("powerpoint/powerpoint-passive-macro.potm", "pptm"),
    ] {
        let source = fixture(&format!("microsoft-office/{name}"));
        let output = dir.path().join(format!("copy.{extension}"));
        let bytes = std::fs::read(&source).unwrap();
        expect(0, ["create", arg(&output), "--from", arg(&source)]);
        let copied = std::fs::read(&output).unwrap();
        let original = ArchiveReader::new(&bytes, Default::default()).unwrap();
        let document = ArchiveReader::new(&copied, Default::default()).unwrap();
        for part in original.file_names() {
            if part == "[Content_Types].xml" {
                assert_ne!(original.read(part).unwrap(), document.read(part).unwrap());
            } else {
                assert!(
                    original.read(part).unwrap() == document.read(part).unwrap(),
                    "{part}"
                );
            }
        }
        expect(0, ["get", arg(&output), "/", "--depth", "0"]);
        assert!(std::fs::read(&source).unwrap() == bytes);
    }
}

#[test]
fn force_cannot_overwrite_the_template_through_an_alias() {
    let dir = tempfile::tempdir().unwrap();
    let source = dir.path().join("source.docx");
    let template = fixture("microsoft-office/word/word-layout-extensions.dotx");
    std::fs::copy(&template, &source).unwrap();
    let link = dir.path().join("link.docx");
    std::fs::hard_link(&source, &link).unwrap();
    let refuse = |path: &std::path::Path| {
        let result = expect(4, ["create", arg(path), "--from", arg(&source), "--force"]);
        assert!(result.stderr.contains("same file"), "{}", result.stderr);
        assert!(
            std::fs::read(&template).unwrap()
                == std::fs::read(path.with_extension("docx")).unwrap()
        );
    };
    refuse(&source);
    refuse(&dir.path().join("source"));
    refuse(&link);
    #[cfg(unix)]
    {
        let symlink = dir.path().join("alias.docx");
        std::os::unix::fs::symlink(&source, &symlink).unwrap();
        refuse(&symlink);
    }
}
