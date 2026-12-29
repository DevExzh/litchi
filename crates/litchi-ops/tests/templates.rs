//! Native Office template state across creation, editing and publication.
#![cfg(all(
    feature = "doc",
    feature = "xls",
    feature = "ppt",
    feature = "docx",
    feature = "xlsx",
    feature = "pptx"
))]

use litchi_opc::{OpcPackage, constants::content_type as ct};
use litchi_ops::{
    BatchItem, BatchMode, Code, CreateOptions, Flavor, Key, Props, create, create_with, open,
};
use std::path::Path;

fn main_type(bytes: &[u8]) -> String {
    let p = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    p.main_document_part().unwrap().content_type().to_owned()
}

#[test]
fn template_edits_preserve_kind_and_undo_exactly() {
    let dir = tempfile::tempdir().unwrap();
    for (ext, ordinary, fixture, mime) in [
        ("dot", "doc", "word/word-layout-extensions", ""),
        ("xlt", "xls", "excel/excel-recorded-macro", ""),
        ("pot", "ppt", "powerpoint/powerpoint-visual-objects", ""),
        (
            "dotx",
            "docx",
            "word/word-layout-extensions",
            ct::WML_TEMPLATE_MAIN,
        ),
        (
            "dotm",
            "docm",
            "word/word-recorded-macro",
            ct::WML_TEMPLATE_MACRO_MAIN,
        ),
        (
            "xltx",
            "xlsx",
            "excel/excel-visual-analytics",
            ct::SML_TEMPLATE_MAIN,
        ),
        (
            "xltm",
            "xlsm",
            "excel/excel-recorded-macro",
            ct::SML_TEMPLATE_MACRO_MAIN,
        ),
        (
            "potx",
            "pptx",
            "powerpoint/powerpoint-visual-objects",
            ct::PML_TEMPLATE_MAIN,
        ),
        (
            "potm",
            "pptm",
            "powerpoint/powerpoint-passive-macro",
            ct::PML_TEMPLATE_MACRO_MAIN,
        ),
    ] {
        let (format, flavor) = Flavor::template_for_extension(ext).unwrap();
        let options = CreateOptions::new().flavor(flavor);
        let blank = create_with(format, &options).unwrap();
        let path = dir.path().join(format!("blank.{ext}"));
        blank.save_as(&path).unwrap();
        if ext != "pot" {
            let wrong = dir.path().join(format!("wrong.{ext}"));
            assert_eq!(
                create(format).unwrap().save_as(&wrong).unwrap_err().code(),
                Code::InvalidArgument
            );
        }
        let real = Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office")
            .join(fixture)
            .with_extension(ext);
        let source = open(&real).unwrap();
        let dump = source.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = open(&path)
                .unwrap()
                .batch(dump.items().iter().cloned(), mode)
                .unwrap_or_else(|error| panic!("{ext}: {error}"));
            for result in replay.value() {
                if let litchi_ops::ItemResult::Failed(error) = result {
                    panic!("{ext}: {error}");
                }
            }
            let copy = dir.path().join(format!("replay.{ext}"));
            replay.file().save_as(copy).unwrap();
        }
        for original in [blank, open(&path).unwrap(), source] {
            let before = original.to_bytes().unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let mut item = BatchItem::new("set");
                item.path = Some("/metadata".into());
                item.props = Some(Props::new().with(Key::wire("title"), "Revised template"));
                let commit = original.batch([item], mode).unwrap();
                let changed = commit.file();
                assert_eq!(
                    changed.metadata().unwrap().unwrap().title.as_deref(),
                    Some("Revised template"),
                    "{ext}"
                );
                if !mime.is_empty() {
                    assert_eq!(main_type(&changed.to_bytes().unwrap()), mime);
                }
                if ext != "pot" {
                    let wrong = path.with_extension(ordinary);
                    let error = changed.save_as(&wrong).unwrap_err();
                    assert!(error.to_string().contains(ext), "{error}");
                    assert!(!wrong.exists());
                }
                let restored = commit.patch().inverse().apply(changed).unwrap();
                assert!(before == restored.to_bytes().unwrap(), "{ext}");
            }
        }
    }
}
