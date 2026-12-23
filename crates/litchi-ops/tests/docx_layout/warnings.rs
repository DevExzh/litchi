//! Warning mode retries the supported subset against the original document.

use super::{File, FileFormat, Props, value};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, ItemResult};
use std::io::{Cursor, Read as _, Write as _};

fn document(section: &str, settings: &str) -> File {
    let bytes = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .to_bytes()
        .unwrap();
    let mut src = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut dst = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..src.len() {
        let mut part = src.by_index(i).unwrap();
        let name = part.name().unwrap().into_owned();
        let mut data = Vec::new();
        part.read_to_end(&mut data).unwrap();
        let (root, content) = match name.as_str() {
            "word/document.xml" => ("document", format!(r#"<w:body><w:p/>{section}</w:body>"#)),
            "word/settings.xml" => ("settings", settings.to_owned()),
            _ => ("", String::new()),
        };
        if !root.is_empty() {
            data=format!(r#"<w:{root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">{content}</w:{root}>"#).into_bytes();
        }
        dst.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        dst.write_all(&data).unwrap();
    }
    litchi_ops::open_bytes(dst.finish().unwrap().into_inner()).unwrap()
}

fn check(
    file: &File,
    path: &str,
    keep: (&str, &str),
    refused: &[(&str, &str)],
    code: Code,
    reason: &str,
) {
    let before = file.to_bytes().unwrap();
    let mut keys = refused.to_vec();
    keys.push(keep);
    for _ in 0..2 {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire(keys.iter().copied()));
        assert_eq!(file.apply(&item).unwrap_err().code(), code);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let mut meta = BatchItem::new("meta");
            meta.dump_version = Some(2);
            let edit = file.batch_with([meta, item.clone()], &options).unwrap();
            let ItemResult::Applied(applied) = &edit.value()[1] else {
                panic!("the supported key was dropped")
            };
            assert!(applied.changed);
            assert_eq!(applied.warnings.len(), refused.len());
            for (name, _) in refused {
                let warning = applied
                    .warnings
                    .iter()
                    .find(|w| w.property_wire() == Some(name))
                    .unwrap();
                assert_eq!(warning.code(), Code::UnsupportedProperty);
                assert_eq!(warning.item(), Some(1));
                assert!(warning.message().contains(reason), "{warning}");
            }
            assert_eq!(value(edit.file(), path, keep.0).as_deref(), Some(keep.1));
            assert_eq!(
                edit.file().to_bytes().unwrap(),
                file.set(path, Props::from_wire([keep]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
            );
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
        keys.reverse();
    }
}

#[test]
fn warning_keeps_metadata_when_the_final_section_cannot_be_changed() {
    let margin = [("marginTop", "2cm")];
    for settings in [
        r#"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#,
        "<w:trackRevisions/>",
    ] {
        check(
            &document("<w:sectPr/>", settings),
            "/",
            ("title", "T"),
            &margin,
            Code::DocumentProtected,
            "protection",
        );
    }
    let file = document(
        r#"<w:sectPr><w15:footnoteColumns w15:val="1"/></w:sectPr>"#,
        "",
    );
    check(
        &file,
        "/",
        ("title", "T"),
        &margin,
        Code::UnsupportedType,
        "sectPr",
    );
}

#[test]
fn warning_skips_only_the_incompatible_geometry() {
    let file = document(
        r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#,
        "",
    );
    check(
        &file,
        "/",
        ("title", "T"),
        &[("columns.equalWidth", "false")],
        Code::InvalidValue,
        "column",
    );
    check(
        &file,
        "/",
        ("title", "T"),
        &[("pageWidth", "30cm"), ("orientation", "portrait")],
        Code::InvalidValue,
        "orientation",
    );
}

#[test]
fn control_warnings_preserve_lock_changes_and_equal_values_are_noops() {
    let path = "/body/sdt[1]";
    for (guard, reason) in [
        (r#"<w:lock w:val="sdtLocked"/>"#, "locked"),
        (
            r#"<w:dataBinding w:xpath="/x" w:storeItemID="{1}"/>"#,
            "data-bound",
        ),
    ] {
        let file = document(
            &format!(
                r#"<w:sdt><w:sdtPr><w:alias w:val="A"/><w:tag w:val="B"/>{guard}</w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>"#
            ),
            "",
        );
        let unchanged = file
            .set(path, Props::from_wire([("tag", "B"), ("alias", "A")]))
            .unwrap();
        assert_eq!(file.to_bytes().unwrap(), unchanged.to_bytes().unwrap());
        if reason == "locked" {
            check(
                &file,
                path,
                ("lock", "unlocked"),
                &[("alias", "Z")],
                Code::UnsupportedCapability,
                reason,
            );
            check(
                &file,
                path,
                ("lock", "contentLocked"),
                &[("tag", "Z")],
                Code::UnsupportedCapability,
                reason,
            );
        } else {
            check(
                &file,
                path,
                ("lock", "sdtLocked"),
                &[("tag", "Z")],
                Code::UnsupportedCapability,
                reason,
            );
        }
    }
    let file = document(
        "<w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
        "",
    );
    let keys = Props::from_wire([("lock", "sdtLocked"), ("alias", "A"), ("tag", "B")]);
    let locked = file.set(path, keys.clone()).unwrap();
    assert_eq!(
        locked.to_bytes().unwrap(),
        locked.set(path, keys).unwrap().to_bytes().unwrap()
    );
}

#[test]
fn warnings_preserve_independent_layout_and_refuse_invalid_input() {
    let file = document(
        r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#,
        "",
    );
    let options = Options::new().unsupported(Unsupported::Warn);
    let mut item = BatchItem::new("set");
    item.path = Some("/".into());
    item.props = Some(Props::from_wire([
        ("columns.separator", "true"),
        ("columns.equalWidth", "false"),
        ("pageWidth", "30cm"),
        ("orientation", "portrait"),
        ("marginLeft", "1in"),
    ]));
    let edit = file.apply_with(&item, &options).unwrap();
    assert_eq!(edit.value().warnings.len(), 3);
    let expected = file
        .set(
            "/",
            Props::from_wire([("columns.separator", "true"), ("marginLeft", "1in")]),
        )
        .unwrap();
    assert_eq!(
        edit.file().to_bytes().unwrap(),
        expected.to_bytes().unwrap()
    );
    for keys in [
        [("title", "X"), ("orientation", "diagonal")],
        [("orientation", "landscape"), ("Orientation", "portrait")],
        [("title", "X"), ("columns.equalWidth", "invalid")],
    ] {
        item.props = Some(Props::from_wire(keys));
        assert_eq!(
            file.apply_with(&item, &options).unwrap_err().code(),
            Code::InvalidValue
        );
    }
}
