//! Direct and projected document property reads.
#![cfg(all(
    feature = "doc",
    feature = "docx",
    feature = "rtf",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "ppt",
    feature = "pptx",
    feature = "odt",
    feature = "ods",
    feature = "odp",
    feature = "odg",
    feature = "odc",
    feature = "odi",
    feature = "odb",
    feature = "odf-formula"
))]

use litchi_core::FileFormat::*;
use litchi_ops::query::{Plan, Query};
use litchi_ops::{ElementKind, File, Key, create, open_bytes, props};
use serde_json::{Value, json};

fn read(file: &File, path: &str) -> Value {
    let node = file
        .get(path)
        .unwrap_or_else(|e| panic!("{:?} {path}: {e}", file.format()));
    assert_eq!(node.kind(), ElementKind::Metadata);
    assert_eq!(node.path().to_string(), path);
    let view = serde_json::to_value(node.view()).unwrap();
    let plan = Plan::compile(&Query::parse(path).unwrap(), file.format().unwrap()).unwrap();
    let found = file.query(&plan).unwrap().first().unwrap().unwrap();
    assert_eq!(serde_json::to_value(found.view()).unwrap(), view);
    view["format"].clone()
}

#[test]
fn metadata_and_single_properties_follow_edits() {
    for format in [
        Doc, Docx, Rtf, Xls, Xlsx, Xlsb, Ppt, Pptx, Odt, Ods, Odp, Odg, Odc, Odi, Odb, Odf,
    ] {
        let original = create(format).unwrap();
        let before = original.to_bytes().unwrap();
        let commit = original
            .edit(|e| {
                e.set(
                    "/metadata",
                    props! { Key::wire("title") => "Paper", Key::wire("keywords") => "a,b" },
                )?;
                Ok(())
            })
            .unwrap_or_else(|e| panic!("{format:?}: {e}"));
        let edited = commit.file();
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(edited)
                .unwrap()
                .to_bytes()
                .unwrap(),
            before,
            "{format:?}"
        );
        for file in [edited, &open_bytes(bytes.clone()).unwrap()] {
            let all = read(file, "/metadata");
            assert_eq!(all["title"], "Paper", "{format:?}");
            assert_eq!(all["keywords"], json!(["a", "b"]), "{format:?}");
            assert_eq!(read(file, "/metadata/title"), json!({"title":"Paper"}));
            assert!(file.find("/metadata/absent").unwrap().is_none());
            assert!(
                file.query("metadata[title=Paper]")
                    .unwrap()
                    .first()
                    .unwrap()
                    .is_some()
            );
            assert!(
                file.query("metadata[title=Other]")
                    .unwrap()
                    .first()
                    .unwrap()
                    .is_none()
            );
            assert!(file.query("metadata").unwrap().limit(0).next().is_none());
            assert_eq!(
                file.set("/metadata", props! {Key::wire("title")=>"Paper"})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes,
                "{format:?}"
            );
        }
    }
}

#[test]
fn custom_property_types_and_extended_fields() {
    for format in [Doc, Docx, Xls, Xlsx, Xlsb, Ppt, Pptx] {
        let set = props! {Key::wire("custom.Reviewed") => true, Key::wire("custom.Priority") => 3_i64,
        Key::wire("custom.Cost") => 1.5, Key::wire("custom.Owner")=>"Ada",
        Key::wire("extended.company")=>"Studio",Key::wire("version")=>"3", Key::wire("language")=>"en-US"};
        let edited = create(format)
            .unwrap()
            .set("/metadata", set.clone())
            .unwrap_or_else(|e| panic!("{format:?}: {e}"));
        let bytes = edited.to_bytes().unwrap();
        for file in [&edited, &open_bytes(bytes.clone()).unwrap()] {
            let all = read(file, "/metadata");
            assert_eq!(all["custom.Reviewed"], true, "{format:?}");
            assert_eq!(all["custom.Priority"], 3);
            assert_eq!(all["custom.Cost"], 1.5);
            assert_eq!(all["custom.Owner"], "Ada");
            assert_eq!(all["company"], "Studio");
            assert_eq!(all["version"], "3");
            assert_eq!(all["language"], "en-US");
            assert_eq!(
                file.set("/metadata", set.clone())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes,
                "{format:?}"
            );
            let prop = file.get("/metadata/custom.Reviewed").unwrap();
            assert_eq!(
                serde_json::to_value(prop.view()).unwrap()["format"],
                json!({"custom.Reviewed":true})
            );
            assert!(
                file.query("/metadata/custom.Reviewed")
                    .unwrap()
                    .first()
                    .unwrap()
                    .is_some()
            );
        }
    }
}

#[test]
fn path_owners_and_staged_edits_see_the_current_properties() {
    for path in [
        "ole/doc/documentProperties.doc",
        "ooxml/docx/documentProperties.docx",
        "ole/xls/Simple.xls",
        "ooxml/xlsx/SimpleNormal.xlsx",
        "ooxml/xlsb/date.xlsb",
        "ole/ppt/SampleShow.ppt",
        "ooxml/pptx/smartart-simple.pptx",
    ] {
        let source = litchi_ops::open(format!("../../test-data/{path}")).unwrap();
        let set = |value| props! {Key::wire("custom.Project/State")=>value};
        let first = source.set("/metadata", set("first")).unwrap();
        let second = first.set("/metadata", set("second")).unwrap();
        for (file, expected) in [(&first, "first"), (&second, "second")] {
            let target = r#"/metadata/"custom.Project/State""#;
            let node = file.get(target).unwrap();
            assert_eq!(node.path().to_string(), target);
            let value = serde_json::to_value(node.view()).unwrap();
            assert_eq!(value["format"]["custom.Project/State"], expected, "{path}");
            let found = file.query(target).unwrap().first().unwrap().unwrap();
            assert_eq!(serde_json::to_value(found.view()).unwrap(), value);
        }
    }
}

#[test]
fn typed_creation_keeps_text_keywords_and_clocks() {
    for format in [Docx, Rtf] {
        let options = litchi_ops::CreateOptions::new().metadata(litchi_core::Metadata {
            title: Some("At creation".into()),
            company: Some("Publisher".into()),
            keywords: vec!["North".into(), "West".into()],
            created: Some("2024-04-03T15:20:00Z".parse().unwrap()),
            ..Default::default()
        });
        let file = litchi_ops::create_with(format, &options).unwrap();
        let saved = open_bytes(file.to_bytes().unwrap()).unwrap();
        let props = read(&saved, "/metadata");
        assert_eq!(props["title"], "At creation");
        assert_eq!(props["company"], "Publisher");
        assert_eq!(props["keywords"], json!(["North", "West"]));
        assert_eq!(
            props["created"],
            if format == Docx {
                "2024-04-03T15:20:00Z"
            } else {
                "2024-04-03T15:20:00"
            }
        );
    }
}

#[test]
fn document_properties_replay_in_one_edit_in_both_modes() {
    use litchi_ops::BatchMode;
    for format in [Doc, Docx, Xls, Xlsx, Xlsb, Ppt, Pptx, Rtf, Ods, Odp] {
        let mut fields = litchi_ops::Props::from_props(props! {Key::wire("title")=>"Test",Key::wire("author")=>"Kim",Key::wire("keywords")=>"West,Blue"}).unwrap();
        if !matches!(format, Ods | Odp) {
            fields.push(Key::wire("lastPrinted"), "2026-01-02T10:20:00Z");
            fields.push(Key::wire("version"), "11");
        }
        if matches!(format, Doc | Docx | Ppt | Pptx | Xls | Xlsx | Xlsb) {
            fields.push(Key::wire("custom.Reviewed"), true);
            fields.push(Key::wire("application"), "Publisher");
        }
        let file = create(format).unwrap().set("/metadata", fields).unwrap();
        let before = read(&file, "/metadata");
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(format)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap_or_else(|e| panic!("{format:?} {mode:?} {e}"));
            let after = read(replay.file(), "/metadata");
            for key in ["title", "author", "keywords", "custom.Reviewed"] {
                assert_eq!(after[key], before[key], "{format:?} {mode:?} {key}");
            }
        }
    }
}

#[test]
fn conflicting_spellings_do_not_win_by_order() {
    for format in [Doc, Docx, Xls, Xlsx, Xlsb, Ppt, Pptx, Rtf, Ods, Odp, Odt] {
        let (a, b) = match format {
            Ods | Odp => ("author", "creator"),
            Odt => ("title", "Title"),
            _ => ("company", "extended.company"),
        };
        for (left, right) in [(a, b), (b, a)] {
            let file = create(format).unwrap();
            assert!(
                file.set(
                    "/metadata",
                    props! {Key::wire(left)=>"X",Key::wire(right)=>"Y"}
                )
                .is_err(),
                "{format:?}"
            );
        }
    }
}

#[test]
fn metadata_does_not_clear_restored_array_results() {
    use litchi_ops::BatchMode;
    let file = litchi_ops::open("../../test-data/microsoft-office/excel/excel-formula-owners.xlsx")
        .unwrap();
    let dump = file.dump().unwrap();
    let title = read(&file, "/metadata")["author"].clone();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = create(Xlsx).unwrap().batch(dump.items(), mode).unwrap();
        assert_eq!(read(commit.file(), "/metadata")["author"], title);
        for (cell, number) in [("C4", 20), ("C5", 60), ("C6", 120), ("C7", 200)] {
            let node = commit
                .file()
                .get(format!("/sheet[1]/{cell}").as_str())
                .unwrap();
            assert_eq!(
                node.view().text().unwrap().as_deref(),
                Some(number.to_string().as_str())
            );
        }
    }
}

#[test]
fn image_metadata_exposes_the_full_odf_writer() {
    let file = create(Odi)
        .unwrap()
        .set(
            "/metadata",
            props! {Key::wire("language")=>"en-US",Key::wire("lastModifiedBy")=>"Kim"},
        )
        .unwrap();
    assert_eq!(read(&file, "/metadata/language")["language"], "en-US");
    assert_eq!(read(&file, "/metadata")["lastModifiedBy"], "Kim");
}

#[test]
fn integral_custom_numbers_keep_their_storage_on_read_back() {
    for format in [Doc, Docx, Ppt, Pptx, Xls, Xlsx, Xlsb] {
        let key = Key::wire("custom.Score");
        let file = create(format)
            .unwrap()
            .set("/metadata", props! {key.clone()=>1.0})
            .unwrap();
        let score = read(&file, "/metadata")["custom.Score"].as_i64().unwrap();
        let before = file.to_bytes().unwrap();
        let same = file.set("/metadata", props! {key.clone()=>score}).unwrap();
        assert_eq!(same.to_bytes().unwrap(), before, "{format:?}");
        let changed = file.set("/metadata", props! {key=>2_i64}).unwrap();
        assert_eq!(read(&changed, "/metadata")["custom.Score"], 2);
    }
}

#[test]
fn word_body_edits_keep_the_property_parts_visible() {
    let original = create(Docx)
        .unwrap()
        .add(
            "/body",
            litchi_ops::NewNode::wire("paragraph").prop(Key::wire("text"), "Report"),
        )
        .unwrap()
        .into_file()
        .set(
            "/metadata",
            props! {Key::wire("custom.Region")=>"East", Key::wire("company")=>"Studio"},
        )
        .unwrap();
    let source = open_bytes(original.to_bytes().unwrap()).unwrap();
    let changed = source
        .set("/body/p[1]", props! {Key::wire("tabs")=>"720:left"})
        .unwrap();
    let props = read(&changed, "/metadata");
    assert_eq!(props["company"], "Studio");
    assert_eq!(props["custom.Region"], "East");
    assert!(changed.dump().unwrap().warnings().is_empty());
}

#[cfg(feature = "numbers")]
#[path = "metadata_read/sheets.rs"]
mod sheets;

#[path = "metadata_read/selection.rs"]
mod selection;

#[path = "metadata_read/privacy.rs"]
mod privacy;

#[path = "metadata_read/language.rs"]
mod language;

#[path = "metadata_read/limits.rs"]
mod limits;

#[path = "metadata_read/keywords.rs"]
mod keywords;
