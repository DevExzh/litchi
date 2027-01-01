//! A transfer and its overrides are one reversible command.
use super::{BatchMode, Code, SemanticLimits, applied, failed, items, layout_value, open, text};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{EditOptions, File};

use std::{
    collections::BTreeMap,
    io::{Cursor, Read as _},
};

#[path = "transfers/boxes.rs"]
mod boxes;
#[path = "transfers/moves.rs"]
mod moves;
#[path = "transfers/ranges.rs"]
mod ranges;
#[path = "transfers/related.rs"]
mod related;
#[path = "transfers/removals.rs"]
mod removals;
#[path = "transfers/stories.rs"]
mod stories;
#[path = "transfers/whole.rs"]
mod whole;

fn parts(file: &File) -> BTreeMap<String, Vec<u8>> {
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut e = zip.by_index(i).unwrap();
            let mut b = Vec::new();
            e.read_to_end(&mut b).unwrap();
            (e.name().unwrap().into_owned(), b)
        })
        .collect()
}

fn check(file: &File, json: &str) -> File {
    let input = items(json);
    let mut single = file.clone();
    for (index, item) in input.iter().enumerate() {
        single = single
            .apply(item)
            .unwrap_or_else(|err| panic!("transfer {index} failed with {}", err.message()))
            .into_file();
    }
    let bytes = single.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = file.batch(&input, mode).unwrap();
        assert!(edit.value().iter().all(|item| applied(item).changed));
        assert_eq!(parts(edit.file()), parts(&single));
        let undo = edit.patch().inverse().apply(edit.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), file.to_bytes().unwrap());
        assert_eq!(
            edit.patch().apply(&undo).unwrap().to_bytes().unwrap(),
            edit.file().to_bytes().unwrap()
        );
    }
    litchi_ops::open_bytes(bytes).unwrap()
}

fn content(file: &File, path: &str) -> String {
    file.get(litchi_ops::path::raw::path(path).unwrap())
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn move_formats_the_source_and_counts_once_even_when_it_changes_parents() {
    let payload = r#"[{"command":"move","path":"/body/p[1]/r[2]","to":"/body/paragraph[2]",
        "before":"/body/p[2]/r[1]","props":{"text":"moved","bold":true}}]"#;
    let limits = SemanticLimits::builder()
        .max_operations(1)
        .unwrap()
        .build()
        .unwrap();
    for eager in [true, false] {
        let file = open(eager);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file
                .batch_with_options(
                    items(payload),
                    mode,
                    EditOptions::new().semantic_limits(limits),
                )
                .unwrap();
            assert_eq!(commit.diagnostics().operations(), 1);
            assert!(applied(&commit.value()[0]).changed);
            let result = commit.file();
            assert_eq!(content(result, "/body/p[1]"), "FIRST_PRIVATE");
            assert_eq!(content(result, "/body/p[2]"), "movedsecond");
            assert_eq!(
                layout_value(result, "/body/p[2]/r[1]", "bold").as_deref(),
                Some("true")
            );
            assert_eq!(layout_value(result, "/body/p[2]/r[2]", "bold"), None);
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(result)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn invalid_moves_discard_their_own_assignments_in_best_effort() {
    let file = open(false);
    let payload = r#"[
        {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"prior"}},
        {"command":"move","path":"/body/p[1]/r[1]","to":"/body/p[1]","after":"/body/p[2]/r[1]","props":{"text":"wrong"}},
        {"command":"move","path":"/body/p[1]/r[1]","index":99,"props":{"text":"lost"}},
        {"command":"move","path":"/body/p[2]","to":"/body","before":"/body/p[1]"}
    ]"#;
    assert_eq!(
        file.batch(items(payload), BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(1)
    );
    let commit = file.batch(items(payload), BatchMode::BestEffort).unwrap();
    failed(&commit.value()[1], 1, Code::InvalidArgument);
    assert!(matches!(
        commit.value()[2],
        litchi_ops::ItemResult::Failed(_)
    ));
    assert!(applied(&commit.value()[3]).changed);
    assert_eq!(text(commit.file()), "second");
    assert_eq!(content(commit.file(), "/body/p[2]"), "priortail");
}

#[test]
fn move_warn_skips_only_unsupported_keys() {
    let payload = r#"[{"command":"move","path":"/body/p[1]","index":1,"props":{"UnKnOwN":1,"align":"center"}}]"#;
    let file = open(false);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let commit = file.batch_with(items(payload), &opts).unwrap();
        assert_eq!(
            applied(&commit.value()[0]).warnings[0].property_wire(),
            Some("UnKnOwN")
        );
        assert_eq!(text(commit.file()), "second");
        assert_eq!(
            layout_value(commit.file(), "/body/p[2]", "align").as_deref(),
            Some("center")
        );
        let invalid = payload.replace("\"UnKnOwN\":1", "\"bold\":\"maybe\"");
        match file.batch_with(items(&invalid), &opts) {
            Err(e) => assert_eq!(e.code(), Code::InvalidValue),
            Ok(c) => {
                failed(&c.value()[0], 0, Code::InvalidValue);
                assert_eq!(c.file().to_bytes().unwrap(), file.to_bytes().unwrap());
            },
        }
    }
}

#[test]
fn move_rejects_conflicting_spellings_even_in_warning_mode() {
    for props in [
        r#""bold":true,"BOLD":false"#,
        r#""font.bold":true,"bold":true"#,
        r#""bold":true,"font.bold":false"#,
    ] {
        let payload =
            format!(r#"[{{"command":"move","path":"/body/p[1]","index":1,"props":{{{props}}}}}]"#);
        let options = Options::new().unsupported(Unsupported::Warn);
        assert_eq!(
            open(false)
                .apply_with(&items(&payload)[0], &options)
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn copies_follow_prior_edits_and_update_only_their_new_elements() {
    let payload = r#"[
        {"command":"set","path":"/body/p[2]/r[1]","props":{"bold":true}},
        {"command":"add","parent":"/body","from":"/body/p[2]","before":"/body/p[1]","props":{"align":"center"}},
        {"command":"add","parent":"/body/p[1]","from":"/body/p[1]/r[1]","index":0,"props":{"text":"start","NoSuchKey":true}},
        {"command":"add","parent":"/body","from":"/body/p[1]","props":{"align":"center"}}
    ]"#;
    for eager in [true, false] {
        let file = open(eager);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let commit = file.batch_with(items(payload), &opts).unwrap();
            for (result, path) in
                commit.value()[1..]
                    .iter()
                    .zip(["/body/p[1]", "/body/p[1]/r[1]", "/body/p[4]"])
            {
                assert!(applied(result).changed);
                assert_eq!(applied(result).path.as_deref().unwrap().to_string(), path);
            }
            assert_eq!(
                applied(&commit.value()[2]).warnings[0].property_wire(),
                Some("NoSuchKey")
            );
            let updated = commit.file();
            assert_eq!(text(updated), "start");
            assert_eq!(content(updated, "/body/p[4]"), "startsecond");
            assert_eq!(content(updated, "/body/p[3]"), "second");
            assert_eq!(
                layout_value(updated, "/body/p[1]/r[1]", "bold").as_deref(),
                Some("true")
            );
            assert_eq!(layout_value(updated, "/body/p[3]", "align"), None);
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(updated)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn word_table_copies_have_independent_paragraph_ids() {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.docx");
    let file = litchi_ops::open_bytes(bytes.as_slice()).unwrap();
    let input = items(
        r#"[
        {"command":"add","parent":"/body","from":"/body/tbl[1]"},
        {"command":"add","parent":"/body/tbl[2]","from":"/body/tbl[2]/tr[1]","index":0}
    ]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&input, mode).unwrap();
        assert!(commit.value().iter().all(|r| applied(r).changed));
        let file = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        for row in [
            "/body/tbl[1]/tr[1]",
            "/body/tbl[2]/tr[1]",
            "/body/tbl[2]/tr[2]",
        ] {
            assert_eq!(content(&file, &format!("{row}/tc[1]/p[1]")), "Item");
        }
        let xml = super::main_document_xml(&file);
        let mut ids = std::collections::HashSet::new();
        for attr in xml.split("w14:paraId=\"").skip(1) {
            assert!(
                ids.insert(&attr[..8]),
                "duplicate identifier {}",
                &attr[..8]
            );
        }
        assert!(
            ids.len()
                > super::main_document_xml(&litchi_ops::open_bytes(bytes.as_slice()).unwrap())
                    .matches("w14:paraId=")
                    .count()
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes.as_slice()
        );
    }
}

#[test]
fn failed_control_copy_does_not_consume_an_identifier() {
    let file = open(false);
    let input = items(
        r#"[
        {"command":"add","parent":"/body","type":"sdt","props":{"text":"original"}},
        {"command":"add","parent":"/body","from":"/body/sdt[1]","props":{"lock":"garbage"}},
        {"command":"add","parent":"/body","from":"/body/sdt[1]","props":{"text":"copy"}},
        {"command":"add","parent":"/body","type":"sdt","props":{"text":"last"}}
    ]"#,
    );
    let commit = file.batch(&input, BatchMode::BestEffort).unwrap();
    failed(&commit.value()[1], 1, Code::InvalidValue);
    let result = commit.file();
    for (index, expected) in [(1, "original"), (2, "copy"), (3, "last")] {
        assert_eq!(
            content(result, &format!("/body/sdt[@sdtId={index}]")),
            expected
        );
    }
}

#[test]
fn copy_history_charges_the_final_text_and_allocates_each_nested_control() {
    let file = open(false);
    let input = items(
        r#"[{"command":"add","from":"/body/p[2]","parent":"/body","props":{"text":"A longer final text"}}]"#,
    );
    let commit = file.apply(&input[0]).unwrap();
    assert_eq!(
        commit.diagnostics().snapshot_bytes(),
        super::main_document_xml(&file).len() + super::main_document_xml(commit.file()).len()
    );
    let controls = items(
        r#"[
        {"command":"add","parent":"/body/p[1]","type":"sdt","props":{"text":"left"}},
        {"command":"add","parent":"/body/p[1]","type":"sdt","props":{"text":"right"}},
        {"command":"add","parent":"/body","from":"/body/p[1]"}
    ]"#,
    );
    let result = file.batch(controls, BatchMode::Atomic).unwrap();
    for (index, text) in [(3, "left"), (4, "right")] {
        assert_eq!(
            content(result.file(), &format!("/body/p[3]/sdt[@sdtId={index}]")),
            text
        );
    }
}

#[test]
fn adjacent_table_copies_keep_a_paragraph_between_tables() {
    let file = open(false);
    let input = items(
        r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":2,"cols":2}},
        {"command":"add","parent":"/body","from":"/body/tbl[1]"},
        {"command":"add","parent":"/body","from":"/body/tbl[2]","before":"/body/tbl[1]"}
    ]"#,
    );
    let result = file.batch(input, BatchMode::Atomic).unwrap();
    let xml = super::main_document_xml(result.file());
    let between = xml
        .split("</w:tbl>")
        .skip(1)
        .take(2)
        .filter(|s| s.starts_with("<w:p "))
        .count();
    assert_eq!(between, 2);
}

#[test]
fn copying_before_a_wrapped_row_preserves_the_wrapper_and_addresses_the_copy() {
    let row =
        |text: &str| format!("<w:tr><w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr>");
    let wrapped = format!(
        "<w:sdt><w:sdtPr/><w:sdtContent>{}</w:sdtContent></w:sdt>",
        row("wrapped")
    );
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid>{}{wrapped}{}</w:tbl>"#,
        row("first"),
        row("last")
    );
    let file = litchi_ops::open_bytes(super::bytes_with_xml(
        &super::XML.replace("<w:body>", &format!("<w:body>{table}")),
    ))
    .unwrap();
    let input = items(
        r#"[{"command":"add","parent":"/body/tbl[1]","from":"/body/tbl[1]/tr[1]","before":"/body/tbl[1]/tr[2]"}]"#,
    );
    let result = file.apply(&input[0]).unwrap();
    let path = result.value().path.as_ref().unwrap();
    assert_eq!(path.to_string(), "/body/tbl[1]/tr[2]");
    assert_eq!(
        content(result.file(), &format!("{path}/tc[1]/p[1]")),
        "first"
    );
    assert!(
        super::main_document_xml(result.file()).contains(&format!("{}{wrapped}", row("first")))
    );
}

#[test]
fn a_tracked_run_replacement_cannot_move_only_one_side_of_the_revision() {
    let input = items(
        r#"[{"command":"move","path":"/body/p[1]/r[1]","after":"/body/p[1]/r[2]",
        "props":{"Revision.Author":"Pat","text":"new","revision.id":91}}]"#,
    );
    let file = open(false);
    let strict = file.apply(&input[0]).unwrap_err();
    assert_eq!(strict.code(), Code::UnsupportedProperty);
    assert_eq!(strict.property_wire(), Some("Revision.Author"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let commit = file.batch_with(&input, &opts).unwrap();
        let warnings = &applied(&commit.value()[0]).warnings;
        assert_eq!(warnings.len(), 2);
        assert_eq!(warnings[0].property_wire(), Some("Revision.Author"));
        assert_eq!(warnings[1].property_wire(), Some("revision.id"));
        assert_eq!(commit.file().to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}
