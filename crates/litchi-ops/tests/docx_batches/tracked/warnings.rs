use super::super::{applied, items};
use super::{open, xml};
use litchi_ops::{
    BatchMode, Code, File,
    batch::{Options, Unsupported},
};

fn unchanged(file: &File, json: &str, skipped: &[&str]) {
    let commands = items(json);
    let cmd = &commands[0];
    assert_eq!(
        file.apply(cmd).unwrap_err().code(),
        Code::UnsupportedProperty
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let single = file.apply_with(cmd, &options).unwrap();
        let batch = file.batch_with(&commands, &options).unwrap();
        for (edited, result) in [
            (single.file(), single.value()),
            (batch.file(), applied(&batch.value()[0])),
        ] {
            assert!(!result.changed, "{json}");
            assert_eq!(edited.to_bytes().unwrap(), file.to_bytes().unwrap());
            for name in skipped {
                assert!(
                    result
                        .warnings
                        .iter()
                        .any(|w| w.property_wire() == Some(name)
                            && w.message().contains("not applied")),
                    "{:?}",
                    result.warnings
                );
            }
        }
    }
}

#[test]
fn retry_cannot_cancel_the_default_authors_table_insertion() {
    for (owner, marker, path) in [
        ("trPr", "ins", "/body/tbl[1]/tr[1]"),
        ("tcPr", "cellIns", "/body/tbl[1]/tr[1]/tc[1]"),
    ] {
        let tag = format!(r#"<w:{owner}><w:{marker} w:author="OfficeCLI" w:id="1"/></w:{owner}>"#);
        let (rp, cp) = if owner == "trPr" {
            (tag, "".to_owned())
        } else {
            ("".to_owned(), tag)
        };
        let file = open(&format!(
            "<w:tbl><w:tr>{rp}<w:tc>{cp}<w:p><w:r><w:t>ProtectMe</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        ));
        for props in [
            r#""ReViSion.Author":"Ada","revision.type":"del""#,
            r#""revision.type":"del","ReViSion.Author":"Ada""#,
        ] {
            unchanged(
                &file,
                &format!(r#"[{{"command":"remove","path":"{path}","props":{{{props}}}}}]"#),
                &["ReViSion.Author", "revision.type"],
            );
        }
    }
}

#[test]
fn a_tracking_refusal_keeps_the_whole_story_edit_out_of_the_file() {
    for (name, path) in [
        ("ooxml/docx/headerFooter.docx", "/header[2]/p[1]"),
        ("ooxml/docx/headerFooter.docx", "/footer[2]/p[1]/r[2]"),
        ("ooxml/docx/footnotes.docx", "/footnote[1]/p[1]"),
        (
            "libreoffice-core/sw/qa/core/objectpositioning/data/do-not-capture-draw-objs-on-page-draw-wrap-none.docx",
            "/body/textbox[1]/p[1]",
        ),
    ] {
        let path_to_fixture = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name);
        let file = litchi_ops::open_bytes(std::fs::read(path_to_fixture).unwrap()).unwrap();
        let file = file
            .set(
                path,
                litchi_ops::Props::from_wire([
                    ("revision.author", "Mira"),
                    ("revision.id", "77"),
                    if path.ends_with("p[1]") {
                        ("align", "right")
                    } else {
                        ("italic", "true")
                    },
                ]),
            )
            .unwrap_or_else(|e| panic!("{path} {e}"));
        for props in [
            r#""RevISION.Author":"Tia","text":"TestNew","revision.id":77"#,
            r#""revision.id":77,"text":"TestNew","RevISION.Author":"Tia""#,
        ] {
            unchanged(
                &file,
                &format!(r#"[{{"command":"set","path":"{path}","props":{{{props}}}}}]"#),
                &["RevISION.Author", "revision.id"],
            );
        }
    }
}

#[test]
fn an_independent_warning_keeps_the_requested_change_tracked() {
    let file = open("<w:p><w:r><w:t>original</w:t></w:r></w:p>");
    let commands = items(
        r#"[{"command":"set","path":"/body/p[1]","props":{"revision.author":"Ada","text":"changed","UnsupportedKey":"ignored"}}]"#,
    );
    let options = Options::new().unsupported(Unsupported::Warn);
    let updated = file.apply_with(&commands[0], &options).unwrap();
    assert_eq!(
        updated.value().warnings[0].property_wire(),
        Some("UnsupportedKey")
    );
    assert!(xml(updated.file()).contains(r#"w:author="Ada""#));
    assert_eq!(updated.file().text().unwrap().trim(), "changed");
}

#[test]
fn revision_properties_never_fall_back_to_an_ordinary_move() {
    let file =
        open("<w:p><w:r><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>");
    for props in [
        r#""ReVision.Author":"Ada""#,
        r#""ReVision.Author":"Ada","bold":true"#,
        r#""text":"edit","ReVision.Author":"Ada""#,
    ] {
        unchanged(
            &file,
            &format!(
                r#"[{{"command":"move","path":"/body/p[1]","after":"/body/p[2]","props":{{{props}}}}}]"#
            ),
            &["ReVision.Author"],
        );
    }
}

#[test]
fn a_text_box_run_addition_reports_the_tracking_request_before_staging() {
    let file=litchi_ops::open_bytes(include_bytes!("../../../../../test-data/libreoffice-core/sw/qa/core/objectpositioning/data/do-not-capture-draw-objs-on-page-draw-wrap-none.docx").to_vec()).unwrap();
    unchanged(
        &file,
        r#"[{"command":"add","parent":"/body/textbox[1]/p[1]","type":"run","props":{"revision.author":"Tia","text":"new","revision.type":"del"}}]"#,
        &["revision.author"],
    );
}

#[test]
fn read_only_revision_metadata_does_not_block_an_independent_review_action() {
    let file =
        open(r#"<w:p><w:ins w:id="2" w:author="Mira"><w:r><w:t>Ok</w:t></w:r></w:ins></w:p>"#);
    let request = items(
        r#"[{"command":"set","path":"/revision","props":{"revision.beforeLost":false,"revision.action":"accept"}}]"#,
    );
    let result = file
        .apply_with(&request[0], &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert!(result.value().changed);
    assert_eq!(result.value().warnings.len(), 1);
    assert_eq!(
        result.value().warnings[0].property_wire(),
        Some("revision.beforeLost")
    );
    assert_eq!(result.file().query("revision").unwrap().count(), 0);
}
