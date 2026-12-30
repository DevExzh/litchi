use super::{REV, doc_xml, open, reopened};
use crate::{BatchItem, BatchMode, Code, ItemResult, Props, batch};

pub(super) fn action(value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some("/revision".into());
    item.props = Some(Props::from_wire([("revision.AcTiOn", value)]));
    item
}

#[test]
fn bulk_review_preserves_a_blocked_join_and_reports_its_original_position() {
    for (kind, verb, text) in [("del", "accept", "new"), ("ins", "reject", "old")] {
        let blocked = format!(
            r#"<w:p><w:pPr><w:rPr><w:{kind} w:id="8" w:author="Ada"/></w:rPr></w:pPr><w:r><w:t>keep</w:t></w:r></w:p><w:sdt><w:sdtPr/><w:sdtContent><w:p/><w:p/></w:sdtContent></w:sdt>"#
        );
        let body = format!("<w:p>{REV}</w:p>{blocked}<w:p>{REV}</w:p>");
        for eager in [false, true] {
            let file = open(&body, eager);
            let item = action(verb);
            let one = file.apply(&item).unwrap();
            let [warning] = &*one.value().warnings else {
                panic!("{:?}", one.value())
            };
            assert_eq!(warning.code(), Code::UnsupportedCapability);
            assert_eq!(warning.property_wire(), Some("revision.AcTiOn"));
            assert!(warning.message().contains("/revision[3]"));
            assert!(warning.message().contains("before the command"));
            assert!(warning.message().contains("w:sdt"));
            let xml = doc_xml(one.file());
            assert!(xml.contains(&blocked));
            assert_eq!(xml.matches(&format!(">{text}<")).count(), 2);
            assert_eq!(reopened(one.file()).query("revision").unwrap().count(), 1);
            // No warning channel is available to a direct setter.
            assert_eq!(
                file.set("/revision", Props::from_wire([("action", verb)]))
                    .unwrap_err()
                    .code(),
                Code::UnsupportedCapability
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let mut warned = item.clone();
                warned
                    .props
                    .as_mut()
                    .unwrap()
                    .push(crate::Key::wire("nAtivePath"), "readonly");
                let options = batch::Options::new()
                    .mode(mode)
                    .unsupported(batch::Unsupported::Warn);
                let batch = file.batch_with(&[warned], &options).unwrap();
                let ItemResult::Applied(result) = &batch.value()[0] else {
                    panic!()
                };
                assert!(result.changed);
                assert_eq!(result.warnings.len(), 2);
                assert_eq!(result.warnings[0].property_wire(), Some("nAtivePath"));
                assert_eq!(result.warnings[1].code(), Code::UnsupportedProperty);
                assert_eq!(result.warnings[1].property_wire(), Some("revision.AcTiOn"));
                assert_eq!(doc_xml(batch.file()), xml);
                assert_eq!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn a_split_field_blocks_only_its_own_deletion() {
    let field = r#"<w:del w:id="9" w:author="Ada"><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:del><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let file = open(&format!("<w:p>{field}{REV}</w:p>"), false);
    let result = file.apply(action("accept")).unwrap();
    let xml = doc_xml(result.file());
    assert!(xml.contains(field));
    assert!(xml.contains(">new<") && !xml.contains(">old<"));
    assert_eq!(result.value().warnings.len(), 1);
    assert!(result.value().warnings[0].message().contains("field"));
}

#[test]
fn repeated_controls_do_not_hide_safe_changes_later_in_the_document() {
    let blocked = format!("<w:sdt><w:sdtContent><w:p>{REV}</w:p></w:sdtContent></w:sdt>");
    let file = open(&format!("{blocked}<w:p>{REV}</w:p>").repeat(120), false);
    let result = file.apply(action("accept")).unwrap();
    let xml = doc_xml(result.file());
    assert_eq!(xml.matches(&blocked).count(), 120);
    assert_eq!(xml.matches(">new<").count(), 240);
    assert_eq!(xml.matches(">old<").count(), 120);
    assert_eq!(result.value().warnings.len(), 240);
}

#[test]
fn a_bookmark_at_the_start_of_the_cell_does_not_expand_to_cover_joined_text() {
    let start = r#"<w:bookmarkStart w:id="2" w:name="cell"/>"#;
    let end = r#"<w:bookmarkEnd w:id="2"/>"#;
    for (kind, verb) in [("del", "accept"), ("ins", "reject")] {
        let body = format!(
            r#"<w:p><w:pPr><w:rPr><w:{kind} w:id="1" w:author="A"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:tcPr/>{start}<w:p><w:r><w:t>B</w:t></w:r>{end}</w:p></w:tc></w:tr></w:tbl>"#
        );
        let reviewed = open(&body, false).apply(action(verb)).unwrap();
        assert!(reviewed.value().warnings.is_empty());
        assert!(doc_xml(reviewed.file()).contains(&format!(
            "<w:tcPr/><w:p><w:r><w:t>A</w:t></w:r>{start}<w:r><w:t>B</w:t></w:r>{end}</w:p>"
        )));
    }
}

#[test]
fn an_entirely_blocked_review_keeps_every_warning_and_changes_no_bytes() {
    let file = open(
        &format!("<w:sdt><w:sdtContent><w:p>{REV}</w:p></w:sdtContent></w:sdt>"),
        false,
    );
    let command = action("reject");
    let err = file.apply(&command).unwrap_err();
    assert!(err.message().contains("/revision[1]"));
    assert_eq!(err.warnings().len(), 1);
    let options = batch::Options::new().unsupported(batch::Unsupported::Warn);
    let skipped = file.apply_with(&command, &options).unwrap();
    assert!(!skipped.value().changed);
    assert_eq!(skipped.value().warnings.len(), 2);
    assert_eq!(skipped.file().to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn tracked_cells_in_controls_keep_their_paragraph_marks_with_their_content() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(
        "../../test-data/libreoffice-core/sw/qa/extras/ooxmlexport/data/tdf157011_ins_del_empty_cols.docx",
    );
    let file = crate::open_bytes(std::fs::read(path).unwrap()).unwrap();
    for verb in ["accept", "reject"] {
        let all = file.apply(action(verb)).unwrap();
        let grid = file
            .set("/revision[1]", Props::from_wire([("action", verb)]))
            .unwrap();
        assert_eq!(doc_xml(all.file()), doc_xml(&grid));
        assert_eq!(all.value().warnings.len(), 27);
        assert_eq!(reopened(all.file()).query("revision").unwrap().count(), 27);
    }
}
