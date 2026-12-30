use super::{REV, bulk::action};
use crate::{BatchMode, OpenOptions, SourceMode};
use std::io::{Cursor, Read as _, Write as _};

fn story_package(main: &str, contents: &str) -> Vec<u8> {
    package_with_header(&format!("<w:p>{main}</w:p>"), contents, None)
}

fn package_with_header(main: &str, contents: &str, header: Option<&str>) -> Vec<u8> {
    const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let document = format!(r#"<w:document xmlns:w="{WORD}"><w:body>{main}</w:body></w:document>"#);
    let mut rels = String::from(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    let parts = [
        ("header", "hdr", ""),
        ("footer", "ftr", ""),
        ("footnotes", "footnotes", "footnote"),
        ("endnotes", "endnotes", "endnote"),
        ("comments", "comments", "comment"),
        ("settings", "settings", ""),
    ];
    for (i, (kind, _, _)) in parts.iter().enumerate() {
        rels.push_str(&format!(r#"<Relationship Id="r{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="item{i}.xml"/>"#));
    }
    rels.push_str("</Relationships>");
    let mut base =
        zip::ZipArchive::new(Cursor::new(super::super::package(&document, Some(&rels)))).unwrap();
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    let mut types = String::new();
    for i in 0..base.len() {
        let mut source = base.by_index(i).unwrap();
        if source.name().unwrap() == "[Content_Types].xml" {
            source.read_to_string(&mut types).unwrap();
        } else {
            zip.raw_copy_file(source).unwrap();
        }
    }
    types.truncate(types.find("</Types>").unwrap());
    for (i, (kind, root, element)) in parts.iter().enumerate() {
        let body = match *kind {
            "settings" => "<w:trackRevisions/>".to_owned(),
            "header" => header.map_or_else(|| format!("<w:p>{contents}</w:p>"), str::to_owned),
            "footer" => format!("<w:p>{contents}</w:p>"),
            _ => format!(r#"<w:{element} w:id="1"><w:p>{contents}</w:p></w:{element}>"#),
        };
        types.push_str(&format!(r#"<Override PartName="/word/item{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#));
        let xml = format!(r#"<w:{root} xmlns:w="{WORD}">{body}</w:{root}>"#);
        zip.start_file(format!("word/item{i}.xml"), options)
            .unwrap();
        zip.write_all(xml.as_bytes()).unwrap();
    }
    zip.start_file("[Content_Types].xml", options).unwrap();
    write!(zip, "{types}</Types>").unwrap();
    zip.finish().unwrap().into_inner()
}

fn part(file: &crate::File, i: usize) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    zip.by_name(&format!("word/item{i}.xml"))
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

#[test]
fn related_stories_are_reviewed_once_even_without_a_main_revision() {
    for source in [SourceMode::Auto, SourceMode::Eager] {
        for body in ["", REV] {
            let file = crate::open_bytes_with(
                story_package(body, REV),
                &OpenOptions::new().source_mode(source),
            )
            .unwrap();
            let original = file.to_bytes().unwrap();
            for (verb, word) in [("accept", "new"), ("reject", "old")] {
                if !body.is_empty() {
                    let indexed = file
                        .set("/revision[1]", crate::Props::from_wire([("action", verb)]))
                        .unwrap();
                    assert_eq!(part(&indexed, 0), part(&file, 0));
                }
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let commit = file.batch(&[action(verb)], mode).unwrap();
                    assert!(commit.diagnostics().changed(), "{:?}", commit.value());
                    for i in 0..5 {
                        let expected =
                            part(&file, i).replace(REV, &format!("<w:r><w:t>{word}</w:t></w:r>"));
                        assert_eq!(part(commit.file(), i), expected);
                    }
                    assert_eq!(part(commit.file(), 5), part(&file, 5));
                    assert_eq!(
                        commit
                            .patch()
                            .inverse()
                            .apply(commit.file())
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        original
                    );
                    let twice = commit.file().apply(action(verb)).unwrap();
                    assert!(!twice.value().changed);
                    assert_eq!(
                        twice.file().to_bytes().unwrap(),
                        commit.file().to_bytes().unwrap()
                    );
                }
            }
        }
    }
}

const CONTROL: &str = "<w:sdt><w:sdtPr/><w:sdtContent><w:p/><w:p/></w:sdtContent></w:sdt>";

fn marked(kind: &str, runs: &str) -> String {
    format!(r#"<w:p><w:pPr><w:rPr><w:{kind} w:id="7" w:author="Ada"/></w:rPr></w:pPr>{runs}</w:p>"#)
}

#[test]
fn dependent_marks_stay_together_without_blocking_other_changes() {
    for (kind, verb, word) in [("del", "accept", "new"), ("ins", "reject", "old")] {
        let first = marked(kind, "<w:r><w:t>A</w:t></w:r>");
        let chain = format!("{first}{}{CONTROL}", marked(kind, ""));
        let safe = format!("<w:p>{REV}</w:p>");
        let mixed = format!("{chain}{safe}");
        for (main, header, name) in [
            (&mixed, &safe, "document"),
            (&safe, &mixed, "/word/item0.xml"),
        ] {
            let file = crate::open_bytes(package_with_header(main, REV, Some(header))).unwrap();
            let result = file.apply(action(verb)).unwrap();
            let reviewed = result.file();
            let body = super::doc_xml(reviewed);
            let hdr = part(reviewed, 0);
            assert!((if name == "document" { &body } else { &hdr }).contains(&chain));
            for xml in [body, hdr, part(reviewed, 1)] {
                assert!(xml.contains(&format!(">{word}<")) && !xml.contains(REV));
            }
            let warnings = &result.value().warnings;
            assert_eq!(warnings.len(), 2);
            for (n, warning) in warnings.iter().enumerate() {
                assert!(
                    warning
                        .message()
                        .contains(&format!("{name} /revision[{}]", n + 1))
                );
            }
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(reviewed)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn dense_conflicts_in_a_header_leave_the_body_and_other_stories_editable() {
    let mark = marked("del", "<w:r><w:t>A</w:t></w:r>");
    let paragraph = format!("<w:p>{REV}</w:p>");
    let header = format!("{mark}{CONTROL}{}", paragraph.repeat(3)).repeat(30);
    let file = crate::open_bytes(package_with_header(&paragraph, REV, Some(&header))).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(&[action("accept")], mode).unwrap();
        let crate::ItemResult::Applied(applied) = &result.value()[0] else {
            panic!()
        };
        assert!(applied.changed && !applied.warnings.is_empty());
        assert!(
            applied
                .warnings
                .iter()
                .all(|w| w.message().contains("/word/item0.xml"))
        );
        assert!(super::doc_xml(result.file()).contains(">new<"));
        assert!(part(result.file(), 1).contains(">new<"));
        let hdr = part(result.file(), 0);
        assert_eq!(hdr.matches(&mark).count(), 30);
        assert!(!hdr.contains(REV));
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn direct_setters_skip_an_unsafe_secondary_story_as_a_unit() {
    let paragraph = format!("<w:p>{REV}</w:p>");
    let mark = marked("del", "<w:r><w:t>A</w:t></w:r>");
    for header in [
        format!("{paragraph}{mark}{CONTROL}"),
        "<w:p><w:ins></w:p>".to_owned(),
    ] {
        for source in [SourceMode::Auto, SourceMode::Eager] {
            let file = crate::open_bytes_with(
                package_with_header(&paragraph, REV, Some(&header)),
                &OpenOptions::new().source_mode(source),
            )
            .unwrap();
            let props = || crate::Props::from_wire([("action", "accept")]);
            let updated = file.set("/revision", props()).unwrap();
            assert!(super::doc_xml(&updated).contains(">new<"));
            assert_eq!(part(&updated, 0), part(&file, 0));
            assert!(part(&updated, 1).contains(">new<"));
            let commit = file.edit(|edit| edit.set("/revision", props())).unwrap();
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                updated.to_bytes().unwrap()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn an_unsafe_header_cannot_fail_an_empty_body_command() {
    let header = format!("{}{CONTROL}", marked("del", "<w:r><w:t>A</w:t></w:r>"));
    let file = crate::open_bytes(package_with_header("<w:p/>", "", Some(&header))).unwrap();
    let result = file.apply(action("accept")).unwrap();
    assert!(!result.value().changed);
    assert_eq!(result.value().warnings.len(), 1);
    assert!(
        result.value().warnings[0]
            .message()
            .contains("/word/item0.xml")
    );
    assert_eq!(result.file().to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn secondary_stories_cannot_spend_the_main_story_snapshot_budget() {
    use crate::{EditOptions, Props, batch, transaction::SemanticLimits};
    let body = crate::open_bytes(story_package(REV, "")).unwrap();
    let reviewed = body.apply(action("accept")).unwrap();
    let charge = reviewed.diagnostics().snapshot_bytes();
    let file = crate::open_bytes(story_package(REV, REV)).unwrap();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(charge)
        .unwrap()
        .build()
        .unwrap();
    let edit = EditOptions::new().semantic_limits(limits);
    let options = batch::Options::new().edit_options(edit);
    let result = file.apply_with(action("accept"), &options).unwrap();
    assert_eq!(result.diagnostics().snapshot_bytes(), charge);
    assert_eq!(result.value().warnings.len(), 5);
    assert_eq!(
        super::doc_xml(result.file()),
        super::doc_xml(reviewed.file())
    );
    for i in 0..5 {
        assert_eq!(part(result.file(), i), part(&file, i));
    }
    let direct = file
        .edit_with_options(edit, |tx| {
            tx.set("/revision", Props::from_wire([("action", "accept")]))
        })
        .unwrap();
    assert_eq!(
        direct.file().to_bytes().unwrap(),
        result.file().to_bytes().unwrap()
    );
}

#[test]
fn pending_stories_are_reported_in_part_order_across_reopens() {
    let blocked = format!("<w:sdt><w:sdtContent>{REV}</w:sdtContent></w:sdt>");
    let bytes = story_package(REV, &blocked);
    for source in [SourceMode::Auto, SourceMode::Eager] {
        for _ in 0..4 {
            let file =
                crate::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(source))
                    .unwrap();
            let result = file.apply(action("reject")).unwrap();
            assert_eq!(result.value().warnings.len(), 10);
            for (i, warning) in result.value().warnings.iter().enumerate() {
                let original = format!("/word/item{}.xml /revision[{}]", i / 2, i % 2 + 1);
                assert!(warning.message().contains(&original), "{warning}");
            }
        }
    }
}

#[test]
fn accepting_a_header_deletion_releases_its_image_and_restores_both_stories_on_undo() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI, PackageWriter, TargetMode};
    let header = r#"<w:p><w:del w:id="11" w:author="Ada"><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="img"/></w:drawing></w:r></w:del></w:p>"#;
    let data = package_with_header(&format!("<w:p>{REV}</w:p>"), REV, Some(header));
    let mut graph = OpcPackage::from_vec(data, Default::default()).unwrap();
    let image = PackURI::new("/word/media/private.png").unwrap();
    graph.add_part(Box::new(BlobPart::new(
        image.clone(),
        "image/png".into(),
        vec![1, 2, 3],
    )));
    graph
        .get_part_mut(&PackURI::new("/word/item0.xml").unwrap())
        .unwrap()
        .rels_mut()
        .try_add_relationship(
            litchi_opc::constants::relationship_type::IMAGE.into(),
            "media/private.png".into(),
            "img".into(),
            TargetMode::Internal,
        )
        .unwrap();
    let original = PackageWriter::to_bytes(&graph).unwrap();
    let file = crate::open_bytes(original.clone()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&[action("accept")], mode).unwrap();
        let saved = commit.file().to_bytes().unwrap();
        let result = OpcPackage::from_vec(saved, Default::default()).unwrap();
        assert!(
            result.part_metadata(&image).is_none(),
            "{:?}",
            commit.value()
        );
        assert!(part(commit.file(), 1).contains(">new<"));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
    }
}
