//! Preservation of presentation and drawing references across slide deletion.
use super::{batch_remove, fixture, texts};
use litchi_opc::{OpcPackage, PackURI};
use litchi_ops::{BatchMode, File, Key, NewNode, open_bytes, props};

fn package(file: &File) -> OpcPackage {
    OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap()
}

fn save(pkg: &OpcPackage) -> File {
    open_bytes(litchi_opc::PackageWriter::to_bytes(pkg).unwrap()).unwrap()
}

fn change(pkg: &mut OpcPackage, name: &str, anchor: &str, value: &str) {
    let part = pkg.get_part_mut(&PackURI::new(name).unwrap()).unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    assert!(xml.contains(anchor));
    part.set_blob(xml.replacen(anchor, value, 1).into_bytes());
}

fn linked() -> File {
    fixture()
        .set(
            "/slide[1]/shape[1]",
            props! { Key::wire("link") => "slide[2]"},
        )
        .unwrap()
}

fn check_removal(file: &File) -> File {
    let before = file.to_bytes().unwrap();
    let item = batch_remove("/slide[2]");
    let single = file
        .apply(&item)
        .unwrap_or_else(|e| panic!("{}", e.message()));
    let saved = single.file().to_bytes().unwrap();
    let reopened = open_bytes(saved.clone()).unwrap();
    assert_eq!(texts(&reopened), ["A", "C"]);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch([item.clone()], mode).unwrap();
        assert!(saved == result.file().to_bytes().unwrap());
        let undo = result.patch().inverse().apply(result.file()).unwrap();
        assert!(undo.to_bytes().unwrap() == before);
        assert!(result.patch().apply(&undo).unwrap().to_bytes().unwrap() == saved);
    }
    reopened
}

#[test]
fn nonmember_removal_and_slide_copy_preserve_custom_shows() {
    for file in [fixture(), linked()] {
        let mut pkg = package(&file);
        let main = pkg.main_document_part().unwrap();
        let id = main
            .rels()
            .iter()
            .find(|r| r.target_ref() == "slides/slide1.xml")
            .unwrap()
            .r_id();
        let show = format!(
            r#"<p:custShowLst><p:custShow name="Opening" id="0"><p:sldLst><p:sld r:id="{id}"/></p:sldLst></p:custShow></p:custShowLst>"#
        );
        change(
            &mut pkg,
            "/ppt/presentation.xml",
            "<p:defaultTextStyle>",
            &format!("{show}<p:defaultTextStyle>"),
        );
        let source = save(&pkg);
        let copy = source
            .add("/", NewNode::copy_from("/slide[2]"))
            .unwrap()
            .file;
        assert_eq!(texts(&copy), ["A", "B", "C"]);
        assert!(copy.get("/slide[4]").is_ok());
        for result in [copy, check_removal(&source)] {
            let out = package(&result);
            assert!(
                std::str::from_utf8(out.main_document_part().unwrap().blob())
                    .unwrap()
                    .contains(&show)
            );
        }
    }
}

fn with_paths(file: File, slide_target: &str, root_target: &str) -> File {
    use std::io::{Cursor, Read, Write};
    let bytes = file.to_bytes().unwrap();
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        let mut m = input.by_index(i).unwrap();
        let mut data = Vec::new();
        m.read_to_end(&mut data).unwrap();
        let name = m.name().unwrap();
        if name.ends_with(".rels") {
            data = std::str::from_utf8(&data)
                .unwrap()
                .replace(
                    r#"Target="../slideLayouts/"#,
                    r#"Target="./../slideLayouts/"#,
                )
                .replace(
                    r#"Target="slide2.xml""#,
                    &format!(r#"Target="{slide_target}""#),
                )
                .replace(
                    r#"Target="slides/slide2.xml""#,
                    &format!(r#"Target="{root_target}""#),
                )
                .into_bytes();
        }
        output
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        output.write_all(&data).unwrap();
    }
    open_bytes(output.finish().unwrap().into_inner()).unwrap()
}

pub(super) fn check_paths(slide_target: &str, root_target: &str) {
    let source = with_paths(linked(), slide_target, root_target);
    let removed = check_removal(&source);
    assert_eq!(removed.query("shape[link='slide[2]']").unwrap().count(), 1);
}

#[test]
fn case_equivalent_jump_and_presentation_targets() {
    for (jump, root) in [
        ("SLIDE2.xml", "slides/slide2.xml"),
        ("slide2.xml", "Slides/Slide2.xml"),
        ("SLIDE2.xml", "Slides/Slide2.xml"),
    ] {
        let source = with_paths(linked(), jump, root);
        let bytes = source.to_bytes().unwrap();
        for mode in [litchi_ops::SourceMode::Auto, litchi_ops::SourceMode::Eager] {
            let file = litchi_ops::open_bytes_with(
                bytes.clone(),
                &litchi_ops::OpenOptions::new().source_mode(mode),
            )
            .unwrap();
            assert_eq!(file.query("shape[link='slide[2]']").unwrap().count(), 1);
        }
        check_paths(jump, root);
    }
}

#[test]
fn jumps_in_design_parts_and_notes_are_redirected() {
    use litchi_opc::constants::relationship_type as rt;
    for (path, label) in [
        ("/ppt/slideMasters/slideMaster1.xml", "master"),
        ("/ppt/slideLayouts/slideLayout1.xml", "layout"),
        ("/ppt/notesSlides/notesSlide1.xml", "notes"),
    ] {
        let mut file = fixture();
        if label == "notes" {
            file = file
                .add(
                    "/slide[1]",
                    NewNode::wire("notes").prop(Key::wire("text"), "Keep this note"),
                )
                .unwrap()
                .file;
        }
        let mut pkg = package(&file);
        let uri = PackURI::new(path).unwrap();
        let part = pkg.get_part_mut(&uri).unwrap();
        let rid = part.relate_to("../slides/slide2.xml", rt::SLIDE);
        let shape = format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="77" name="Next"><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{rid}" action="ppaction://hlinksldjump"/></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree>"#
        );
        change(&mut pkg, path, "</p:spTree>", &shape);
        let source = save(&pkg);
        let removed = check_removal(&source);
        let saved = package(&removed);
        let out = saved.get_part(&uri).unwrap();
        assert_eq!(out.blob(), pkg.get_part(&uri).unwrap().blob());
        assert_eq!(
            out.rels()
                .get(&rid)
                .unwrap()
                .target_partname()
                .unwrap()
                .as_str(),
            "/ppt/slides/slide3.xml"
        );
        let result = source.apply(batch_remove("/slide[2]")).unwrap();
        assert!(
            result
                .value()
                .warnings
                .iter()
                .any(|w| w.message().contains(label))
        );
        let empty = removed.remove("/slide[2]").unwrap();
        if label == "notes" {
            for current in [&source, &removed, &empty] {
                let node = current.get("/slide[1]/notes").unwrap();
                assert_eq!(
                    node.view().text().unwrap().as_deref(),
                    Some("Keep this note")
                );
            }
        }
        let saved = package(&empty);
        assert!(saved.get_part(&uri).unwrap().rels().get(&rid).is_none());
    }
}

#[test]
fn slide_removal_keeps_show_ranges_and_opaque_properties() {
    for file in [fixture(), linked()] {
        let mut pkg = package(&file);
        let xml=br#"<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:showPr><p:present/><p:sldRg st="2" end="3"/></p:showPr><p:extLst><p:ext uri="urn:test"><x:foo xmlns:x="urn:test"/></p:ext></p:extLst></p:presentationPr>"#;
        let path = PackURI::new("/ppt/presProps.xml").unwrap();
        pkg.get_part_mut(&path).unwrap().set_blob(xml.to_vec());
        assert_eq!(
            package(&check_removal(&save(&pkg)))
                .get_part(&path)
                .unwrap()
                .blob(),
            xml
        );
    }
}

#[test]
fn unknown_view_extension_stays_when_reordering() {
    let mut pkg = package(&fixture());
    let xml=br#"<p:viewPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:extLst><p:ext uri="urn:test"><x:foo xmlns:x="urn:test"/></p:ext></p:extLst></p:viewPr>"#;
    let path = PackURI::new("/ppt/viewProps.xml").unwrap();
    pkg.get_part_mut(&path).unwrap().set_blob(xml.to_vec());
    let file = save(&pkg);
    for result in [
        file.move_to("/slide[1]", litchi_ops::Placement::End)
            .unwrap(),
        file.swap("/slide[1]", "/slide[3]").unwrap(),
    ] {
        assert_eq!(package(&result).get_part(&path).unwrap().blob(), xml);
    }
}

#[test]
fn shared_jump_warns_once_per_named_drawing() {
    let file = linked()
        .set("/slide[1]/shape[1]", props! {Key::wire("name")=>"Arrow"})
        .unwrap();
    let result = file.apply(batch_remove("/slide[2]")).unwrap();
    let warnings = &result.value().warnings;
    assert_eq!(warnings.len(), 1, "{warnings:?}");
    assert!(warnings[0].message().contains("Arrow"));
    assert!(warnings[0].message().contains("slide 1"));
}

#[test]
fn encoded_unreserved_target_explains_the_invalid_path() {
    let file = with_paths(linked(), "slid%652.xml", "slides/slide2.xml");
    let bytes = file.to_bytes().unwrap();
    let error = file.remove("/slide[2]").unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    assert!(
        error.message().contains("relationship target"),
        "{}",
        error.message()
    );
    assert!(bytes == file.to_bytes().unwrap());
}

#[test]
fn linked_removals_use_one_commit_and_keep_each_warning_in_order() {
    let bytes = linked()
        .set("/slide[2]/shape[1]", props! {Key::wire("link")=>"slide[3]"})
        .unwrap()
        .set("/slide[3]/shape[1]", props! {Key::wire("link")=>"slide[1]"})
        .unwrap()
        .to_bytes()
        .unwrap();
    let file = open_bytes(bytes.clone()).unwrap();
    for (a, b) in [(2, 2), (2, 1), (3, 2), (1, 2), (1, 1)] {
        let remove = |n| match n {
            1 => batch_remove("/slide[1]"),
            2 => batch_remove("/slide[2]"),
            _ => batch_remove("/slide[3]"),
        };
        let first = file.apply(remove(a)).unwrap();
        let second = first.file().apply(remove(b)).unwrap();
        let expected = second.file().to_bytes().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changes = file.batch([remove(a), remove(b)], mode).unwrap();
            assert_eq!(changes.diagnostics().commits(), 1, "{a}, {b}, {mode:?}");
            assert_eq!(changes.diagnostics().operations(), 2);
            assert!(
                expected == changes.file().to_bytes().unwrap(),
                "{a} then {b}"
            );
            for (i, single) in [first.value(), second.value()].iter().enumerate() {
                let litchi_ops::ItemResult::Applied(item) = &changes.value()[i] else {
                    panic!("expected removal")
                };
                assert_eq!(item.warnings.len(), single.warnings.len());
                for (actual, want) in item.warnings.iter().zip(&single.warnings) {
                    assert_eq!(actual.message(), want.message());
                    assert_eq!(actual.item(), Some(i));
                }
            }
            let restored = changes.patch().inverse().apply(changes.file()).unwrap();
            assert!(restored.to_bytes().unwrap() == bytes);
            assert!(
                changes
                    .patch()
                    .apply(&restored)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == expected
            );
        }
        if a > b {
            let text = format!("slide[{a}], slide[{b}]");
            let selector = super::scoped_slide_query(&text);
            assert!(file.remove(selector).unwrap().to_bytes().unwrap() == expected);
        }
    }
    let bad = [
        batch_remove("/slide[2]"),
        batch_remove("/slide[3]"),
        batch_remove("/slide[1]"),
    ];
    assert_eq!(
        file.batch(bad.clone(), BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(1)
    );
    let partial = file.batch(bad, BatchMode::BestEffort).unwrap();
    assert_eq!(texts(partial.file()), ["C"]);
    assert!(matches!(&partial.value()[1],litchi_ops::ItemResult::Failed(e) if e.item()==Some(1)));
}

#[test]
fn linked_batches_preserve_relationship_spellings_and_refuse_unresolved_targets() {
    let items = [batch_remove("/slide[2]"), batch_remove("/slide[1]")];
    for jump in ["./slide2.xml", "SLIDE2.xml"] {
        let file = with_paths(linked(), jump, "Slides/Slide2.xml");
        let changes = file.batch(items.clone(), BatchMode::Atomic).unwrap();
        assert!(
            changes
                .patch()
                .inverse()
                .apply(changes.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
    }
    let file = with_paths(linked(), "slid%652.xml", "slides/slide2.xml");
    let error = file.batch(items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(0));
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
}
