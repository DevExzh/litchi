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

pub(super) fn check_paths(slide_target: &str, root_target: &str) {
    let file = linked();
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
    let source = open_bytes(output.finish().unwrap().into_inner()).unwrap();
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
        check_paths(jump, root);
    }
}
