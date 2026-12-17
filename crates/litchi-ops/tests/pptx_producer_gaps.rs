//! PPTX structural edits on producer decks through the unified API:
//! slides that own Parts, p14 sections, and an OLE frame
//! under markup compatibility.

#![cfg(feature = "pptx")]

use std::path::{Path, PathBuf};

use litchi_ops::{File, Placement, open, open_bytes};

fn path(relative: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative)
}

fn input(relative: &str) -> (File, Vec<u8>) {
    let path = path(relative);
    (open(&path).unwrap(), std::fs::read(&path).unwrap())
}

fn slides(file: &File) -> usize {
    file.get("/")
        .unwrap()
        .children()
        .filter_map(Result::ok)
        .filter(|child| child.kind() == litchi_ops::ElementKind::Slide)
        .count()
}

fn slide_text(file: &File, slide: usize) -> Option<String> {
    let node = file.get(format!("/slide[{slide}]").as_str()).ok()?;
    node.view().text().ok()?.map(std::borrow::Cow::into_owned)
}

#[test]
fn a_slide_with_notes_comments_and_an_ole_object_is_removed() {
    let (file, _) = input("poi/test-data/slideshow/45545_Comment.pptx");
    let second = slide_text(&file, 2);
    let removed = file.remove("/slide[1]").unwrap();
    let reopened = open_bytes(removed.to_bytes().unwrap()).unwrap();
    assert_eq!(slides(&reopened), 10);
    assert_eq!(slide_text(&reopened, 1), second);
}

#[test]
fn a_sectioned_deck_moves_and_removes_slides() {
    let (file, bytes) = input("libreoffice-core/sd/qa/unit/data/pptx/slide-sections.pptx");
    let moved = file
        .move_to("/slide[1]", Placement::after("/slide[2]").unwrap())
        .unwrap();
    let back = moved.move_to("/slide[2]", Placement::Start).unwrap();
    assert_eq!(back.to_bytes().unwrap(), bytes);

    let removed = file.remove("/slide[4]").unwrap();
    let reopened = open_bytes(removed.to_bytes().unwrap()).unwrap();
    assert_eq!(slides(&reopened), 6);
}

#[test]
fn ole_frame_properties_report_the_markup_compatibility_gap() {
    let (file, bytes) = input("microsoft-office/powerpoint/powerpoint-media-objects.pptx");
    let gap = file
        .capabilities()
        .gaps()
        .find(|gap| {
            gap.subject()
                == litchi_ops::capabilities::Subject::OperationWire {
                    verb: "set",
                    element: "ole",
                    context: "markup-compatibility",
                }
        })
        .expect("OLE frame edits disclose their markup-compatibility restriction");
    assert_eq!(gap.code(), litchi_ops::Code::UnsupportedCapability);
    let ole = "/slide[4]/ole[1]";
    assert!(file.get(ole).is_ok());
    for assignment in [
        "name=Object",
        "alt=Diagram",
        "x=1in",
        "y=2in",
        "width=3in",
        "height=4in",
    ] {
        let error = file
            .set(ole, litchi_ops::props::wire_entries(&[assignment][..]))
            .expect_err("markup-compatibility frame editing requires both branches");
        assert_eq!(error.code(), gap.code(), "{assignment}");
    }
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn an_ole_frame_under_markup_compatibility_is_removed() {
    let (file, _) = input("libreoffice-core/sd/qa/unit/data/pptx/ole.pptx");
    let ole = file
        .query("ole")
        .unwrap()
        .next()
        .expect("the deck has an OLE object")
        .unwrap()
        .path()
        .to_string();
    let removed = file.remove(ole.as_str()).unwrap();
    let reopened = open_bytes(removed.to_bytes().unwrap()).unwrap();
    assert!(reopened.query("ole").unwrap().next().is_none());
    // Editing the neighbouring rectangle preserves the selected OLE frame.
    assert!(reopened.get("/slide[1]/shape[1]").is_ok());
    let changed = file
        .set(
            "/slide[1]/shape[1]",
            litchi_ops::props! { litchi_ops::Key::wire("text") => "changed" },
        )
        .unwrap();
    let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(
        reopened
            .get("/slide[1]/shape[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("changed")
    );
    assert_eq!(reopened.query("ole").unwrap().count(), 1);
}

#[test]
fn only_shapes_outside_alternate_content_accept_text_replacements() {
    let (_, bytes) = input("libreoffice-core/sd/qa/unit/data/pptx/ole.pptx");
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let slide = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(slide.blob()).unwrap();
    let start = xml.find("<p:sp>").unwrap();
    let end = start + xml[start..].find("</p:sp>").unwrap() + "</p:sp>".len();
    let rectangle = &xml[start..end];
    let block = format!(
        r#"<compat:AlternateContent xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006"><compat:Choice Requires="a">{rectangle}</compat:Choice><compat:Fallback>{rectangle}</compat:Fallback></compat:AlternateContent>"#
    );
    slide.set_blob(xml.replacen(rectangle, &block, 1).into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    for mode in [litchi_ops::SourceMode::Auto, litchi_ops::SourceMode::Eager] {
        let file = litchi_ops::open_bytes_with(
            bytes.clone(),
            &litchi_ops::OpenOptions::default().source_mode(mode),
        )
        .unwrap();
        let error = file
            .set(
                "/slide[1]/shape[1]",
                litchi_ops::props! { litchi_ops::Key::wire("text") => "changed" },
            )
            .unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
        let refusal =
            std::iter::successors(std::error::Error::source(&error), |cause| cause.source())
                .find_map(|cause| match cause.downcast_ref::<litchi_pptx::Error>() {
                    Some(litchi_pptx::Error::Refused(refusal)) => Some(refusal),
                    _ => None,
                })
                .expect("typed shape text refusal");
        assert!(
            refusal.reason().contains("mc:AlternateContent"),
            "{refusal}"
        );
        assert!(file.to_bytes().unwrap() == bytes);
    }
}
