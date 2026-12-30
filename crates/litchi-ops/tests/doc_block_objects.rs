//! Objects owned by DOC paragraphs and table cells.
#![cfg(feature = "doc")]

use base64::Engine as _;
use litchi_doc::writer::{FloatingPosition, Picture};
use litchi_ops::{NewNode, Placement, Props, open_bytes};

#[test]
fn copied_floating_images_are_independently_replaceable() {
    let red = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC";
    let green = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AAD/AAICAQBBFd1CAAAAAElFTkSuQmCC";
    let decode = |s| base64::engine::general_purpose::STANDARD.decode(s).unwrap();
    let mut builder = litchi_doc::Builder::new();
    builder
        .insert_floating_picture(
            Picture::new(decode(red)).unwrap(),
            FloatingPosition::new(120, 720),
        )
        .unwrap();
    let file = open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let copy = file
        .add(
            "/body",
            NewNode::copy_from("/body/p[1]").at(Placement::Start),
        )
        .unwrap()
        .file;
    for n in [1, 2] {
        let path = format!("/body/p[{n}]/picture[1]");
        let src = format!("data:image/png;base64,{green}");
        let changed = copy
            .set(path.as_str(), Props::from_wire([("sRc", src.as_str())]))
            .unwrap();
        let doc = litchi_doc::Package::from_bytes(&changed.to_bytes().unwrap())
            .unwrap()
            .document();
        for (i, p) in doc.paragraphs().unwrap().iter().enumerate() {
            let runs = p.runs().unwrap();
            let image = runs[0].image().unwrap();
            assert_eq!(
                doc.image_data(image).unwrap().data().unwrap(),
                decode(if i + 1 == n { green } else { red })
            );
        }
        let same = changed
            .set(path.as_str(), Props::from_wire([("sRc", src.as_str())]))
            .unwrap();
        assert!(changed.to_bytes().unwrap() == same.to_bytes().unwrap());
    }
}

#[test]
fn incompatible_floating_picture_names_the_requested_source() {
    let image = Picture::new(
        include_bytes!("../../../test-data/officecli/examples/word/pictures-logo.png").to_vec(),
    )
    .unwrap();
    let mut builder = litchi_doc::Builder::new();
    builder
        .insert_floating_picture(image, FloatingPosition::new(120, 720))
        .unwrap();
    let file = open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let src = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC";
    let error = file
        .set("/body/p[1]/picture[1]", Props::from_wire([("sRc", src)]))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("sRc"));
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
}
