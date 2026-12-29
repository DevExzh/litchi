//! Removing a whole `p:graphicFrame` whose `a:graphicData` encloses an
//! `mc:AlternateContent` (an embedded OLE object), on the source bytes.

use std::sync::Arc;

use litchi_core::{OwnedSource, Position};
use litchi_pptx::source::{Package, Patch};
use soapberry_zip::office::ArchiveReader;

const OLE: &[u8] =
    include_bytes!("../../../test-data/libreoffice-core/sd/qa/unit/data/pptx/ole.pptx");

fn open(bytes: &[u8]) -> Package {
    Package::from_read_at(Arc::new(OwnedSource::new(bytes.to_vec()))).unwrap()
}

fn slide(bytes: &[u8]) -> String {
    String::from_utf8(
        ArchiveReader::new(bytes, soapberry_zip::office::ArchiveLimits::default())
            .unwrap()
            .read("ppt/slides/slide1.xml")
            .unwrap(),
    )
    .unwrap()
}

#[test]
fn an_ole_frame_under_markup_compatibility_is_removed_on_the_source_bytes() {
    let source = open(OLE);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 0_usize).unwrap());
    let (updated, patch) = edit.commit().unwrap().into_parts();
    let output = updated.to_bytes().unwrap();

    // Exactly the frame's source bytes leave; the rectangle and every other
    // byte stay.
    let before = slide(OLE);
    let start = before.find("<p:graphicFrame>").unwrap();
    let end = before.find("</p:graphicFrame>").unwrap() + "</p:graphicFrame>".len();
    let expected = format!("{}{}", &before[..start], &before[end..]);
    assert_eq!(slide(&output), expected);
    assert!(slide(&output).contains("Rectangle 4"));

    // The local inverse, the transported forward patch and the durable
    // inverse after reopening all restore exactly.
    assert_eq!(
        updated
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
    let forward = Patch::from_bytes(&patch.to_bytes().unwrap()).unwrap();
    assert_eq!(
        slide(
            &open(OLE)
                .apply(&forward)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
        ),
        expected
    );
    let inverse = Patch::from_bytes(&patch.inverse().to_bytes().unwrap()).unwrap();
    let restored = open(&output)
        .apply(&inverse)
        .unwrap()
        .into_package()
        .to_bytes()
        .unwrap();
    assert_eq!(slide(&restored), before);
}

#[test]
fn slide_properties_preserve_the_ole_block() {
    let source = open(OLE);
    let mut edit = source.edit().unwrap();
    assert!(
        edit.set_slide_properties(Position::new(0), Some("renamed"), None)
            .unwrap()
    );
    let (after, patch) = edit.commit().unwrap().into_parts();
    let before = slide(OLE);
    let start = before.find("<p:spTree>").unwrap();
    let xml = slide(&after.to_bytes().unwrap());
    assert!(xml.contains("renamed"));
    assert!(xml.ends_with(&before[start..]));
    assert!(
        after
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap()
            == OLE
    );
}

#[test]
fn a_plain_shape_beside_the_frame_is_removed_too() {
    // Removing the rectangle keeps the frame and its markup compatibility.
    let source = open(OLE);
    let mut edit = source.edit().unwrap();
    assert!(edit.remove_shape(0, 1_usize).unwrap());
    let (updated, patch) = edit.commit().unwrap().into_parts();
    let output = slide(&updated.to_bytes().unwrap());
    assert!(output.contains("mc:AlternateContent"));
    assert!(!output.contains("Rectangle 4"));
    assert_eq!(
        updated
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}
