mod repair_support;

use litchi_rtf::raw::Tree;
use litchi_rtf::{ImageType, PictureCompatibilityKind, PictureCompatibilityRecord, write::Writer};

fn write(document: &Tree<'_>) -> Vec<u8> {
    let mut output = Vec::new();
    Writer::new(&mut output).write_document(document).unwrap();
    output
}

#[test]
fn parses_real_libreoffice_body_wrapper_and_rewrites_positionally() {
    let source = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/fdo76633.rtf"
    );
    let document = Tree::parse_bytes(source, litchi_rtf::read::OpenOptions::default()).unwrap();
    let records = document.picture_compatibility_records();
    assert_eq!(records.len(), 1);
    assert_eq!(records[0].kind, PictureCompatibilityKind::ShapePicture);
    assert_eq!(records[0].position, 0);
    let picture = document
        .picture_for_compatibility_record(&records[0])
        .unwrap();
    assert!(std::ptr::eq(
        picture,
        &raw const document.pictures()[records[0].picture_index]
    ));
    assert_eq!(picture.image_type, ImageType::Jpeg);

    let output = write(&document);
    assert!(String::from_utf8_lossy(&output).contains("{\\*\\shppict{\\pict\\jpegblip"));
    let reparsed = Tree::parse_bytes(&output, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(reparsed.picture_compatibility_records().len(), 1);
    assert_eq!(
        reparsed
            .picture_for_compatibility_record(&reparsed.picture_compatibility_records()[0])
            .unwrap()
            .data(),
        picture.data()
    );
}

#[test]
fn preferred_and_fallback_share_position_and_round_trip_in_order() {
    let source = concat!(
        r#"{\rtf1 A{\*\shppict{\pict\pngblip 89504e470d0a1a0a}}"#,
        r#"{\nonshppict{\pict\jpegblip ffd8ffe0}}B}"#,
    );
    let document = Tree::parse(source, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(document.text(), "AB");
    assert_eq!(document.picture_compatibility_records().len(), 2);
    assert!(
        document
            .picture_compatibility_records()
            .iter()
            .all(|record| record.position == 1)
    );
    assert_eq!(
        document.picture_compatibility_records()[0].kind,
        PictureCompatibilityKind::ShapePicture
    );
    assert_eq!(
        document.picture_compatibility_records()[1].kind,
        PictureCompatibilityKind::NonShapePicture
    );

    let first = write(&document);
    let serialized = String::from_utf8_lossy(&first);
    assert!(serialized.find("\\shppict").unwrap() < serialized.find("\\nonshppict").unwrap());
    let reparsed = Tree::parse_bytes(&first, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(
        reparsed.picture_compatibility_records(),
        document.picture_compatibility_records()
    );
    assert_eq!(write(&reparsed), first);
}

#[test]
fn typed_mutation_references_and_clears_without_deleting_picture() {
    let mut document = Tree::parse(
        r"{\rtf1 A{\pict\pngblip 89504e470d0a1a0a}B}",
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    document
        .push_picture_compatibility_record(PictureCompatibilityRecord {
            position: 1,
            kind: PictureCompatibilityKind::ShapePicture,
            picture_index: 0,
        })
        .unwrap();
    assert!(
        document
            .push_picture_compatibility_record(PictureCompatibilityRecord {
                position: 1,
                kind: PictureCompatibilityKind::ShapePicture,
                picture_index: 0,
            })
            .is_err()
    );
    assert!(
        document
            .push_picture_compatibility_record(PictureCompatibilityRecord {
                position: 99,
                kind: PictureCompatibilityKind::NonShapePicture,
                picture_index: 0,
            })
            .is_err()
    );
    assert_eq!(
        Tree::parse_bytes(&write(&document), litchi_rtf::read::OpenOptions::default())
            .unwrap()
            .pictures()
            .len(),
        1
    );

    document.clear_picture_compatibility_records();
    assert_eq!(document.pictures().len(), 1);
    assert!(document.picture_compatibility_records().is_empty());
}

#[test]
fn rejects_hostile_wrapper_grammar() {
    for source in [
        r"{\rtf1{\shppict{\pict\pngblip 00}}}",
        r"{\rtf1{\*\nonshppict{\pict\pngblip 00}}}",
        r"{\rtf1{\nonshppict1{\pict\pngblip 00}}}",
        r"{\rtf1{\nonshppict text{\pict\pngblip 00}}}",
    ] {
        assert!(
            Tree::parse(source, litchi_rtf::read::OpenOptions::default()).is_err(),
            "accepted malformed {source}"
        );
    }
}

#[test]
fn uninterpretable_or_empty_shape_picture_wrappers_are_retained() {
    use litchi_rtf::leniency::DestinationDefect;

    for (source, defect) in [
        (
            r"{\rtf1{\*\shppict1{\pict\pngblip 00}}}",
            litchi_rtf::leniency::Defect::from(DestinationDefect::UninterpretableDestination),
        ),
        (
            r"{\rtf1{\*\shppict}}",
            litchi_rtf::leniency::Defect::from(DestinationDefect::UninterpretableDestination),
        ),
        (
            r"{\rtf1{\*\shppict{\pict}}}",
            litchi_rtf::leniency::Defect::from(DestinationDefect::EmptyPictureCompatibility),
        ),
        (
            r"{\rtf1{\*\shppict{\pict\pngblip 00}{\pict\pngblip 00}}}",
            litchi_rtf::leniency::Defect::from(DestinationDefect::UninterpretableDestination),
        ),
    ] {
        repair_support::assert_repaired(source, defect);
    }
}

/// Photos often have padding or camera data behind the end of the image.
#[test]
fn a_complete_picture_with_trailing_bytes_stays_the_preferred_one() {
    const PNG: &str = "89504e470d0a1a0a0000000049454e44ae426082";
    // The first segment holds a thumbnail with an end mark of its own.
    const JPEG: &str = "ffd8ffe10006ffd90000ffda0102";
    for (kind, data, complete) in [
        ("png", PNG.to_owned(), true),
        ("png", format!("{PNG}000000"), true),
        ("png", PNG[..28].to_owned(), false),
        ("jpeg", format!("{JPEG}ffd9"), true),
        ("jpeg", format!("{JPEG}ffd9000000000000"), true),
        ("jpeg", JPEG.to_owned(), false),
    ] {
        let source = format!(
            r"{{\rtf1 A{{\*\shppict{{\pict\{kind}blip {data}}}}}{{\nonshppict{{\pict\wmetafile8 010009000003}}}}B}}"
        );
        let package = litchi_rtf::Package::from_bytes(source.as_bytes()).unwrap();
        assert_eq!(package.picture_is_alternate(0), !complete, "{kind} {data}");
        assert_eq!(package.picture_is_alternate(1), complete, "{kind} {data}");
    }
}

#[test]
fn adjacent_preferred_pictures_reference_distinct_images() {
    let source = r"{\rtf1{\*\shppict{\pict\pngblip 00}}{\*\shppict{\pict\pngblip 01}}}";
    let doc = Tree::parse(source, Default::default()).unwrap();
    let out = write(&doc);
    let doc = Tree::parse_bytes(&out, Default::default()).unwrap();
    assert_eq!(doc.picture_compatibility_records().len(), 2);
    assert_eq!(doc.pictures()[0].data(), [0]);
    assert_eq!(doc.pictures()[1].data(), [1]);
}
