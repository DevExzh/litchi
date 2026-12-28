//! Native slide copies use the compact relationship writer at the XML limit.
use litchi_opc::{
    BlobPart, OpcPackage, PackURI, PackageWriter, SourceLimits, constants::content_type as ct,
};
use litchi_pptx::{OpenOptions, Package, builder::Builder, shape::theme::presentation_theme};
use sha2::{Digest, Sha256};

fn deck(slides: usize) -> Vec<u8> {
    let mut builder = Builder::new().unwrap();
    for _ in 0..slides {
        builder.presentation().unwrap().add_slide().unwrap();
    }
    builder.build().unwrap().to_bytes().unwrap()
}

fn digest(data: &[u8]) -> String {
    use std::fmt::Write;
    let mut hex = String::new();
    for byte in Sha256::digest(data) {
        write!(hex, "{byte:02x}").unwrap();
    }
    hex
}

#[test]
fn ordinary_copy_keeps_archive_and_patch_bytes() {
    // Complete ZIP and serialized patch digests for the ID-ordered writer.
    for (count, named, zip, wire) in [
        (
            1,
            false,
            "e7d920caae40c05aa3ec54e60f4a7130b19e5e47ac8a551191478c9826fd92fb",
            "5d3854169d5fa1e1d02690c4521b29b475ad004ca509db53144bb25f1eb85c82",
        ),
        (
            1,
            true,
            "699033ab2398a3a2d172b374d69bf5960db97ad2b2592c0dd63cb80db377a4d5",
            "d0e4ae72750ed4c3c879d4b58a630c0bf0dbdb9d8b34138d76b8d895da8fba3e",
        ),
        (
            24,
            false,
            "10fc99e4a2af8e5f7b249514942a323e668e30ff3e5d1a098aea93a62373c0c2",
            "98ccbc3acac348078adcde25e1b8b5357e27b6d2224cb9e02f4b4bc53aa87c82",
        ),
        (
            24,
            true,
            "5d682f271429a0bd15988c15445813989d4b592852228f8148de6da766148f3e",
            "0319635b2a75e288c0dfb7a31f8d3749c12af7abc9e29d522b4e66bc6ee0d0da",
        ),
    ] {
        let bytes = deck(count);
        let source = Package::from_reader(bytes.as_slice()).unwrap();
        let mut edit = source.edit().unwrap();
        edit.duplicate_slides(1, &[0]).unwrap();
        if named {
            edit.set_slide_name(1, "Copy").unwrap();
        }
        let commit = edit.commit().unwrap();
        assert_eq!(
            digest(&commit.package().to_bytes().unwrap()),
            zip,
            "{count} slides, named={named}"
        );
        assert_eq!(
            digest(&commit.patch().to_bytes().unwrap()),
            wire,
            "{count} slides, named={named}"
        );
    }
}

const LIMIT: usize = 4096;

fn limited_deck(comment: bool, second_theme: Option<usize>) -> Vec<u8> {
    let mut opc = OpcPackage::from_bytes(&deck(1), Default::default()).unwrap();
    let owner = opc.main_document_part().unwrap().partname().clone();
    let limits = opc.read_limits();
    let links = opc.source_relationships(&owner, limits).unwrap();
    let mut xml = String::from_utf8(links.bytes().to_owned()).unwrap();
    let end = "</Relationships>";
    xml.truncate(xml.len() - end.len());
    if let Some(second) = second_theme {
        if second == 3 {
            let theme = opc
                .get_part(&PackURI::new("/ppt/theme/theme2.xml").unwrap())
                .unwrap()
                .blob_arc();
            opc.try_add_part(Box::new(BlobPart::new_shared(
                PackURI::new("/ppt/theme/theme3.xml").unwrap(),
                ct::OFC_THEME.to_owned(),
                theme,
            )))
            .unwrap();
        }
        for (id, n) in [("z", 2), ("a", second)] {
            xml.push_str(&format!(r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme{n}.xml"/>"#));
        }
    }
    let gap = LIMIT - xml.len() - end.len();
    if comment {
        xml.push_str(&format!("<!--{}-->", "x".repeat(gap - 7)));
    } else {
        xml.push_str(&" ".repeat(gap));
    }
    xml.push_str(end);
    assert_eq!(xml.len(), LIMIT);
    opc.try_replace_relationships_bytes(
        &links,
        std::sync::Arc::new(xml.into_bytes()),
        true,
        limits,
    )
    .unwrap();
    PackageWriter::to_bytes(&opc).unwrap()
}

fn limited(bytes: &[u8]) -> Package {
    let limits = SourceLimits::builder()
        .max_relationship_xml_bytes(LIMIT)
        .unwrap()
        .build()
        .unwrap();
    Package::from_reader_with_options(bytes, OpenOptions::default().source_limits(limits)).unwrap()
}

#[test]
fn slide_copy_at_exact_relationship_limit() {
    for comment in [false, true] {
        for second in [None, Some(1), Some(3)] {
            let bytes = limited_deck(comment, second);
            let file = limited(&bytes);
            let expected = presentation_theme(file.opc().unwrap()).unwrap();
            for strict in [false, true] {
                let mut edit = file.edit().unwrap();
                if strict {
                    let plan = file
                        .opened_presentation()
                        .unwrap()
                        .plan_slide_copy(0, 1)
                        .unwrap();
                    edit.stage_slide_copy(&plan).unwrap();
                } else {
                    edit.duplicate_slides(1, &[0]).unwrap();
                    edit.set_slide_name(1, "Copy").unwrap();
                }
                let commit = edit.commit().unwrap();
                let saved = commit.package().to_bytes().unwrap();
                let reopened = limited(&saved);
                let opc = reopened.opc().unwrap();
                assert_eq!(presentation_theme(opc).unwrap(), expected);
                let owner = opc.main_document_part().unwrap().partname();
                let links = opc.source_relationships(owner, opc.read_limits()).unwrap();
                assert!(links.bytes().len() < LIMIT);
                let xml = std::str::from_utf8(links.bytes()).unwrap();
                if second.is_some() {
                    assert_eq!(
                        xml.find("Id=\"z\"").unwrap() < xml.find("Id=\"a\"").unwrap(),
                        second == Some(3)
                    );
                }
                let undo = reopened.apply(&commit.patch().inverse()).unwrap();
                assert!(undo.package().to_bytes().unwrap() == bytes);
            }
        }
    }
}

#[test]
fn cross_deck_copy_at_exact_relationship_limit() {
    let simple = deck(1);
    let source = Package::from_reader(simple.as_slice()).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_slide_name(0, "Source").unwrap();
    let input = edit.commit().unwrap().package().to_bytes().unwrap();
    let source = Package::from_reader(input.as_slice()).unwrap();
    let src = source.opened_presentation().unwrap();
    for comment in [false, true] {
        for second in [None, Some(1), Some(3)] {
            let bytes = limited_deck(comment, second);
            let file = limited(&bytes);
            let plan = file
                .opened_presentation()
                .unwrap()
                .plan_cross_slide_copy(&src, 0, 0, 1)
                .unwrap();
            let copy = file.apply_cross_slide_copy(&source, plan.patch()).unwrap();
            let saved = copy.package().to_bytes().unwrap();
            let reopened = limited(&saved);
            assert_eq!(
                presentation_theme(reopened.opc().unwrap()).unwrap(),
                presentation_theme(file.opc().unwrap()).unwrap()
            );
            let undo = reopened
                .apply_cross_slide_copy(&source, &plan.patch().inverse())
                .unwrap();
            assert!(undo.package().to_bytes().unwrap() == bytes);
        }
    }
}
