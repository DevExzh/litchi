//! Word pictures retain their source bytes and placement-specific rectangles.
#![cfg(all(feature = "odt", feature = "rtf"))]

use litchi_convert::{FileFormat, Options, convert};
use litchi_docx::compose::{self, Block, ImageData, ImageKind, Inline, Paragraph, Picture};

fn to(bytes: &[u8], target: FileFormat) -> Vec<u8> {
    convert(bytes, target, &Options::new()).unwrap().output
}

fn xml(bytes: &[u8]) -> String {
    let p = litchi_docx::Package::from_bytes(bytes).unwrap();
    let data = p.part_xml("/word/document.xml").unwrap().unwrap();
    std::str::from_utf8(&data).unwrap().to_owned()
}

#[test]
fn officeart_crops_use_the_shape_and_preserve_the_visible_size() {
    let picture = include_bytes!("../../../test-data/ole/doc/picture.doc");
    let out = xml(&to(picture, FileFormat::Docx));
    assert!(out.contains(r#"<a:srcRect l="2763" t="11067" r="5533" b="14758"/>"#));
    // This older PICF also holds distances in twips, before scaling.
    assert!(out.contains(r#"cx="2861310" cy="1576705""#), "{out}");

    let diagram =
        include_bytes!("../../../test-data/microsoft-office/word/word-vector-diagram.doc");
    let out = xml(&to(diagram, FileFormat::Docx));
    assert!(out.contains(r#"<a:srcRect l="0" t="-126761" r="0" b="-128169"/>"#));
    assert!(out.contains(r#"cx="5498465" cy="3200400""#));
}

#[test]
fn one_metafile_can_have_several_different_crops() {
    let emf = include_bytes!("../../../test-data/metafiles/emf/govdocs1-905619-ppt-3be28e38ab.emf");
    let mut doc = compose::Document::default();
    doc.images.push(ImageData {
        kind: ImageKind::Emf,
        bytes: emf.to_vec(),
    });
    let mut extra = compose::CompositionResources::default();
    let crops = [
        [25_000, -12_500, 12_500, 25_000],
        [0; 4],
        [-25_000, 12_500, 0, 0],
    ];
    let inlines = crops
        .into_iter()
        .enumerate()
        .map(|(i, crop)| {
            let image = extra.picture_crops.place(&mut doc.images, 0, i, crop);
            Inline::Picture(Picture {
                image,
                width: 914_400,
                height: 914_400,
                floating: None,
                description: None,
                props: Default::default(),
            })
        })
        .collect();
    // The next image must still receive the second media part name.
    assert_eq!(extra.picture_crops.media_index(doc.images.len()), 1);
    doc.body.push(Block::Paragraph(Paragraph {
        inlines,
        ..Default::default()
    }));
    let source = compose::write_with_resources(&doc, compose::Options::new(), &extra)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    // Discarding the resources cannot publish an empty image part.
    let basic = compose::write(&doc).unwrap();
    assert_eq!(
        basic
            .notices
            .iter()
            .filter(|n| n.aspect == compose::Aspect::Images)
            .count(),
        2
    );
    let formats = [FileFormat::Doc, FileFormat::Odt, FileFormat::Rtf];
    for first in formats {
        let middle = to(&source, first);
        for second in formats
            .into_iter()
            .filter(|&f| f != first)
            .chain([FileFormat::Docx])
        {
            let output = to(&middle, second);
            let bytes = if second == FileFormat::Docx {
                output
            } else {
                to(&output, FileFormat::Docx)
            };
            let pkg = litchi_docx::Package::from_bytes(&bytes).unwrap();
            let (model, resources, _) = compose::read_extended(&pkg).unwrap();
            let mut seen = 0;
            for block in &model.body {
                let Block::Paragraph(p) = block else { continue };
                for item in &p.inlines {
                    let Inline::Picture(picture) = item else {
                        continue;
                    };
                    let (image, crop) = resources.picture_crops.resolve(picture.image);
                    assert_eq!(model.images[image].bytes, emf, "{first:?} via {second:?}");
                    // RTF rounds each distance to a twip on the 1441 by 227 twip metafile.
                    let tolerance = if first == FileFormat::Rtf || second == FileFormat::Rtf {
                        [36, 222]
                    } else {
                        [1, 1]
                    };
                    for (i, (actual, want)) in crop.into_iter().zip(crops[seen]).enumerate() {
                        assert!(
                            actual.abs_diff(want) <= tolerance[i % 2],
                            "{first:?} via {second:?}, picture {seen}: {crop:?}"
                        );
                    }
                    assert_eq!((picture.width, picture.height), (914_400, 914_400));
                    seen += 1;
                }
            }
            assert_eq!(seen, 3, "{first:?} via {second:?}");
        }
    }
}

#[test]
fn an_inherited_clip_uses_the_svg_view_box_instead_of_the_frame() {
    use base64::Engine as _;
    let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 192 96"><circle cx="64" cy="32" r="10"/></svg>"#;
    let data = base64::engine::general_purpose::STANDARD.encode(svg);
    let source = format!(
        r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
        xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
        xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
        <office:styles><style:style style:family="graphic" style:name="base">
        <style:graphic-properties fo:clip="rect(auto 0.5in 0.1in -0.25in)"/></style:style></office:styles>
        <office:automatic-styles><style:style style:family="graphic" style:name="pic" style:parent-style-name="base"/></office:automatic-styles>
        <office:body><office:text><text:p><draw:frame draw:style-name="pic" text:anchor-type="as-char" svg:width="3in" svg:height="2in">
        <draw:image><office:binary-data>{data}</office:binary-data></draw:image>
        </draw:frame></text:p></office:text></office:body></office:document>"#
    );
    let out = to(source.as_bytes(), FileFormat::Docx);
    assert!(xml(&out).contains(r#"<a:srcRect l="-12500" t="0" r="25000" b="10000"/>"#));
    let odt = to(&out, FileFormat::Odt);
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(odt).unwrap();
    assert_eq!(package.get_file("Pictures/Image1.svg").unwrap(), svg);
    let content = String::from_utf8(package.get_file("content.xml").unwrap()).unwrap();
    assert!(content.contains(r#"fo:clip="rect(0cm, 1.27cm, 0.254cm, -0.635cm)""#));
}

#[test]
fn wmf_keeps_its_drawing_records_when_the_container_changes() {
    let file = include_bytes!("../../../test-data/metafiles/wmf/govdocs1-946494-wp-e451fb24cf.wmf");
    let records = &file[22..];
    let mut source = format!(
        r"{{\rtf1 {{\pict\wmetafile8\picw11089\pich8448\picwgoal6287\pichgoal4789\piccropl600\bin{} ",
        records.len()
    ).into_bytes();
    source.extend_from_slice(records);
    source.extend_from_slice(b"}}");
    let odt = to(&source, FileFormat::Odt);
    let pkg = litchi_odf_common::core::OwnedPackage::from_bytes(odt.clone()).unwrap();
    let wmf = pkg.get_file("Pictures/Image1.wmf").unwrap();
    assert_eq!(&wmf[22..], records);
    let xml = String::from_utf8(pkg.get_file("content.xml").unwrap()).unwrap();
    assert!(xml.contains("fo:clip="));
    let rtf = to(&odt, FileFormat::Rtf);
    let package = litchi_rtf::Package::from_bytes(&rtf).unwrap();
    let picture = &package.pictures()[0];
    assert_eq!(picture.data(), records);
    assert!(picture.width.is_some() && picture.height.is_some());
    assert!(picture.crop_percentages().unwrap()[0].abs_diff(9544) <= 10);
}

#[test]
fn a_tiny_edge_does_not_cost_the_rtf_crop() {
    // Word leaves edges of a few thousandths of a percent behind.
    let axis = |near, far| litchi_rtf::PictureCrop::scaled_axis(2126, Some(9000), near, far);
    let [goal, _, near, far] = axis(25_000, 3).unwrap();
    assert!((i64::from(near) * 100_000 / i64::from(goal)).abs_diff(25_000) < 20);
    assert_eq!(far, 0);
    assert!(axis(-2, 2).is_some());
}
