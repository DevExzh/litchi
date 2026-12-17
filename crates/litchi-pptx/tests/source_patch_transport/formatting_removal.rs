//! Deleting a formatted shape can leave exactly the same delta as a plain removal.
use std::path::Path;
use std::sync::Arc;

use super::{OwnedSource, Package, Patch, stage};
use soapberry_zip::office::{
    ArchiveLimits, ArchiveReader, StreamingArchiveLimits, StreamingArchiveWriter,
};

fn open(bytes: &[u8]) -> Package {
    Package::from_read_at(Arc::new(OwnedSource::new(bytes.to_vec()))).unwrap()
}

fn check_removal(name: &str, input: &[u8], replace_text: bool) {
    let source = open(input);
    let mut plain = source.edit().unwrap();
    plain.remove_shape(0, 0usize).unwrap();
    let expected = plain.commit().unwrap().into_package().to_bytes().unwrap();

    let mut edit = source.edit().unwrap();
    stage(&mut edit, "set_text_properties").unwrap();
    if replace_text {
        edit.set_shape_text(0, 0usize, "fresh").unwrap();
    }
    edit.remove_shape(0, 0usize).unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    assert!(after.to_bytes().unwrap() == expected);

    let wire = patch
        .to_bytes()
        .unwrap_or_else(|error| panic!("{name} failed to encode with {error}"));
    let forward = Patch::from_bytes(&wire).unwrap();
    let inverse = Patch::from_bytes(&patch.inverse().to_bytes().unwrap()).unwrap();
    let replay = open(input).apply(&forward).unwrap().into_package();
    assert!(replay.to_bytes().unwrap() == expected);
    assert!(
        after
            .apply(&inverse)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap()
            == input
    );

    // A fresh ZIP may use different compression. Compare all restored parts.
    let restored = open(&expected)
        .apply(&inverse)
        .unwrap()
        .into_package()
        .to_bytes()
        .unwrap();
    let original = ArchiveReader::new(input, ArchiveLimits::default()).unwrap();
    let reopened = ArchiveReader::new(&restored, ArchiveLimits::default()).unwrap();
    assert_eq!(original.file_names().count(), reopened.file_names().count());
    for name in original.file_names() {
        assert!(
            original.read(name).unwrap() == reopened.read(name).unwrap(),
            "{name}"
        );
    }
    assert!(source.to_bytes().unwrap() == input);
}

#[test]
fn removing_the_formatted_shape_restores_transport_even_after_text_replacement() {
    for name in ["sample.pptx", "line-chart.pptx"] {
        check_removal(name, &fixture(&format!("ooxml/pptx/{name}")), true);
    }
}

#[test]
fn formatting_a_surviving_shape_still_blocks_transport() {
    let source = super::sample();
    let mut edit = source.edit().unwrap();
    stage(&mut edit, "set_text_properties").unwrap();
    edit.remove_shape(0, 1usize).unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    super::assert_refused(&patch, "set_text_properties");
    let restored = after.apply(&patch.inverse()).unwrap().into_package();
    assert!(restored.to_bytes().unwrap() == source.to_bytes().unwrap());
}

fn fixture(path: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(path),
    )
    .unwrap()
}

#[test]
fn bold_then_remove_replays_on_existing_and_generated_decks() {
    for path in [
        "ooxml/pptx/sample.pptx",
        "ooxml/pptx/shapes.pptx",
        "libreoffice-core/sd/qa/unit/data/pptx/slide-sections.pptx",
        "poi/test-data/slideshow/45545_Comment.pptx",
        "ooxml/pptx/backgrounds.pptx",
        "ooxml/pptx/line-chart.pptx",
        "libreoffice-core/sd/qa/unit/data/BoldonseFontEmbedded.pptx",
        "microsoft-office/powerpoint/powerpoint-navigation-review.pptx",
        "poi/test-data/slideshow/ArtisticEffectSample.pptx",
        "microsoft-office/powerpoint/powerpoint-fonts-math-handout.pptx",
        "ooxml/pptx/shape-text-glow-effect.pptx",
        "microsoft-office/powerpoint/powerpoint-modern-media.pptx",
        "office-interop/litchi-changed/shapes-litchi.pptx",
        "ooxml/pptx/radar-chart.pptx",
        "ooxml/pptx/pie-chart.pptx",
        "unified-ops/acceptance-fixtures/modern-comments.pptx",
    ] {
        check_removal(path, &fixture(path), false);
    }

    for (name, xml) in generated_slides() {
        let input = deck(
            &xml,
            name == "tags",
            matches!(
                name,
                "paragraphs" | "list" | "runs" | "reference" | "control"
            ),
        );
        if name == "reference" {
            // A namespace declared with a character reference is refused
            // before any text edit.
            let mut edit = open(&input).edit().unwrap();
            assert!(stage(&mut edit, "set_text_properties").is_err());
            continue;
        }
        check_removal(name, &input, false);
    }
}

const P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn group_header(id: u32) -> String {
    format!(
        r#"<p:nvGrpSpPr><p:cNvPr id="{id}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"#
    )
}

fn shape(id: u32, text: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Shape {id}"/><p:cNvSpPr txBox="1"/><p:nvPr></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"#
    )
}

fn slide(shapes: &str) -> String {
    let header = group_header(1);
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><p:sld xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:cSld name="Review"><p:spTree>{header}{shapes}</p:spTree></p:cSld></p:sld>"#
    )
}

fn ordinary() -> String {
    slide(&(shape(2, "Original") + &shape(3, "Last")))
}

fn generated_slides() -> [(&'static str, String); 26] {
    const EXTENSION: &str =
        r#"<p:extLst><p:ext uri="urn:r"><v:z xmlns:v="urn:review"/></p:ext></p:extLst>"#;
    const TITLE: &str = r#"<p:nvPr><p:ph type="title" idx="50"/>"#;
    const TIMING: &str =
        r#"<p:timing><p:bldLst><p:bldP spid="180" grpId="0"/></p:bldLst></p:timing></p:sld>"#;
    const FIELD: &str = r#"<a:fld id="{F9862F8E-B689-46D8-A0A1-8FC264089A80}" type="datetime1"><a:t>Today</a:t></a:fld>"#;
    const FRAME: &str = r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="71" name="Frame"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic><a:graphicData uri="urn:review"/></a:graphic></p:graphicFrame>"#;
    const TAGS: &str = r#"<p:custDataLst><p:tags r:id="rIdReviewTags"/></p:custDataLst></p:cSld>"#;
    const BULLET: &str = r#"<a:p><a:pPr><a:buChar char="*"/></a:pPr>"#;
    const BOLD: &str = r#"</a:r><a:r><a:rPr b="1"/><a:t>bold</a:t></a:r>"#;
    const MAPPING: &str =
        r#"</p:cSld><p:clrMapOvr xmlns:ok="urn:&#97;"><a:masterClrMapping/></p:clrMapOvr>"#;
    const CONTROL: &str =
        r#"<p:controls><p:control spid="1040" name="c" r:id="rId99"/></p:controls></p:cSld>"#;
    let base = ordinary();
    let pair = |text| slide(&(shape(2, text) + &shape(3, "Original")));
    let group = |id, child: String| format!("<p:grpSp>{}{child}</p:grpSp>", group_header(id));
    let sibling = |extra: &str| base.replace("</p:spTree>", &format!("{extra}</p:spTree>"));
    let mut positioned = String::new();
    for id in [2, 3, 5] {
        let bounds = format!(
            r#"<p:spPr><a:xfrm><a:off x="{}" y="0"/><a:ext cx="100" cy="200"/></a:xfrm></p:spPr>"#,
            id * 100
        );
        positioned.push_str(&shape(id, "Original").replace("<p:spPr/>", &bounds));
    }
    let three = slide(&positioned);
    [
        ("ordinary", base.clone()),
        (
            "two runs",
            base.replace("Original", "one</a:t></a:r><a:r><a:t>two"),
        ),
        (
            "strict",
            base.replace(P, "http://purl.oclc.org/ooxml/presentationml/main")
                .replace(A, "http://purl.oclc.org/ooxml/drawingml/main")
                .replace(R, "http://purl.oclc.org/ooxml/officeDocument/relationships"),
        ),
        (
            "comment",
            slide(&(shape(2, "Original") + "<!--between shapes-->" + &shape(3, "Original"))),
        ),
        ("CDATA", pair("<![CDATA[Text]]>")),
        ("entity", pair("A &amp; B")),
        ("group", sibling(&group(67, shape(150, "Original")))),
        (
            "line break",
            base.replace("Original", "one</a:t></a:r><a:br/><a:r><a:t>two"),
        ),
        ("extension", sibling(EXTENSION)),
        (
            "placeholder",
            pair("Original").replacen("<p:nvPr>", TITLE, 1),
        ),
        ("timing", base.replace("</p:sld>", TIMING)),
        (
            "default drawing namespace",
            base.replace("xmlns:a=", "xmlns=")
                .replace("<a:", "<")
                .replace("</a:", "</"),
        ),
        ("spaces", pair("  leading  ")),
        ("newlines", base.replace("><", ">\r\n<")),
        (
            "tree identity",
            base.replace(&group_header(1), &group_header(90)),
        ),
        ("empty", pair("")),
        (
            "nested groups",
            sibling(&group(101, group(102, group(103, shape(104, "Original"))))),
        ),
        (
            "field",
            base.replace("<a:r><a:t>Original</a:t></a:r>", FIELD),
        ),
        ("frame", sibling(FRAME)),
        ("tags", base.replace("</p:cSld>", TAGS)),
        (
            "high ID",
            slide(&(shape(2, "Original") + &shape(u32::MAX - 2, "Original"))),
        ),
        (
            "paragraphs",
            three.replace("</a:p>", "</a:p><a:p><a:r><a:t>more</a:t></a:r></a:p>"),
        ),
        ("list", three.replace("<a:p>", BULLET)),
        ("runs", three.replace("</a:r>", BOLD)),
        ("reference", three.replace("</p:cSld>", MAPPING)),
        ("control", three.replace("</p:cSld>", CONTROL)),
    ]
}

fn deck(xml: &str, tags: bool, keep_second: bool) -> Vec<u8> {
    let seed = include_bytes!("../../../../test-data/ooxml/pptx/sample.pptx");
    let archive = ArchiveReader::new(seed, ArchiveLimits::default()).unwrap();
    let mut writer = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    for name in archive.file_names() {
        let bytes = archive.read(name).unwrap();
        let data = match name {
            "ppt/slides/slide1.xml" => xml.as_bytes().to_vec(),
            "ppt/slides/slide2.xml" if !keep_second => ordinary().into_bytes(),
            "ppt/slides/_rels/slide1.xml.rels" if tags => {
                let entry = format!(
                    r#"<Relationship Id="rIdReviewTags" Type="{R}/tags" Target="../tags/review.xml"/></Relationships>"#
                );
                String::from_utf8(bytes)
                    .unwrap()
                    .replace("</Relationships>", &entry)
                    .into_bytes()
            },
            "[Content_Types].xml" if tags => {
                let entry = r#"<Override PartName="/ppt/tags/review.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml"/></Types>"#;
                String::from_utf8(bytes)
                    .unwrap()
                    .replace("</Types>", entry)
                    .into_bytes()
            },
            _ => bytes,
        };
        writer.write_stored(name, &data).unwrap();
    }
    if tags {
        writer
            .write_stored(
                "ppt/tags/review.xml",
                format!(r#"<p:tagLst xmlns:p="{P}"><p:tag name="Test" val="yes"/></p:tagLst>"#)
                    .as_bytes(),
            )
            .unwrap();
    }
    writer.finish().unwrap().into_inner()
}
